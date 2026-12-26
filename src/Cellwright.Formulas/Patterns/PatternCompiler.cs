using System.Runtime.InteropServices;

namespace Cellwright.Formulas.Patterns;

/// <summary>
/// Makes the program for a pattern. It is laid out the way PCRE2 does it, repeats of groups as
/// copies included: Excel gives up after a million steps, and the steps have to be the same ones.
/// </summary>
internal sealed class PatternCompiler
{
    private readonly ParsedPattern _pattern;
    private readonly List<int> _code = [];
    private readonly List<CharSet> _sets = [];
    private readonly List<SetOrigin> _origins = [];
    private readonly List<string> _arguments = [];
    private readonly List<int> _sharedGroups = [];
    private readonly Dictionary<string, (int Index, int Count)> _shared = new(StringComparer.Ordinal);

    /// <summary>The capturing groups around, innermost last, and how many assertions each is in.</summary>
    private readonly List<(int Number, int Depth)> _openGroups = [];

    private int _assertionDepth;
    private bool _looksBack;
    private uint _varies;

    private PatternCompiler(ParsedPattern pattern)
    {
        _pattern = pattern;
    }

    /// <summary>How each set of the program was written.</summary>
    public IReadOnlyList<SetOrigin> Origins => _origins;

    /// <summary>Whether several groups may have one number.</summary>
    public bool SharesNumbers => _pattern.SharesNumbers;

    /// <summary>Whether a group is called again.</summary>
    public bool HasCall { get; private set; }

    /// <summary>Whether the pattern has <c>(*ACCEPT)</c>.</summary>
    public bool HasAccept { get; private set; }

    /// <summary>Whether the pattern has <c>(*PRUNE)</c> or <c>(*SKIP)</c>.</summary>
    public bool HasSkip { get; private set; }

    /// <summary>The highest number of a group that something refers to.</summary>
    public int TopReference { get; private set; }

    /// <summary>One bit for each of the first groups that a reference repeats; the lowest for all others.</summary>
    public uint ReferenceBits { get; private set; }

    /// <exception cref="PatternException">The pattern cannot be used.</exception>
    public static PatternProgram Compile(string pattern, bool ignoreCase)
    {
        ParsedPattern parsed = PatternParser.Parse(pattern, ignoreCase);
        LookbehindLengths.Set(parsed);
        PatternSize.Check(parsed);

        PatternCompiler compiler = new(parsed);
        Compiled whole = compiler.CompileGroup(parsed.Root);
        compiler.Emit(Op.End);

        int[] code = [.. compiler._code];
        PatternProgram program = new()
        {
            Settings = parsed.Settings,
            Code = code,
            Sets = [.. compiler._sets],
            ClassSets = [.. compiler._origins.Select(static origin => origin.Form >= SetForm.Class)],
            Arguments = [.. compiler._arguments],
            SharedGroups = [.. compiler._sharedGroups],
            GroupStarts = FindGroups(code, parsed.GroupCount),
            GroupCount = parsed.GroupCount,
            Names = parsed.Names,
            HasThen = code.Length > 0 && Contains(code, Op.Then),
            NamesLineEnd = parsed.NamesLineEnd,
            CanBeEmpty = whole.CanBeEmpty,
            MaxLookbehind = parsed.MaxLookbehind > 0 || !compiler._looksBack ? parsed.MaxLookbehind : 1,
        };
        PatternAnalysis.Run(program, compiler, whole.First, compiler.HasAccept ? NeededUnit.None : whole.Required);
        return program;
    }

    private static int[] FindGroups(int[] code, int count)
    {
        int[] starts = new int[count + 1];
        for (int at = 0; at < code.Length; at += Ops.LengthOf(code[at]))
        {
            if (((Op)code[at] is Op.Capture or Op.CapturePossessive or Op.EmptyCapture or Op.EmptyCapturePossessive) &&
                starts[code[at + 2]] == 0)
            {
                starts[code[at + 2]] = at;
            }
        }

        return starts;
    }

    private static bool Contains(int[] code, Op op)
    {
        for (int at = 0; at < code.Length; at += Ops.LengthOf(code[at]))
        {
            if ((Op)code[at] == op)
                return true;
        }

        return false;
    }

    private void Emit(Op op) => _code.Add((int)op);

    private void Emit(Op op, params ReadOnlySpan<int> operands)
    {
        _code.Add((int)op);
        _code.AddRange(operands);
    }

    /// <summary>What was found out about a group while it was compiled.</summary>
    private readonly record struct Compiled(bool CanBeEmpty, NeededUnit First, NeededUnit Required);

    /// <summary>Emits a group, from its start to its end.</summary>
    private Compiled CompileGroup(GroupNode group)
    {
        int start = _code.Count;
        Emit(OpOf(group.Kind), 0);
        if (group.Kind == GroupKind.Capture)
        {
            _code.Add(group.Number);
            _openGroups.Add((group.Number, _assertionDepth));
        }
        else if (group.Kind == GroupKind.Conditional)
        {
            EmitCondition(group.Condition!);
        }

        foreach (GroupReference scanned in group.Scanned)
            EmitGroupOperation(Op.IfGroup, Op.IfSharedGroup, scanned);

        bool canBeEmpty = false;
        NeededUnit first = NeededUnit.Unset;
        NeededUnit required = NeededUnit.Unset;
        int branchStart = start;
        for (int i = 0; i < group.Branches.Count; i++)
        {
            GroupBranch branch = group.Branches[i];
            if (i > 0)
            {
                _code[branchStart + 1] = _code.Count - branchStart;
                branchStart = _code.Count;
                Emit(Op.Alternative, 0);
            }

            if (group.LooksBehind && branch.Back.Max > 0)
            {
                if (branch.Back.Min == branch.Back.Max)
                    Emit(Op.Back, branch.Back.Max);
                else
                    Emit(Op.BackVarying, branch.Back.Min, branch.Back.Max);
            }

            Compiled compiled = CompileBranch(branch);
            canBeEmpty |= compiled.CanBeEmpty;
            if (i == 0)
                (first, required) = (compiled.First, compiled.Required);
            else
                Join(ref first, ref required, compiled.First, compiled.Required);
        }

        _code[branchStart + 1] = _code.Count - branchStart;
        Emit(Op.Close, _code.Count - start);
        if (group.Kind == GroupKind.Capture)
            _openGroups.RemoveAt(_openGroups.Count - 1);
        return new Compiled(canBeEmpty, first, required);
    }

    private static Op OpOf(GroupKind kind) => kind switch
    {
        GroupKind.Capture => Op.Capture,
        GroupKind.Atomic => Op.Atomic,
        GroupKind.LookAhead => Op.LookAhead,
        GroupKind.LookAheadNot => Op.LookAheadNot,
        GroupKind.LookBehind => Op.LookBehind,
        GroupKind.LookBehindNot => Op.LookBehindNot,
        GroupKind.LookAheadOpen => Op.LookAheadOpen,
        GroupKind.LookBehindOpen => Op.LookBehindOpen,
        GroupKind.ScriptRun => Op.ScriptRun,
        GroupKind.Conditional => Op.Conditional,
        GroupKind.Scan => Op.Scan,
        _ => Op.Plain,
    };

    /// <summary>What the branches of a group have in common.</summary>
    private static void Join(
        ref NeededUnit first, ref NeededUnit required, NeededUnit branchFirst, NeededUnit branchRequired)
    {
        // A first unit that this branch does not have is still one that the others need.
        if (first != branchFirst)
        {
            if (first.Exists && !required.Exists)
                required = first;
            first = NeededUnit.None with { Unit = first.Unit };
        }

        if (!first.Exists && branchFirst.Exists && !branchRequired.Exists)
            branchRequired = branchFirst;

        if ((required.Flags & ~NeededUnit.Varies) != (branchRequired.Flags & ~NeededUnit.Varies) ||
            required.Unit != branchRequired.Unit)
        {
            required = NeededUnit.None with { Unit = required.Unit };
        }
        else
        {
            required = new NeededUnit(branchRequired.Unit, required.Flags | branchRequired.Flags);
        }
    }

    private void EmitCondition(ConditionNode condition)
    {
        switch (condition.Kind)
        {
            case ConditionKind.Group:
                EmitGroupOperation(Op.IfGroup, Op.IfSharedGroup, condition.Group);
                break;
            case ConditionKind.Call:
                EmitGroupOperation(Op.IfCall, Op.IfSharedCall, condition.Group);
                break;
            case ConditionKind.CallOrGroup when FindName(condition.Group.Name!) is not null:
                EmitGroupOperation(Op.IfGroup, Op.IfSharedGroup, condition.Group);
                break;
            case ConditionKind.CallOrGroup:
                int number = 0;
                foreach (char digit in condition.Group.Name.AsSpan(1))
                {
                    number = number * 10 + (digit - '0');
                    if (number > _pattern.GroupCount)
                        throw NoSuchGroup();
                }

                Emit(Op.IfCall, number);
                break;
            case ConditionKind.Define:
                Emit(Op.IfNever);
                break;
            case ConditionKind.Version:
                Emit(condition.Holds ? Op.IfAlways : Op.IfNever);
                break;
        }
    }

    private static PatternException NoSuchGroup() => new("There is no such group.");

    private GroupName? FindName(string name)
    {
        foreach (GroupName candidate in _pattern.Names)
        {
            if (string.Equals(candidate.Name, name, StringComparison.Ordinal))
                return candidate;
        }

        return null;
    }

    /// <summary>Emits an operation on a group, or the one on all the groups that share its name.</summary>
    private void EmitGroupOperation(Op op, Op sharedOp, GroupReference group)
    {
        if (group.Name is null)
        {
            Emit(op, Checked(group.Number));
            TopReference = Math.Max(TopReference, group.Number);
            return;
        }

        GroupName name = FindName(group.Name) ?? throw NoSuchGroup();
        if (name.Shared)
        {
            (int index, int count) = GroupsOf(group.Name);
            Emit(sharedOp, index, count);
        }
        else
        {
            Emit(op, name.Number);
            TopReference = Math.Max(TopReference, name.Number);
        }
    }

    private int Checked(int number) => number <= _pattern.GroupCount ? number : throw NoSuchGroup();

    private (int Index, int Count) GroupsOf(string name)
    {
        if (_shared.TryGetValue(name, out (int, int) known))
            return known;

        int index = _sharedGroups.Count;
        foreach (GroupName candidate in _pattern.Names)
        {
            if (string.Equals(candidate.Name, name, StringComparison.Ordinal))
                _sharedGroups.Add(candidate.Number);
        }

        return _shared[name] = (index, _sharedGroups.Count - index);
    }

    /// <summary>What is known in the middle of a branch.</summary>
    private struct BranchState()
    {
        public NeededUnit First = NeededUnit.Unset;
        public NeededUnit Required = NeededUnit.Unset;

        // What they fall back to when the last item turns out to be one that can be left out.
        public NeededUnit FirstWithout = NeededUnit.Unset;
        public NeededUnit RequiredWithout = NeededUnit.Unset;

        /// <summary>Whether the first unit is that of the last group.</summary>
        public bool GroupHasFirst;

        /// <summary>Whether the last item takes a character at least.</summary>
        public bool Matches;

        /// <summary>Whether the last group can match an empty text.</summary>
        public bool GroupCanBeEmpty;

        /// <summary>After an item that does not begin with one certain unit.</summary>
        public void SetOpenItem()
        {
            if (First.IsUnset)
                First = NeededUnit.None;
            FirstWithout = First;
            RequiredWithout = Required;
        }
    }

    private Compiled CompileBranch(GroupBranch branch)
    {
        BranchState state = new();
        bool matches = false;
        bool hasAccept = false;
        foreach (PatternNode item in branch.Items)
        {
            state.Matches = false;
            int start = _code.Count;
            switch (item)
            {
                case CharacterNode character:
                    CompileCharacter(character, ref state);
                    break;

                case SetNode set:
                    Emit(Op.Set, Add(set.Set, set.Origin));
                    state.Matches = true;
                    state.SetOpenItem();
                    break;

                case SpecialNode special:
                    Emit(
                        special.Kind switch
                        {
                            SpecialKind.LineEnd => Op.LineEnd,
                            SpecialKind.Cluster => Op.Cluster,
                            _ => Op.DotCrLf,
                        },
                        0);
                    state.Matches = true;
                    state.SetOpenItem();
                    break;

                case PlaceNode place:
                    CompilePlace(place, ref state);
                    break;

                case GroupNode group:
                    CompileInnerGroup(group, ref state);
                    break;

                case ReferenceNode reference:
                    CompileReference(reference);
                    if (state.First.IsUnset)
                    {
                        state.First = NeededUnit.None;
                        if ((Op)_code[start] == Op.Reference)
                            state.FirstWithout = NeededUnit.None;
                    }

                    break;

                case CallNode call:
                    Emit(Op.Call, NumberOf(call.Group));
                    HasCall = true;
                    state.GroupHasFirst = false;
                    if (state.First.IsUnset)
                        state.First = NeededUnit.None;
                    state.FirstWithout = state.First;
                    break;

                case VerbNode verb:
                    CompileVerb(verb);
                    if (verb.Kind == VerbKind.Accept)
                    {
                        hasAccept = true;
                        if (state.First.IsUnset)
                            state.First = NeededUnit.None;
                    }

                    break;
            }

            if (item.Repeat is { } repeat)
                CompileRepeat(item, start, repeat, ref state);
            matches |= state.Matches && !hasAccept;
        }

        return new Compiled(!matches, state.First, state.Required);
    }

    private int Add(CharSet set, SetOrigin origin)
    {
        _sets.Add(set);
        _origins.Add(origin);
        return _sets.Count - 1;
    }

    private int NumberOf(GroupReference group) => group.Name is null
        ? Checked(group.Number)
        : (FindName(group.Name) ?? throw NoSuchGroup()).Number;

    private void CompileCharacter(CharacterNode node, ref BranchState state)
    {
        state.Matches = true;
        bool isPair = node.Character > 0xFFFF;
        if (node.Variants is null && !(isPair && node.IgnoresCase))
        {
            Emit(Op.Character, node.Character);
        }
        else
        {
            SetOrigin origin = new(SetForm.Letter, Value: node.Character) { HasManyVariants = node.HasManyVariants };
            Emit(Op.Set, Add(node.Variants ?? CharSet.Of(node.Character), origin));
        }

        // More than two forms of a letter are a set to PCRE2, not a character.
        if (node.HasManyVariants)
        {
            if (state.First.IsUnset)
                state.First = state.FirstWithout = NeededUnit.None;
            return;
        }

        bool canBeNeeded = !isPair || !node.IgnoresCase;
        uint flags = node.IgnoresCase ? NeededUnit.IgnoresCase : 0;
        int firstUnit = isPair ? char.ConvertFromUtf32(node.Character)[0] : node.Character;
        int lastUnit = isPair ? char.ConvertFromUtf32(node.Character)[1] : node.Character;
        state.RequiredWithout = state.Required;
        if (!state.First.IsUnset)
        {
            state.FirstWithout = state.First;
            if (canBeNeeded)
                state.Required = new NeededUnit(lastUnit, flags | _varies);
            return;
        }

        state.FirstWithout = NeededUnit.None;
        if (canBeNeeded)
        {
            state.First = new NeededUnit(firstUnit, flags);
            if (isPair)
                state.Required = new NeededUnit(lastUnit, _varies);
        }
        else
        {
            state.First = state.Required = NeededUnit.None;
        }
    }

    private void CompilePlace(PlaceNode place, ref BranchState state)
    {
        if (place.Kind == PlaceKind.ResetStart && _assertionDepth > 0)
            throw new PatternException(@"\K cannot stand in an assertion.");

        Emit(place.Kind switch
        {
            PlaceKind.TextStart => Op.TextStart,
            PlaceKind.SearchStart => Op.SearchStart,
            PlaceKind.ResetStart => Op.ResetStart,
            PlaceKind.NotWordEdge => place.Ascii ? Op.NotAsciiWordEdge : Op.NotWordEdge,
            PlaceKind.WordEdge => place.Ascii ? Op.AsciiWordEdge : Op.WordEdge,
            PlaceKind.TextEndOrLineEnd => Op.TextEndOrLineEnd,
            PlaceKind.TextEnd => Op.TextEnd,
            PlaceKind.Dollar => Op.Dollar,
            PlaceKind.LineDollar => Op.LineDollar,
            PlaceKind.Circumflex => Op.Circumflex,
            _ => Op.LineCircumflex,
        });

        _looksBack |= place.Kind is PlaceKind.TextStart or PlaceKind.WordEdge or PlaceKind.NotWordEdge;

        // What follows the start of a line is not the first unit of the text.
        if (place.Kind == PlaceKind.LineCircumflex && state.First.IsUnset)
            state.First = state.FirstWithout = NeededUnit.None;
        if (place.Kind < PlaceKind.Dollar)
            (state.FirstWithout, state.RequiredWithout) = (state.First, state.Required);
    }

    private void CompileInnerGroup(GroupNode group, ref BranchState state)
    {
        if (group is { Kind: GroupKind.LookAheadNot, Repeat: null } && group.Branches is [{ Items.Count: 0 }])
        {
            Emit(Op.Fail);
            return;
        }

        bool isAssertion = group.LooksBehind || group.Kind is GroupKind.LookAhead or GroupKind.LookAheadNot or
            GroupKind.LookAheadOpen or GroupKind.Scan;
        uint varies = _varies;
        if (isAssertion)
            _assertionDepth++;
        Compiled compiled = CompileGroup(group);
        if (isAssertion)
            _assertionDepth--;

        NeededUnit first = compiled.First;
        NeededUnit required = compiled.Required;
        state.GroupCanBeEmpty = compiled.CanBeEmpty;
        if (group.Condition is { } condition)
        {
            if (condition.Kind == ConditionKind.Define)
            {
                if (group.Branches.Count > 1)
                    throw new PatternException("A definition has one branch.");
                return;
            }

            if (group.Branches.Count > 2)
                throw new PatternException("A condition has two branches at most.");
            if (group.Branches.Count == 1)
                first = required = NeededUnit.None;
            else
                state.Matches = !compiled.CanBeEmpty;
        }
        else if (!isAssertion)
        {
            state.Matches = !compiled.CanBeEmpty;
        }

        state.RequiredWithout = state.Required;
        state.FirstWithout = state.First;
        state.GroupHasFirst = false;
        if (isAssertion)
        {
            if ((group.Kind is GroupKind.LookAhead or GroupKind.LookAheadOpen) && required.Exists && first.Exists)
                state.Required = required;
            return;
        }

        if (state.First.IsUnset && !first.IsUnset)
        {
            state.GroupHasFirst = first.Exists;
            state.First = first.Exists ? first : NeededUnit.None;
            state.FirstWithout = NeededUnit.None;
        }
        else if (first.Exists && !required.Exists)
        {
            required = first with { Flags = first.Flags | varies };
        }

        if (required.Exists)
            state.Required = required;
    }

    private void CompileReference(ReferenceNode reference)
    {
        int form = !reference.IgnoresCase ? 0 : 1 + (int)reference.Rule;
        if (reference.Group.Name is { } text)
        {
            GroupName name = FindName(text) ?? throw NoSuchGroup();
            foreach (GroupName candidate in _pattern.Names)
            {
                if (string.Equals(candidate.Name, text, StringComparison.Ordinal))
                    NoteReference(candidate.Number);
            }

            if (name.Shared)
            {
                (int index, int count) = GroupsOf(text);
                Emit(Op.SharedReference, index, count, form, (int)RepeatKind.Greedy, 1, 1);
                return;
            }
        }

        int number = NumberOf(reference.Group);
        NoteReference(number);
        Emit(Op.Reference, number, form, (int)RepeatKind.Greedy, 1, 1);
    }

    private void NoteReference(int number)
    {
        ReferenceBits |= number < 32 ? 1u << number : 1;
        TopReference = Math.Max(TopReference, number);
    }

    private void CompileVerb(VerbNode verb)
    {
        int argument = -1;
        if (verb.Argument is not null)
        {
            argument = _arguments.Count;
            _arguments.Add(verb.Argument);
        }

        switch (verb.Kind)
        {
            case VerbKind.Accept:
                HasAccept = true;
                for (int i = _openGroups.Count - 1; i >= 0 && _openGroups[i].Depth >= _assertionDepth; i--)
                    Emit(Op.EndCapture, _openGroups[i].Number);
                Emit(_assertionDepth > 0 ? Op.AcceptAssertion : Op.Accept);
                break;
            case VerbKind.Fail:
                Emit(Op.Fail);
                break;
            case VerbKind.Mark:
                Emit(Op.Mark, argument);
                break;
            case VerbKind.Commit:
                Emit(Op.Commit, argument);
                break;
            case VerbKind.Then:
                Emit(Op.Then, argument);
                break;
            default:
                HasSkip = true;
                Emit(verb.Kind == VerbKind.Prune ? Op.Prune : Op.Skip, argument);
                break;
        }
    }

    private void CompileRepeat(PatternNode item, int start, Quantifier repeat, ref BranchState state)
    {
        state.Matches &= repeat.Min > 0;
        if (repeat.Min == 0)
        {
            state.First = state.FirstWithout;
            state.Required = state.RequiredWithout;
        }

        switch ((Op)_code[start])
        {
            case >= Op.Character and <= Op.DotCrLf:
                RepeatSingle(item, start, repeat, ref state);
                break;
            case Op.Reference or Op.SharedReference:
                RepeatReference(start, repeat);
                break;
            case Op.Call:
                RepeatCall(start, repeat, ref state);
                break;
            default:
                RepeatGroup(start, start, repeat.Min, repeat, ref state);
                break;
        }

        if (repeat.Min != repeat.Max)
            _varies |= NeededUnit.Varies;
    }

    private void RepeatSingle(PatternNode item, int start, Quantifier repeat, ref BranchState state)
    {
        if (repeat is { Min: 1, Max: 1 })
            return;

        if (repeat.Min > 1 && item is CharacterNode { HasManyVariants: false, Character: <= 0xFFFF } character)
        {
            state.Required = new NeededUnit(
                character.Character, _varies | (character.IgnoresCase ? NeededUnit.IgnoresCase : 0));
        }

        int op = _code[start];
        int operand = _code[start + 1];
        _code.RemoveRange(start, 2);
        if (repeat.Max == 0)
            return;

        // What the first of them is written as cannot be possessive in PCRE2, so the whole becomes
        // a group that keeps what it has. It takes more steps.
        bool isWrapped = repeat is { Min: 1, Max: not Quantifier.Unlimited, Kind: RepeatKind.Possessive } && IsType(item);
        if (isWrapped)
            repeat = repeat with { Kind = RepeatKind.Greedy };
        Emit(Op.Repeat, KindOf(repeat), repeat.Min, MaxOf(repeat), op, operand);
        if (isWrapped)
            Wrap(start, Op.Atomic);
    }

    /// <summary>Whether an item is neither a character nor a class to PCRE2, but something like <c>\d</c>.</summary>
    private static bool IsType(PatternNode item) => item switch
    {
        CharacterNode character => character.HasManyVariants,
        SetNode set => set.Origin.Form < SetForm.Letter || set.Origin.HasManyVariants,
        _ => true,
    };

    private static int KindOf(Quantifier repeat) =>
        (int)(repeat.Min == repeat.Max ? RepeatKind.Greedy : repeat.Kind);

    private static int MaxOf(Quantifier repeat) => repeat.Max == Quantifier.Unlimited ? int.MaxValue : repeat.Max;

    private void RepeatReference(int start, Quantifier repeat)
    {
        if (repeat is { Min: 1, Max: 1 })
            return;
        if (repeat.Max == 0)
        {
            _code.RemoveRange(start, _code.Count - start);
            return;
        }

        bool isPossessive = repeat.Kind == RepeatKind.Possessive;
        _code[^3] = (int)(isPossessive ? RepeatKind.Greedy : repeat.Kind);
        _code[^2] = repeat.Min;
        _code[^1] = MaxOf(repeat);
        if (isPossessive)
            Wrap(start, Op.Atomic);
    }

    /// <summary>Puts what was emitted from a place on into a group.</summary>
    private void Wrap(int start, Op op)
    {
        int length = _code.Count - start + 2;
        _code.InsertRange(start, [(int)op, length]);
        Emit(Op.Close, length);
    }

    private void RepeatCall(int start, Quantifier repeat, ref BranchState state)
    {
        bool isPossessive = repeat.Kind == RepeatKind.Possessive;
        if (repeat is { Min: 1, Max: 1 } && !isPossessive)
            return;

        int last = start;
        int max = repeat.Max;
        if (repeat.Min > 0 && (repeat.Min != 1 || max != Quantifier.Unlimited))
        {
            int copies = repeat.Min == max ? repeat.Min - 1 : repeat.Min;
            int number = _code[start + 1];
            for (int i = 0; i < copies; i++)
            {
                last = _code.Count;
                Emit(Op.Call, number);
            }

            if (repeat.Min == max)
            {
                if (isPossessive)
                    Wrap(start, Op.Atomic);
                return;
            }

            if (max != Quantifier.Unlimited)
                max -= repeat.Min;
            repeat = repeat with { Min = 0, Max = max };
        }

        // A call becomes a group of its own, which can match nothing for all that is known.
        Wrap(last, Op.Plain);
        state.GroupCanBeEmpty = true;
        state.GroupHasFirst = false;
        RepeatGroup(start, last, repeat.Min, repeat, ref state);
    }

    /// <summary>
    /// Repeats a group by copies of it. Those that have to be there stand next to each other, those
    /// that need not be are nested: <c>x{1,3}</c> is <c>x(?:x(?:x)?)?</c>. The group begins at
    /// <paramref name="start"/>, and the item at <paramref name="itemStart"/>, where copies were made before.
    /// </summary>
    private void RepeatGroup(int itemStart, int start, int min, Quantifier repeat, ref BranchState state)
    {
        bool isPossessive = repeat.Kind == RepeatKind.Possessive;
        Op zero = repeat.Kind == RepeatKind.Lazy ? Op.ZeroLazy : Op.ZeroGreedy;
        int max = repeat.Max;
        if (min == 1 && max == 1 && !isPossessive)
            return;
        if ((Op)_code[start] == Op.Conditional && (Op)_code[start + 2] == Op.IfNever &&
            (Op)_code[start + _code[start + 1]] != Op.Alternative)
        {
            return;
        }

        // To look at the same place for ever is of no use.
        if (Ops.IsAssertion(_code[start]) && max == Quantifier.Unlimited)
            max = min + 1;

        int length = _code.Count - start;
        int zeroAt = -1;
        Stack<int> nested = new();
        if (min == 0)
        {
            if (max == 0)
            {
                _code.Insert(start, (int)Op.Never);
                return;
            }

            if (max is 1 or Quantifier.Unlimited)
            {
                _code.Insert(start, (int)zero);
                zeroAt = start++;
            }
            else
            {
                _code.InsertRange(start, [(int)zero, (int)Op.Plain, 0]);
                nested.Push(start + 1);
                start += 3;
            }

            if (max != Quantifier.Unlimited)
                max--;
        }
        else
        {
            if (min > 1)
            {
                if (state.GroupHasFirst && !state.Required.Exists)
                    state.Required = state.First;
                for (int i = 1; i < min; i++)
                    Copy(start, length);
            }

            if (max != Quantifier.Unlimited)
                max -= min;
        }

        if (max != Quantifier.Unlimited)
        {
            for (int i = max; i >= 1; i--)
            {
                Emit(zero);
                if (i != 1)
                {
                    nested.Push(_code.Count);
                    Emit(Op.Plain, 0);
                }

                Copy(start, length);
            }

            while (nested.TryPop(out int open))
            {
                int distance = _code.Count - open;
                _code[open + 1] = distance;
                Emit(Op.Close, distance);
            }
        }
        else
        {
            CloseRepeat(repeat.Kind, zeroAt, state.GroupCanBeEmpty);
            isPossessive &= min >= 2 || (Op)_code[^2] != Op.ClosePossessive;
        }

        if (isPossessive)
            Wrap(itemStart, Op.Atomic);
    }

    private void Copy(int start, int length)
    {
        _code.EnsureCapacity(_code.Count + length);
        int target = _code.Count;
        CollectionsMarshal.SetCount(_code, target + length);
        Span<int> code = CollectionsMarshal.AsSpan(_code);
        code.Slice(start, length).CopyTo(code[target..]);
    }

    /// <summary>Makes the last copy of a group one that goes back to its start.</summary>
    private void CloseRepeat(RepeatKind kind, int zeroAt, bool canBeEmpty)
    {
        int close = _code.Count - 2;
        int open = close - _code[close + 1];
        bool isPossessive = kind == RepeatKind.Possessive;
        Op closeOp = kind == RepeatKind.Lazy ? Op.CloseLazy : Op.CloseGreedy;

        // (?>x)++ is no other than (?:x)++.
        if ((Op)_code[open] == Op.Atomic && isPossessive)
            _code[open] = (int)Op.Plain;
        if ((Op)_code[open] is Op.Atomic or Op.ScriptRun)
        {
            _code[close] = (int)closeOp;
            return;
        }

        bool isConditional = (Op)_code[open] == Op.Conditional;
        if (canBeEmpty || (isConditional && (Op)_code[open + _code[open + 1]] != Op.Alternative))
        {
            _code[open] = (int)((Op)_code[open] switch
            {
                Op.Capture => Op.EmptyCapture,
                Op.Conditional => Op.EmptyConditional,
                _ => Op.EmptyPlain,
            });
        }

        if (!isPossessive)
        {
            _code[close] = (int)closeOp;
            return;
        }

        if (isConditional)
        {
            bool isEmpty = (Op)_code[open] == Op.EmptyConditional;
            Wrap(open, isEmpty ? Op.EmptyPlainPossessive : Op.PlainPossessive);
            _code[^2] = (int)Op.ClosePossessive;
        }
        else
        {
            _code[open]++;
            _code[close] = (int)Op.ClosePossessive;
        }

        if (zeroAt >= 0)
            _code[zeroAt] = (int)Op.ZeroPossessive;
    }
}
