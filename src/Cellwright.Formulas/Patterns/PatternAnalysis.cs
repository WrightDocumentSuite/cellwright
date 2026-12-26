namespace Cellwright.Formulas.Patterns;

/// <summary>
/// Finds out what every match of a pattern has to begin with, to contain and to be as long as, so
/// that most places of a text need not be tried.
/// </summary>
internal sealed class PatternAnalysis
{
    /// <summary>What a pattern may be made of before it is given up on.</summary>
    private const int MaxGroups = 1000;

    /// <summary>The highest number of a group that can be referred to for a length to be worked out.</summary>
    private const int MaxReference = 128;

    private const int MaxLength = 65535;

    private readonly PatternProgram _program;
    private readonly PatternCompiler _compiler;
    private readonly int[] _code;
    private readonly int[] _referenceLengths = new int[MaxReference + 1];
    private int _groupCount;

    private PatternAnalysis(PatternProgram program, PatternCompiler compiler)
    {
        _program = program;
        _compiler = compiler;
        _code = program.Code;
    }

    public static void Run(
        PatternProgram program, PatternCompiler compiler, NeededUnit first, NeededUnit required)
    {
        PatternSettings settings = program.Settings;
        if (!settings.NoAutoPossess)
            PatternPossession.Run(program, compiler.Origins, compiler.HasCall);

        PatternAnalysis analysis = new(program, compiler);
        program.IsAnchored = analysis.IsAnchored(0, 0, isFixed: false, toLine: false);
        if (!settings.NoStartOptimization)
            analysis.FindNeeds(first, required);
    }

    private void FindNeeds(NeededUnit first, NeededUnit required)
    {
        if (!first.Exists)
        {
            NeededUnit asserted = FindAssertedUnit(0, inAssertion: false);
            if (asserted.Exists && asserted.Unit != required.Unit)
                first = asserted;
        }

        int length = 0;
        if (first.Exists)
        {
            _program.First = WithCase(first);
            length++;
        }
        else if (!_program.IsAnchored)
        {
            _program.StartsLine = IsAnchored(0, 0, isFixed: false, toLine: true);
        }

        if (required.Exists)
        {
            if (!first.Exists || !char.IsSurrogate((char)first.Unit) || !char.IsLowSurrogate((char)required.Unit))
                length++;
            if (!_program.IsAnchored || (required.Flags & NeededUnit.Varies) != 0)
                _program.Required = WithCase(required);
        }

        if (!first.Exists && !_program.StartsLine)
        {
            _groupCount = 0;
            bool[] units = new bool[256];
            if (AddStartUnits(0, units) == Start.Found)
            {
                length = Math.Max(length, 1);
                UseStartUnits(units);
            }
        }

        if (!_program.CanBeEmpty && !_compiler.HasAccept && _compiler.TopReference <= MaxReference)
        {
            _groupCount = 0;
            Array.Fill(_referenceLengths, -1);
            length = Math.Max(length, LengthOf(0, null));
        }

        _program.MinLength = length;
    }

    private static NeededUnit WithCase(NeededUnit unit) =>
        (unit.Flags & NeededUnit.IgnoresCase) != 0 && UnicodeData.OtherCaseOf(unit.Unit) != unit.Unit
            ? unit with { Flags = NeededUnit.IgnoresCase }
            : unit with { Flags = 0 };

    /// <summary>One unit to begin with, or one letter in both cases, is better than a table.</summary>
    private void UseStartUnits(bool[] units)
    {
        int one = -1;
        int other = -1;
        for (int unit = 0; unit < units.Length; unit++)
        {
            if (!units[unit])
                continue;
            if (unit == 255 || other >= 0 ||
                (one >= 0 && (UnicodeData.CaseSetOf(unit) != 0 || UnicodeData.OtherCaseOf(unit) != one)))
            {
                _program.StartUnits = units;
                return;
            }

            if (one < 0)
                one = unit;
            else
                other = unit;
        }

        // The search for the needed unit begins behind a first unit, but at one from the table.
        if (_program.Required.Exists && (_program.Required.Unit == one || _program.Required.Unit == other))
            _program.Required = NeededUnit.None;
        _program.First = new NeededUnit(one, other >= 0 ? NeededUnit.IgnoresCase : 0);
    }

    /// <summary>The next branch of a group, or its end.</summary>
    private int NextBranch(int at) => at + _code[at + 1];

    private bool IsAlternative(int at) => (Op)_code[at] == Op.Alternative;

    /// <summary>What comes after a group.</summary>
    private int Behind(int at)
    {
        do
            at = NextBranch(at);
        while (IsAlternative(at));
        return at + 2;
    }

    /// <summary>The first operation of a branch that says something about where it can match.</summary>
    private int FirstOfBranch(int at, bool skipAssertions)
    {
        at += Ops.LengthOf(_code[at]);
        while (true)
        {
            switch ((Op)_code[at])
            {
                case Op.LookAheadNot or Op.LookBehind or Op.LookBehindNot or Op.LookBehindOpen when skipAssertions:
                    at = Behind(at);
                    break;
                case >= Op.NotWordEdge and <= Op.AsciiWordEdge when skipAssertions:
                case >= Op.IfGroup and <= Op.IfAlways:
                    at += Ops.LengthOf(_code[at]);
                    break;
                case Op.Never:
                    // PCRE2 goes on behind the first branch of the group.
                    at = NextBranch(at + 1) + 2;
                    break;
                case Op.Conditional or Op.EmptyConditional
                    when (Op)_code[at + 2] == Op.IfNever && !IsAlternative(NextBranch(at)):
                    at = NextBranch(at) + 2;
                    break;
                case >= Op.Mark and <= Op.Commit when _code[at + 1] >= 0:
                    at += 2;
                    break;
                default:
                    return at;
            }
        }
    }

    /// <summary>
    /// Whether all branches of a group begin at the start of the text, or of a line. <c>.*</c> does that
    /// too: if it finds nothing from there, it will find nothing from any other place. That does not hold
    /// for <paramref name="groups"/> that something refers to, one bit for each, nor where what was taken
    /// <paramref name="isFixed"/>.
    /// </summary>
    private bool IsAnchored(int at, uint groups, bool isFixed, bool toLine)
    {
        do
        {
            int first = FirstOfBranch(at, skipAssertions: false);
            if (toLine && (Op)_code[first] == Op.Conditional)
            {
                // Both the assertion that decides and what comes behind it have to be there.
                first += 2;
                if (!Ops.IsAssertion(_code[first]) || !IsAnchored(first, groups, isFixed: true, toLine))
                    return false;
                first = Behind(first);
                first = SkipToFirst(first);
            }

            switch ((Op)_code[first])
            {
                case Op.Plain or Op.PlainPossessive or Op.EmptyPlain or Op.EmptyPlainPossessive:
                    if (!IsAnchored(first, groups, isFixed, toLine))
                        return false;
                    break;

                case Op.Capture or Op.CapturePossessive or Op.EmptyCapture or Op.EmptyCapturePossessive:
                    int number = _code[first + 2];
                    if (!IsAnchored(first, groups | (number < 32 ? 1u << number : 1), isFixed, toLine))
                        return false;
                    break;

                case Op.LookAhead or Op.LookAheadOpen or Op.Atomic:
                    if (!IsAnchored(first, groups, isFixed: true, toLine))
                        return false;
                    break;

                case Op.Conditional or Op.EmptyConditional when !toLine:
                    if (!IsAlternative(NextBranch(first)) || !IsAnchored(first, groups, isFixed, toLine))
                        return false;
                    break;

                case Op.Repeat when _code[first + 2] == 0 && _code[first + 3] == int.MaxValue:
                    if (!IsDot(first + 4, toLine) || (groups & _compiler.ReferenceBits) != 0 || isFixed ||
                        _compiler.HasSkip || _program.Settings.NoDotStarAnchor)
                    {
                        return false;
                    }

                    break;

                case Op.Circumflex:
                case Op.TextStart or Op.SearchStart when !toLine:
                case Op.LineCircumflex when toLine:
                    break;

                default:
                    return false;
            }

            at = NextBranch(at);
        }
        while (IsAlternative(at));
        return true;
    }

    /// <summary>The same as <see cref="FirstOfBranch"/>, from an operation on that may be the one.</summary>
    private int SkipToFirst(int at) => FirstOfBranch(at - 2, skipAssertions: false);

    private bool IsDot(int at, bool toLine) => (Op)_code[at] switch
    {
        Op.DotCrLf => toLine,
        Op.Set => _compiler.Origins[_code[at + 1]].Form == (toLine ? SetForm.Dot : SetForm.Any),
        _ => false,
    };

    /// <summary>The unit that all branches of a group look ahead for.</summary>
    private NeededUnit FindAssertedUnit(int at, bool inAssertion)
    {
        NeededUnit found = NeededUnit.None;
        do
        {
            int first = FirstOfBranch(at, skipAssertions: true);
            NeededUnit unit;
            bool isGroup = false;
            Op op = (Op)_code[first];
            switch (op)
            {
                case Op.Plain or Op.PlainPossessive or Op.Atomic or Op.ScriptRun or Op.LookAhead or Op.LookAheadOpen:
                case Op.Capture or Op.CapturePossessive or Op.EmptyCapture or Op.EmptyCapturePossessive:
                    unit = FindAssertedUnit(first, inAssertion || op is Op.LookAhead or Op.LookAheadOpen);
                    isGroup = true;
                    break;
                case Op.Repeat when _code[first + 2] > 0:
                    unit = inAssertion ? UnitOf(first + 4) : NeededUnit.None;
                    break;
                case Op.Character or Op.Set:
                    unit = inAssertion ? UnitOf(first) : NeededUnit.None;
                    break;
                default:
                    return NeededUnit.None;
            }

            // Letters that are the same are so whether their case matters or not.
            if (!unit.Exists || (found.Exists && (isGroup ? found != unit : found.Unit != unit.Unit)))
                return NeededUnit.None;
            if (!found.Exists)
                found = unit;
            at = NextBranch(at);
        }
        while (IsAlternative(at));
        return found;
    }

    private NeededUnit UnitOf(int at)
    {
        if ((Op)_code[at] == Op.Character)
        {
            int character = _code[at + 1];
            return new NeededUnit(character > 0xFFFF ? char.ConvertFromUtf32(character)[0] : character, 0);
        }

        if ((Op)_code[at] != Op.Set)
            return NeededUnit.None;
        SetOrigin origin = _compiler.Origins[_code[at + 1]];
        return origin is { Form: SetForm.Letter, HasManyVariants: false, Value: <= 0xFFFF }
            ? new NeededUnit(origin.Value, NeededUnit.IgnoresCase)
            : NeededUnit.None;
    }

    /// <summary>What is known about how a group can begin.</summary>
    private enum Start
    {
        /// <summary>It can begin with anything.</summary>
        Unknown,

        /// <summary>All units are known.</summary>
        Found,

        /// <summary>Those of the group are, but it need not take anything.</summary>
        Partly,
    }

    private Start AddStartUnits(int at, bool[] units)
    {
        if (++_groupCount > MaxGroups)
            return Start.Unknown;

        Start result = Start.Found;
        do
        {
            int item = at + Ops.LengthOf(_code[at]);
            bool goesOn = true;
            while (goesOn)
            {
                Op op = (Op)_code[item];
                switch (op)
                {
                    case Op.Circumflex:
                    case >= Op.NotWordEdge and <= Op.AsciiWordEdge:
                        item++;
                        break;

                    case Op.LookAhead or Op.LookAheadOpen when TakesKnownUnit(BehindAssertions(item)):
                        item = BehindAssertions(item);
                        break;

                    case Op.LookAhead or Op.LookAheadOpen or Op.Atomic or Op.ScriptRun:
                    case >= Op.Plain and <= Op.CapturePossessive:
                    case >= Op.EmptyPlain and <= Op.EmptyCapturePossessive:
                        Start inner = AddStartUnits(item, units);
                        if (inner == Start.Unknown)
                            return inner;
                        if (inner == Start.Found)
                            goesOn = false;
                        else
                            item = Behind(item);
                        break;

                    case Op.Alternative:
                        result = Start.Partly;
                        goesOn = false;
                        break;

                    case >= Op.Close and <= Op.ClosePossessive:
                        return Start.Partly;

                    case Op.LookAheadNot or Op.LookBehind or Op.LookBehindNot or Op.LookBehindOpen or Op.Scan:
                        item = Behind(item);
                        break;

                    case Op.ZeroGreedy or Op.ZeroLazy or Op.ZeroPossessive:
                        if (AddStartUnits(item + 1, units) == Start.Unknown)
                            return Start.Unknown;
                        item = Behind(item + 1);
                        break;

                    case Op.Never:
                        item = Behind(item + 1);
                        break;

                    default:
                        int single = op == Op.Repeat ? item + 4 : item;
                        goesOn = op == Op.Repeat && _code[item + 2] == 0;
                        if (!Ops.IsSingle(_code[single]) || (goesOn && HasManyVariants(single)) ||
                            !TryAddUnits(single, units))
                        {
                            return Start.Unknown;
                        }

                        item += Ops.LengthOf(_code[item]);
                        break;
                }
            }

            at = NextBranch(at);
        }
        while (IsAlternative(at));
        return result;
    }

    private int BehindAssertions(int at)
    {
        while (true)
        {
            if (Ops.IsAssertion(_code[at]))
                at = Behind(at);
            else if ((Op)_code[at] is >= Op.NotWordEdge and <= Op.AsciiWordEdge)
                at++;
            else
                return at;
        }
    }

    /// <summary>Whether an operation has to take a character that can be told beforehand.</summary>
    private bool TakesKnownUnit(int at)
    {
        if ((Op)_code[at] == Op.Repeat)
        {
            // The first of x{1,3} stands by itself. Of the other repeats PCRE2 sees those of characters only.
            bool isApart = _code[at + 2] == 1 && _code[at + 3] != int.MaxValue;
            return _code[at + 2] > 0 && TakesKnownUnit(at + 4) &&
                (isApart || (IsLetter(at + 4) && !HasManyVariants(at + 4)));
        }

        return (Op)_code[at] switch
        {
            Op.Character or Op.LineEnd => true,
            Op.Set => _compiler.Origins[_code[at + 1]].Form is SetForm.Letter or SetForm.Horizontal or
                SetForm.Vertical or <= SetForm.Word,
            _ => false,
        };
    }

    private bool IsLetter(int at) =>
        (Op)_code[at] == Op.Character ||
        ((Op)_code[at] == Op.Set && _compiler.Origins[_code[at + 1]].Form == SetForm.Letter);

    /// <summary>Whether an item is a letter of more than two forms, which PCRE2 does not see in all places.</summary>
    private bool HasManyVariants(int at) =>
        (Op)_code[at] == Op.Set && _compiler.Origins[_code[at + 1]].HasManyVariants;

    private bool TryAddUnits(int at, bool[] units)
    {
        switch ((Op)_code[at])
        {
            case Op.Character:
                units[Math.Min(_code[at + 1], 255)] = true;
                return true;
            case Op.LineEnd:
                Add(CharacterClasses.VerticalSpace);
                return true;
            case Op.Set when _compiler.Origins[_code[at + 1]].Form is <= SetForm.Word or SetForm.Horizontal or
                SetForm.Vertical or SetForm.Letter or SetForm.Class or SetForm.OpenClass or SetForm.WideClass:
                Add(_program.Sets[_code[at + 1]]);
                return true;
            default:
                return false;
        }

        void Add(CharSet set)
        {
            for (int i = 0; i < set.RangeCount; i++)
            {
                (int first, int last) = set.Range(i);
                for (int unit = Math.Min(first, 255); unit <= Math.Min(last, 255); unit++)
                    units[unit] = true;
            }
        }
    }

    /// <summary>The groups whose length is being worked out.</summary>
    private sealed record Chain(int Group, Chain? Outer)
    {
        public static bool Has(Chain? chain, int group)
        {
            for (; chain is not null; chain = chain.Outer)
            {
                if (chain.Group == group)
                    return true;
            }

            return false;
        }
    }

    /// <summary>How many characters a group takes at least, or -1 if that is too much to work out.</summary>
    private int LengthOf(int group, Chain? chain)
    {
        Op groupOp = (Op)_code[group];
        if (groupOp is >= Op.EmptyPlain and <= Op.EmptyConditional)
            return 0;
        if (_groupCount++ > MaxGroups)
            return -1;

        int result = -1;
        int length = 0;
        bool callsItself = false;
        int lastCapture = -1;
        int lastCaptureLength = 0;
        int lastCall = -1;
        int lastCallLength = 0;
        int branch = NextBranch(group);
        int at = group + Ops.LengthOf(_code[group]);
        while (true)
        {
            if (length >= MaxLength)
            {
                length = MaxLength;
                at = branch;
            }

            Op op = (Op)_code[at];
            switch (op)
            {
                case Op.Conditional or Op.EmptyConditional when !IsAlternative(NextBranch(at)):
                    at = Behind(at);
                    break;

                case Op.Plain when (Op)_code[at + 2] == Op.Call && (Op)_code[at + 4] == Op.Close:
                    if (!TryAddCall(at + 2))
                        return -1;
                    at += 6;
                    break;

                case Op.Call:
                    if (!TryAddCall(at))
                        return -1;
                    at += 2;
                    break;

                case Op.Plain or Op.PlainPossessive or Op.EmptyPlain or Op.EmptyPlainPossessive:
                case Op.Atomic or Op.ScriptRun or Op.Conditional or Op.EmptyConditional:
                    int inner = LengthOf(at, chain);
                    if (inner < 0)
                        return -1;
                    length += inner;
                    at = Behind(at);
                    break;

                case Op.Capture or Op.CapturePossessive or Op.EmptyCapture or Op.EmptyCapturePossessive:
                    if (_compiler.SharesNumbers || _code[at + 2] != lastCapture)
                    {
                        lastCapture = _code[at + 2];
                        lastCaptureLength = LengthOf(at, chain);
                        if (lastCaptureLength < 0)
                            return -1;
                    }

                    length += lastCaptureLength;
                    at = Behind(at);
                    break;

                case Op.End or (>= Op.Alternative and <= Op.ClosePossessive):
                    if (result < 0 || (!callsItself && length < result))
                        result = length;
                    if (op != Op.Alternative || result == 0)
                        return result;
                    branch = NextBranch(at);
                    at += 2;
                    length = 0;
                    callsItself = false;
                    break;

                case >= Op.LookAhead and <= Op.Scan:
                    at = Behind(at);
                    break;

                case Op.ZeroGreedy or Op.ZeroLazy or Op.ZeroPossessive or Op.Never:
                    at = Behind(at + 1);
                    break;

                case >= Op.Character and <= Op.DotCrLf:
                    length++;
                    at += 2;
                    break;

                case Op.Repeat:
                    length += _code[at + 2];
                    at += 6;
                    break;

                case Op.Reference or Op.SharedReference:
                    if (!TryAddReference(at))
                        return -1;
                    at += Ops.LengthOf(_code[at]);
                    break;

                default:
                    at += Ops.LengthOf(_code[at]);
                    break;
            }
        }

        bool TryAddCall(int call)
        {
            int start = _program.GroupStarts[_code[call + 1]];
            if (start == lastCall)
            {
                length += lastCallLength;
                return true;
            }

            if ((call > start && call < Behind(start)) || Chain.Has(chain, start))
            {
                callsItself = true;
                return true;
            }

            int called = LengthOf(start, new Chain(start, chain));
            if (called < 0)
                return false;
            lastCall = start;
            lastCallLength = called;
            length += called;
            return true;
        }

        bool TryAddReference(int reference)
        {
            int shortest;
            int min = _code[reference + Ops.LengthOf(_code[reference]) - 2];
            if ((Op)_code[reference] == Op.Reference)
            {
                shortest = LengthOfReference(reference, _code[reference + 1]);
            }
            else if (_compiler.SharesNumbers)
            {
                shortest = 0;
            }
            else
            {
                shortest = int.MaxValue;
                for (int i = 0; i < _code[reference + 2] && shortest > 0; i++)
                {
                    int number = _program.SharedGroups[_code[reference + 1] + i];
                    shortest = Math.Min(shortest, LengthOfReference(reference, number));
                }
            }

            if (shortest < 0)
                return false;
            length = (int)Math.Min(MaxLength, length + (long)min * shortest);
            return true;
        }

        int LengthOfReference(int reference, int number)
        {
            if (_referenceLengths[number] >= 0)
                return _referenceLengths[number];

            int start = _program.GroupStarts[number];
            int end = Behind(start);
            int found = 0;
            if (!_compiler.SharesNumbers || !HasGroup(end, number))
            {
                if ((reference > start && reference < end) || Chain.Has(chain, start))
                {
                    callsItself = true;
                }
                else
                {
                    found = LengthOf(start, new Chain(start, chain));
                    if (found < 0)
                        return -1;
                }
            }

            return _referenceLengths[number] = found;
        }
    }

    private bool HasGroup(int from, int number)
    {
        for (int at = from; at < _code.Length; at += Ops.LengthOf(_code[at]))
        {
            if (((Op)_code[at] is Op.Capture or Op.CapturePossessive or Op.EmptyCapture or Op.EmptyCapturePossessive) &&
                _code[at + 2] == number)
            {
                return true;
            }
        }

        return false;
    }
}
