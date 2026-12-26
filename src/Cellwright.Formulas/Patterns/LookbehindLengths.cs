namespace Cellwright.Formulas.Patterns;

/// <summary>
/// Finds how far back the branches of every lookbehind go. The matcher steps back that far and
/// goes on from there, so a branch without a limit is a mistake.
/// </summary>
/// <remarks>
/// In PCRE2 10.46 what does this has not heard of classes in classes, and Excel has the same: with a
/// lookbehind anywhere in the pattern no class can have operators, and in it none can have another.
/// </remarks>
internal sealed class LookbehindLengths
{
    private const int MaxLength = 65535;
    private const int MaxVariableLength = 255;
    private const int MaxBranches = 2000;

    private readonly ParsedPattern _pattern;
    private readonly GroupNode?[] _groups;
    private readonly (int Min, int Max)?[] _known;
    private readonly Stack<GroupNode> _calls = new();
    private int _branches;

    private LookbehindLengths(ParsedPattern pattern)
    {
        _pattern = pattern;
        _groups = new GroupNode?[pattern.GroupCount + 1];
        _known = new (int, int)?[pattern.GroupCount + 1];
    }

    /// <exception cref="PatternException">A lookbehind goes back without a limit, or too far.</exception>
    public static void Set(ParsedPattern pattern)
    {
        LookbehindLengths lengths = new(pattern);
        if (!lengths.Collect(pattern.Root))
            return;
        lengths.Visit(pattern.Root);
    }

    /// <summary>Notes the first group of every number, and whether anything looks back.</summary>
    private bool Collect(GroupNode group)
    {
        bool looksBehind = group.LooksBehind;
        if (group.Kind == GroupKind.Capture)
            _groups[group.Number] ??= group;
        foreach (GroupBranch branch in group.Branches)
        {
            foreach (PatternNode item in branch.Items)
            {
                if (item is GroupNode inner)
                    looksBehind |= Collect(inner);
            }
        }

        return looksBehind;
    }

    private void Visit(GroupNode group)
    {
        if (group.LooksBehind)
        {
            SetGroup(group);
            return;
        }

        foreach (GroupBranch branch in group.Branches)
        {
            foreach (PatternNode item in branch.Items)
            {
                if (item is GroupNode inner)
                    Visit(inner);
                else if (item is SetNode { HasOperators: true })
                    throw new PatternException("A class has operators, which cannot be with a lookbehind.");
            }
        }
    }

    private void SetGroup(GroupNode group)
    {
        int least = int.MaxValue;
        int greatest = 0;
        bool varies = false;
        foreach (GroupBranch branch in group.Branches)
        {
            (int min, int max) = branch.Back = MeasureBranch(group, branch);
            varies |= min != max;
            least = Math.Min(least, min);
            greatest = Math.Max(greatest, max);
        }

        _pattern.MaxLookbehind = Math.Max(_pattern.MaxLookbehind, greatest);
        if (!varies)
            return;
        if (greatest > MaxVariableLength)
            throw new PatternException("The lookbehind goes back too far.");
        foreach (GroupBranch branch in group.Branches)
            branch.Back = (least, branch.Back.Max);
    }

    private (int Min, int Max) MeasureBranch(GroupNode group, GroupBranch branch)
    {
        if (_branches++ > MaxBranches)
            throw new PatternException("The lookbehind is too complicated.");

        int min = 0;
        int max = 0;
        foreach (PatternNode item in branch.Items)
        {
            if (item is VerbNode { Kind: VerbKind.Accept or VerbKind.Fail })
                break;

            (int itemMin, int itemMax) = Measure(group, item);
            max += itemMax;
            if (max > MaxLength)
                throw TooLong();
            min += itemMin;

            if (item.Repeat is not { } repeat || IsLookahead(item))
                continue;
            if (repeat.Max == Quantifier.Unlimited)
                throw new PatternException("The lookbehind has no limit.");
            min += (repeat.Min - 1) * itemMin;
            long total = max + (repeat.Max - 1L) * itemMax;
            max = total <= MaxLength ? (int)total : throw TooLong();
        }

        return (min, max);
    }

    private static PatternException TooLong() => new("The lookbehind goes back too far.");

    private static bool IsLookahead(PatternNode item) => item is GroupNode
    {
        Kind: GroupKind.LookAhead or GroupKind.LookAheadNot or GroupKind.LookAheadOpen or GroupKind.Scan,
    };

    private (int Min, int Max) Measure(GroupNode around, PatternNode item)
    {
        switch (item)
        {
            case SetNode { HasNested: true }:
                throw new PatternException("A class is in another one, which cannot be in a lookbehind.");

            case CharacterNode or SetNode or SpecialNode { Kind: SpecialKind.DotCrLf }:
                return (1, 1);

            case SpecialNode { Kind: SpecialKind.LineEnd }:
                return (1, 2);

            case SpecialNode:
                throw new PatternException("The lookbehind has no limit.");

            case ReferenceNode reference:
                return MeasureCalled(around, reference.Group, isReference: true);

            case CallNode call:
                return MeasureCalled(around, call.Group, isReference: false);

            case GroupNode { LooksBehind: true } group:
                SetGroup(group);
                return default;

            case GroupNode group when IsLookahead(group):
                Visit(group);
                return default;

            case GroupNode { Condition.Kind: ConditionKind.Define }:
                return default;

            case GroupNode group:
                return MeasureGroup(group);

            default:
                return default;
        }
    }

    private (int Min, int Max) MeasureGroup(GroupNode group)
    {
        bool isKept = group.Kind == GroupKind.Capture && !_pattern.SharesNumbers;
        if (isKept && _known[group.Number] is { } known)
            return known;

        int min = int.MaxValue;
        int max = 0;
        foreach (GroupBranch branch in group.Branches)
        {
            (int branchMin, int branchMax) = MeasureBranch(group, branch);
            min = Math.Min(min, branchMin);
            max = Math.Max(max, branchMax);
        }

        if (isKept)
            _known[group.Number] = (min, max);
        return (min, max);
    }

    private (int Min, int Max) MeasureCalled(GroupNode around, GroupReference called, bool isReference)
    {
        int number = called.Number;
        bool isShared = _pattern.SharesNumbers;
        if (called.Name is not null)
        {
            GroupName? name = _pattern.Names.FirstOrDefault(name => name.Name == called.Name);
            number = name?.Number ?? throw NoSuchGroup();
            isShared |= name.Shared;
        }

        if (number > _pattern.GroupCount)
            throw NoSuchGroup();
        if ((isReference && isShared) || number == 0)
            throw Unlimited();

        GroupNode group = _groups[number]!;
        for (GroupNode? outer = around; outer is not null; outer = outer.Parent)
        {
            if (outer == group)
                throw Unlimited();
        }

        if (_calls.Contains(group))
            throw Unlimited();
        _calls.Push(group);
        (int Min, int Max) length = MeasureGroup(group);
        _calls.Pop();
        return length;

        static PatternException NoSuchGroup() => new("There is no such group.");
        static PatternException Unlimited() => new("The lookbehind has no limit.");
    }
}
