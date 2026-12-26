namespace Cellwright.Formulas.Patterns;

/// <summary>
/// Reckons how long the program of a pattern would be in PCRE2, which stores distances in 16 bits.
/// <c>(abc){20000}</c> is a mistake there, and so it is one here.
/// </summary>
internal static class PatternSize
{
    private const long MaxSize = 65536;

    /// <exception cref="PatternException">The pattern is too long.</exception>
    public static void Check(ParsedPattern pattern) => Measure(pattern.Root, pattern);

    private static long Measure(GroupNode group, ParsedPattern pattern)
    {
        long size = 4 + ExtraOf(group, pattern);
        foreach (GroupReference scanned in group.Scanned)
            size += 1 + NumbersOf(scanned, pattern);

        for (int i = 0; i < group.Branches.Count; i++)
        {
            GroupBranch branch = group.Branches[i];
            if (i > 0)
                size += 2;
            if (group.LooksBehind && branch.Back.Max > 0)
                size += branch.Back.Min == branch.Back.Max ? 2 : 3;
            foreach (PatternNode item in branch.Items)
            {
                size += Measure(item, pattern);
                if (size > MaxSize)
                    throw new PatternException("The pattern is too long.");
            }
        }

        return size;
    }

    private static int ExtraOf(GroupNode group, ParsedPattern pattern) => group.Condition?.Kind switch
    {
        ConditionKind.Define or ConditionKind.Version => 1,
        ConditionKind.Group or ConditionKind.Call or ConditionKind.CallOrGroup =>
            1 + NumbersOf(group.Condition.Group, pattern),
        null when group.Kind == GroupKind.Capture => 1,
        _ => 0,
    };

    /// <summary>How many numbers it takes to say which group, or which groups of that name.</summary>
    private static int NumbersOf(GroupReference group, ParsedPattern pattern) =>
        group.Name is not null && pattern.Names.Any(name => name.Shared && name.Name == group.Name) ? 2 : 1;

    private static long Measure(PatternNode item, ParsedPattern pattern)
    {
        switch (item)
        {
            case CharacterNode { HasManyVariants: false } character:
                int units = character.Character > 0xFFFF ? 2 : 1;
                return MeasureSingle(1 + units, units, item.Repeat);

            case CharacterNode:
                return MeasureSingle(3, 3, item.Repeat);

            case SetNode { Size: < 17 } set:
                return MeasureSingle(set.Size, set.Size, item.Repeat);

            case SetNode set:
                return set.Size + MeasureTail(item.Repeat);

            case SpecialNode:
                return MeasureSingle(1, 1, item.Repeat);

            case ReferenceNode reference:
                return 1 + NumbersOf(reference.Group, pattern) + (reference.IgnoresCase ? 1 : 0) +
                    MeasureTail(item.Repeat) + (item.Repeat?.Kind == RepeatKind.Possessive ? 4 : 0);

            case CallNode:
                return MeasureCall(item.Repeat);

            case VerbNode verb:
                return verb.Argument is null ? 1 : 3 + verb.Argument.Length;

            case GroupNode group:
                long size = Measure(group, pattern);
                return size + MeasureCopies(size, item.Repeat, group.Kind);

            default:
                return 1;
        }
    }

    private static long MeasureSingle(int size, int operand, Quantifier? repeat)
    {
        if (repeat is null or { Min: 1, Max: 1 } or { Max: 0 })
            return size;
        if (repeat.Min == 0)
            return operand + (repeat.Max is 1 or Quantifier.Unlimited ? 1 : 2);
        if (repeat.Min == 1)
            return repeat.Max == Quantifier.Unlimited ? 1 + operand : size + 2 + operand;
        if (repeat.Min == repeat.Max)
            return 2 + operand;
        return 2 + operand + operand + (repeat.Max == Quantifier.Unlimited || repeat.Max == repeat.Min + 1 ? 1 : 2);
    }

    /// <summary>The length of a repeat that stands behind what it repeats.</summary>
    private static int MeasureTail(Quantifier? repeat) => repeat switch
    {
        null or { Min: 1, Max: 1 } or { Max: 0 } => 0,
        { Min: 0, Max: 1 } or { Min: 0 or 1, Max: Quantifier.Unlimited } => 1,
        _ => 3,
    };

    private static long MeasureCall(Quantifier? repeat)
    {
        if (repeat is null or { Min: 1, Max: 1, Kind: not RepeatKind.Possessive })
            return 2;

        int copies = 0;
        if (repeat.Min > 0 && (repeat.Min != 1 || repeat.Max != Quantifier.Unlimited))
        {
            copies = repeat.Min == repeat.Max ? repeat.Min - 1 : repeat.Min;
            if (repeat.Min == repeat.Max)
                return 2 + 2L * copies + (repeat.Kind == RepeatKind.Possessive ? 4 : 0);
            int max = repeat.Max == Quantifier.Unlimited ? repeat.Max : repeat.Max - repeat.Min;
            repeat = repeat with { Min = 0, Max = max };
        }

        return 6 + 2L * copies + MeasureCopies(6, repeat, GroupKind.Plain);
    }

    private static long MeasureCopies(long size, Quantifier? repeat, GroupKind kind)
    {
        if (repeat is null)
            return 0;

        (int min, int max) = (repeat.Min, repeat.Max);
        bool isPossessive = repeat.Kind == RepeatKind.Possessive;
        if (min == 1 && max == 1 && !isPossessive)
            return 0;
        if (max == Quantifier.Unlimited && kind is (GroupKind.LookAhead or GroupKind.LookAheadNot or
            GroupKind.LookBehind or GroupKind.LookBehindNot or GroupKind.LookAheadOpen or
            GroupKind.LookBehindOpen or GroupKind.Scan))
        {
            max = min + 1;
        }

        long extra = 0;
        if (min == 0)
        {
            if (max == 0)
                return 1;
            extra = max is 1 or Quantifier.Unlimited ? 1 : 5;
            if (max != Quantifier.Unlimited)
                max--;
        }
        else
        {
            extra = (min - 1) * size;
            if (max != Quantifier.Unlimited)
                max -= min;
        }

        if (max != Quantifier.Unlimited && max > 0)
            extra += max * (size + 5) - 4;
        if (isPossessive && (min >= 2 || max != Quantifier.Unlimited || kind == GroupKind.Conditional))
            extra += 4;
        return extra;
    }
}
