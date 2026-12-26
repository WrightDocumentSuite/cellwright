namespace Cellwright.Formulas.Patterns;

/// <summary>
/// What the matcher runs. Each number of <see cref="Code"/> is an operation or something it needs;
/// all links are distances, so that a group can be repeated by copying it.
/// </summary>
internal sealed class PatternProgram
{
    public required PatternSettings Settings { get; init; }

    public required int[] Code { get; init; }

    public required CharSet[] Sets { get; init; }

    /// <summary>Which of the sets are classes; a repeat of one goes back in another way.</summary>
    public required bool[] ClassSets { get; init; }

    /// <summary>The arguments of the verbs.</summary>
    public required string[] Arguments { get; init; }

    /// <summary>The numbers of groups that share a name, one name after the other.</summary>
    public required int[] SharedGroups { get; init; }

    /// <summary>Where the first group of each number begins; 0 is the pattern as a whole.</summary>
    public required int[] GroupStarts { get; init; }

    public required int GroupCount { get; init; }

    /// <summary>The names of the groups, in the order of the pattern.</summary>
    public required IReadOnlyList<GroupName> Names { get; init; }

    /// <summary>Whether <c>(*THEN)</c> is in the pattern, which has to find the branch it is in.</summary>
    public required bool HasThen { get; init; }

    /// <summary>Whether the pattern looks for <c>\r</c> or <c>\n</c> by name.</summary>
    public required bool NamesLineEnd { get; init; }

    /// <summary>Whether the pattern can match an empty text, or cannot tell.</summary>
    public required bool CanBeEmpty { get; init; }

    /// <summary>Whether a match can begin where the search does only.</summary>
    public bool IsAnchored { get; set; }

    /// <summary>Whether a match can begin at the start of a line only.</summary>
    public bool StartsLine { get; set; }

    /// <summary>The unit that every match begins with, or <see cref="NeededUnit.None"/>.</summary>
    public NeededUnit First { get; set; } = NeededUnit.None;

    /// <summary>A unit that every match has, behind the first one.</summary>
    public NeededUnit Required { get; set; } = NeededUnit.None;

    /// <summary>The units that a match can begin with; the last entry stands for all beyond the first 255.</summary>
    public bool[]? StartUnits { get; set; }

    /// <summary>How many characters a match has at least.</summary>
    public int MinLength { get; set; }

    /// <summary>How many characters a lookbehind may go back at most.</summary>
    public required int MaxLookbehind { get; init; }

    public bool IsClass(Op op, int operand) => op == Op.Set && ClassSets[operand];
}

/// <summary>A unit that a pattern cannot do without.</summary>
internal readonly record struct NeededUnit(int Unit, uint Flags)
{
    /// <summary>The unit may be in the other case.</summary>
    public const uint IgnoresCase = 1;

    /// <summary>Something of varying length stands before the unit.</summary>
    public const uint Varies = 2;

    private const uint NoneFlags = 0xFFFFFFFE;
    private const uint UnsetFlags = 0xFFFFFFFF;

    /// <summary>There is no such unit.</summary>
    public static NeededUnit None { get; } = new(0, NoneFlags);

    /// <summary>Nothing that would tell was met so far.</summary>
    public static NeededUnit Unset { get; } = new(0, UnsetFlags);

    public bool Exists => Flags < NoneFlags;

    public bool IsUnset => Flags == UnsetFlags;
}

/// <summary>The operations. What follows each one is said where its length is.</summary>
internal enum Op
{
    End,

    // Places.
    TextStart,
    SearchStart,
    ResetStart,
    NotWordEdge,
    WordEdge,
    NotAsciiWordEdge,
    AsciiWordEdge,
    TextEndOrLineEnd,
    TextEnd,
    Dollar,
    LineDollar,
    Circumflex,
    LineCircumflex,

    // One character: the character, or the number of the set, or nothing.
    Character,
    Set,
    LineEnd,
    Cluster,
    DotCrLf,

    /// <summary>One of those, repeated: kind, minimum, maximum, operation, operand.</summary>
    Repeat,

    /// <summary>What a group has captured: number, case, kind, minimum, maximum.</summary>
    Reference,

    /// <summary>What the first set of several groups has captured: index, count, case, kind, minimum, maximum.</summary>
    SharedReference,

    /// <summary>A call of a group: number.</summary>
    Call,

    // The ends of groups: the way back to the start.
    Alternative,
    Close,
    CloseGreedy,
    CloseLazy,
    ClosePossessive,

    /// <summary>The way back at the start of a lookbehind: length.</summary>
    Back,

    /// <summary>The same with a choice: least and greatest length.</summary>
    BackVarying,

    // The starts of groups: the way to the next branch or the end. The assertions come first.
    LookAhead,
    LookAheadNot,
    LookBehind,
    LookBehindNot,
    LookAheadOpen,
    LookBehindOpen,
    Scan,
    Atomic,
    ScriptRun,
    Plain,
    PlainPossessive,
    Capture,
    CapturePossessive,
    Conditional,

    // The same for groups that are repeated and can match nothing.
    EmptyPlain,
    EmptyPlainPossessive,
    EmptyCapture,
    EmptyCapturePossessive,
    EmptyConditional,

    // Conditions.
    IfGroup,
    IfSharedGroup,
    IfCall,
    IfSharedCall,
    IfNever,
    IfAlways,

    // What stands before a group that can be left out.
    ZeroGreedy,
    ZeroLazy,
    ZeroPossessive,
    Never,

    // Verbs: the number of the argument, or -1.
    Mark,
    Prune,
    Skip,
    Then,
    Commit,
    Fail,
    Accept,
    AcceptAssertion,

    /// <summary>The end of a capture that <see cref="Accept"/> cuts short: number.</summary>
    EndCapture,
}

internal static class Ops
{
    /// <summary>How many numbers an operation takes, its own included.</summary>
    public static int LengthOf(int op) => (Op)op switch
    {
        Op.Character or Op.Set or Op.LineEnd or Op.Cluster or Op.DotCrLf => 2,
        Op.Repeat => 6,
        Op.Reference => 6,
        Op.SharedReference => 7,
        Op.Call => 2,
        >= Op.Alternative and <= Op.Back => 2,
        Op.BackVarying => 3,
        Op.Capture or Op.CapturePossessive or Op.EmptyCapture or Op.EmptyCapturePossessive => 3,
        >= Op.LookAhead and <= Op.EmptyConditional => 2,
        Op.IfGroup or Op.IfCall => 2,
        Op.IfSharedGroup or Op.IfSharedCall => 3,
        >= Op.Mark and <= Op.Commit => 2,
        Op.EndCapture => 2,
        _ => 1,
    };

    public static bool IsAssertion(int op) => (Op)op is >= Op.LookAhead and <= Op.Scan;

    public static bool IsSingle(int op) => (Op)op is >= Op.Character and <= Op.DotCrLf;
}
