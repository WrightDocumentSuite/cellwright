namespace Cellwright.Formulas.Patterns;

/// <summary>A pattern that cannot be used. Nobody outside of this folder gets to see it.</summary>
internal sealed class PatternException(string message) : Exception(message);

/// <summary>What the options at the start of a pattern, such as <c>(*CRLF)</c>, say about the whole of it.</summary>
internal sealed class PatternSettings
{
    public LineEnd LineEnd { get; set; } = LineEnd.AnyCrLf;

    /// <summary>Whether <c>\R</c> takes only the ends of lines with <c>\r</c> and <c>\n</c>.</summary>
    public bool ShortLineEnds { get; set; }

    public bool TurkishCase { get; set; }
    public bool NotEmpty { get; set; }
    public bool NotEmptyAtStart { get; set; }
    public bool NoAutoPossess { get; set; }
    public bool NoDotStarAnchor { get; set; }
    public bool NoStartOptimization { get; set; }
    public long StepLimit { get; set; } = uint.MaxValue;
    public long DepthLimit { get; set; } = uint.MaxValue;
    public long HeapLimit { get; set; } = uint.MaxValue;
}

/// <summary>What ends a line, to <c>^</c>, <c>$</c> and the dot.</summary>
internal enum LineEnd
{
    Cr, Lf, CrLf, Nul, Any, AnyCrLf,
}

/// <summary>What the text of a pattern says, before it is made into a program.</summary>
internal sealed class ParsedPattern
{
    public required PatternSettings Settings { get; init; }

    /// <summary>The pattern as a whole.</summary>
    public required GroupNode Root { get; init; }

    /// <summary>The highest number that a capturing group has.</summary>
    public required int GroupCount { get; init; }

    /// <summary>The names of groups, in the order of the pattern.</summary>
    public required IReadOnlyList<GroupName> Names { get; init; }

    /// <summary>Whether several groups may have one number, after <c>(?|</c>.</summary>
    public required bool SharesNumbers { get; init; }

    /// <summary>Whether the pattern looks for <c>\r</c> or <c>\n</c> by name.</summary>
    public required bool NamesLineEnd { get; init; }

    /// <summary>The greatest length of a branch of a lookbehind.</summary>
    public int MaxLookbehind { get; set; }
}

internal sealed class GroupName(string name, int number)
{
    public string Name { get; } = name;

    public int Number { get; } = number;

    /// <summary>Whether another group has the name too.</summary>
    public bool Shared { get; set; }
}

/// <summary>How often an item is to be there, and how the matcher goes about it.</summary>
internal sealed record Quantifier(int Min, int Max, RepeatKind Kind)
{
    /// <summary>The greatest number of times where there is none; greater than any that can be written.</summary>
    public const int Unlimited = 65536;
}

internal enum RepeatKind
{
    Greedy, Lazy, Possessive,
}

/// <summary>One item of a pattern, with the options that were in force where it stands worked in.</summary>
internal abstract class PatternNode
{
    public Quantifier? Repeat { get; set; }
}

/// <summary>One character that has to be there.</summary>
internal sealed class CharacterNode : PatternNode
{
    public required int Character { get; init; }

    /// <summary>Whether case does not matter.</summary>
    public required bool IgnoresCase { get; init; }

    /// <summary>The characters that will do as well, if there are any.</summary>
    public required CharSet? Variants { get; init; }

    /// <summary>Whether there are more of them than one letter in two cases.</summary>
    public required bool HasManyVariants { get; init; }
}

/// <summary>One character out of a set.</summary>
internal sealed class SetNode(CharSet set, SetOrigin origin, int size) : PatternNode
{
    public CharSet Set { get; } = set;

    public SetOrigin Origin { get; } = origin;

    /// <summary>How long it is in the code of PCRE2, which has a limit.</summary>
    public int Size { get; } = size;

    /// <summary>Whether it is a class that has another one in it.</summary>
    public bool HasNested { get; init; }

    /// <summary>Whether it is a class that was reckoned out with operators.</summary>
    public bool HasOperators { get; init; }
}

/// <summary>
/// How a set was written. The characters alone would do for matching, but PCRE2 looks for short cuts
/// by the way of writing, and what it finds decides how many steps a match takes.
/// </summary>
/// <param name="Form">The way of writing.</param>
/// <param name="Kind">What a property is about.</param>
/// <param name="Value">The value of a property, or a letter as it was written.</param>
internal readonly record struct SetOrigin(SetForm Form, PropertyKind Kind = default, int Value = 0)
{
    public bool IsProperty => Form is SetForm.Property or SetForm.NotProperty;

    /// <summary>For one letter, or all but one: whether it has more than two forms that differ in case.</summary>
    public bool HasManyVariants { get; init; }
}

/// <summary>The ways of writing a set, and what can stand in their place behind a repeat.</summary>
internal enum SetForm
{
    // The order of the table that says what can stand behind what.
    NotDigit,
    Digit,
    NotSpace,
    Space,
    NotWord,
    Word,

    /// <summary>The dot that stops at the end of a line.</summary>
    Dot,

    /// <summary>Any character at all.</summary>
    Any,

    /// <summary>One unit of a character; there is no such thing here.</summary>
    Unit,
    NotProperty,
    Property,
    LineEnd,
    NotHorizontal,
    Horizontal,
    NotVertical,
    Vertical,
    Cluster,
    TextEndOrLineEnd,
    TextEnd,
    Dollar,
    LineDollar,

    /// <summary>One character, or the forms of it that differ in case.</summary>
    Letter,

    /// <summary>All but one character and its forms.</summary>
    NotLetter,

    /// <summary>A class of the first 256 characters.</summary>
    Class,

    /// <summary>A class of some of them and of all characters beyond.</summary>
    OpenClass,

    /// <summary>A class that tells the characters beyond the first 256 apart.</summary>
    WideClass,

    /// <summary>A class that is only what some characters beyond the first 256 are not.</summary>
    NotWideClass,

    /// <summary>A class with properties, or one that was reckoned out from others.</summary>
    MixedClass,
}

/// <summary>An item that matches characters but is not one of a set.</summary>
internal sealed class SpecialNode(SpecialKind kind) : PatternNode
{
    public SpecialKind Kind { get; } = kind;
}

internal enum SpecialKind
{
    /// <summary><c>\R</c>.</summary>
    LineEnd,

    /// <summary><c>\X</c>.</summary>
    Cluster,

    /// <summary>The dot where only <c>\r\n</c> ends a line.</summary>
    DotCrLf,
}

/// <summary>An item that looks at a place and takes nothing.</summary>
internal sealed class PlaceNode(PlaceKind kind, bool ascii = false) : PatternNode
{
    public PlaceKind Kind { get; } = kind;

    /// <summary>Whether words are made of ASCII only.</summary>
    public bool Ascii { get; } = ascii;
}

internal enum PlaceKind
{
    /// <summary><c>\A</c>.</summary>
    TextStart,

    /// <summary><c>\G</c>.</summary>
    SearchStart,

    /// <summary><c>\K</c>: what was taken so far does not belong to the match.</summary>
    ResetStart,

    /// <summary><c>\B</c>.</summary>
    NotWordEdge,

    /// <summary><c>\b</c>.</summary>
    WordEdge,

    /// <summary><c>\Z</c>.</summary>
    TextEndOrLineEnd,

    /// <summary><c>\z</c>.</summary>
    TextEnd,

    /// <summary><c>$</c>.</summary>
    Dollar,

    /// <summary><c>$</c> when every line has an end.</summary>
    LineDollar,

    /// <summary><c>^</c>.</summary>
    Circumflex,

    /// <summary><c>^</c> when every line has a start.</summary>
    LineCircumflex,
}

/// <summary>What stands between two parentheses.</summary>
internal sealed class GroupNode(GroupKind kind, int number = 0) : PatternNode
{
    public GroupKind Kind { get; } = kind;

    /// <summary>The number of a capturing group.</summary>
    public int Number { get; } = number;

    public List<GroupBranch> Branches { get; } = [new GroupBranch()];

    /// <summary>The group that this one stands in.</summary>
    public GroupNode? Parent { get; set; }

    /// <summary>What decides between the branches of a <see cref="GroupKind.Conditional"/>.</summary>
    public ConditionNode? Condition { get; init; }

    /// <summary>The groups whose texts a <see cref="GroupKind.Scan"/> goes through.</summary>
    public List<GroupReference> Scanned { get; } = [];

    /// <summary>Whether the assertion is the condition of the group around it.</summary>
    public bool IsCondition { get; init; }

    public bool LooksBehind => Kind is GroupKind.LookBehind or GroupKind.LookBehindNot or GroupKind.LookBehindOpen;
}

/// <summary>One of the alternatives of a group.</summary>
internal sealed class GroupBranch
{
    public List<PatternNode> Items { get; } = [];

    /// <summary>How far back a lookbehind goes at least and at most, in characters.</summary>
    public (int Min, int Max) Back { get; set; }
}

internal enum GroupKind
{
    Capture,
    Plain,
    Atomic,
    LookAhead,
    LookAheadNot,
    LookBehind,
    LookBehindNot,

    /// <summary>A lookahead that can be gone back into.</summary>
    LookAheadOpen,

    /// <summary>A lookbehind that can be gone back into.</summary>
    LookBehindOpen,

    /// <summary>A stretch whose characters must be of one script.</summary>
    ScriptRun,
    Conditional,

    /// <summary>A pattern for what other groups have captured.</summary>
    Scan,
}

/// <summary>A group that is called by its name or by its number.</summary>
internal readonly record struct GroupReference(int Number, string? Name);

/// <summary>What a conditional group asks.</summary>
internal sealed record ConditionNode(ConditionKind Kind, GroupReference Group = default, bool Holds = false);

internal enum ConditionKind
{
    /// <summary>The assertion that the first branch begins with.</summary>
    Assertion,

    /// <summary>Whether a group has captured something.</summary>
    Group,

    /// <summary>Whether the matcher is in a call of a group.</summary>
    Call,

    /// <summary>The same, by a name that may as well be that of a group to be set: <c>(?(R1)</c>.</summary>
    CallOrGroup,

    /// <summary>Never: the group is there to be called.</summary>
    Define,

    /// <summary>A comparison with the release of PCRE2, answered already.</summary>
    Version,
}

/// <summary>The text that a group has captured, once more.</summary>
internal sealed class ReferenceNode(GroupReference group, bool ignoresCase, CaseRule rule) : PatternNode
{
    public GroupReference Group { get; } = group;

    public bool IgnoresCase { get; } = ignoresCase;

    public CaseRule Rule { get; } = rule;
}

/// <summary>The pattern of a group, once more; number 0 is the pattern as a whole.</summary>
internal sealed class CallNode(GroupReference group) : PatternNode
{
    public GroupReference Group { get; } = group;
}

/// <summary>A verb, such as <c>(*SKIP)</c>.</summary>
internal sealed class VerbNode(VerbKind kind, string? argument = null) : PatternNode
{
    public VerbKind Kind { get; } = kind;

    public string? Argument { get; } = argument;
}

internal enum VerbKind
{
    Mark, Accept, Fail, Commit, Prune, Skip, Then,
}
