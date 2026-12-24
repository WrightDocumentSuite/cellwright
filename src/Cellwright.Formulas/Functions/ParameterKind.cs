namespace Cellwright.Formulas.Functions;

/// <summary>
/// How a parameter takes a range or an array. Either the function is made for the whole of it,
/// or it is made for one value — and then Excel runs the function once per value and answers
/// with an array.
/// </summary>
/// <remarks>
/// The kinds are finer than that because of formulas from before dynamic arrays. Those took a
/// single value in fixed places, and which places depends on the parameter as well as on what
/// surrounds the call: see <see cref="Parsing.FormulaReadings"/>.
/// </remarks>
internal enum ParameterKind : byte
{
    /// <summary>One value: the number of <c>ABS</c>, the criterion of <c>SUMIF</c>.</summary>
    Value,

    /// <summary>
    /// One value, and a range is refused with <c>#VALUE!</c>: the functions that came from the
    /// Analysis ToolPak. An array computed from the same range is taken value by value.
    /// </summary>
    Strict,

    /// <summary>
    /// As <see cref="Strict"/>, for something that is either true or false. Any other argument of
    /// a function from the Analysis ToolPak has to be more than that.
    /// </summary>
    StrictFlag,

    /// <summary>One value, which the function reads from the first cell of a range: <c>N</c>, <c>T</c>.</summary>
    FirstCell,

    /// <summary>
    /// One value, and an old formula took a single one even inside <c>SUMPRODUCT</c>: what
    /// <c>VLOOKUP</c> looks for, the row and column of <c>INDEX</c>.
    /// </summary>
    Single,

    /// <summary>
    /// The column of <c>VLOOKUP</c>: the function goes through several of them by itself, for the
    /// one line it found. Single in an old formula everywhere but inside <c>SUMPRODUCT</c>.
    /// </summary>
    Position,

    /// <summary>
    /// A flag of a function that computes with arrays, always single in an old formula: <c>const</c>
    /// of <c>LINEST</c>. Of a range it is the first cell.
    /// </summary>
    Option,

    /// <summary>What a function decides by: the condition of <c>IF</c>, the index of <c>CHOOSE</c>.</summary>
    Condition,

    /// <summary>
    /// What a function may hand on: whole while the decision is one value, element by element
    /// when there is a decision per element.
    /// </summary>
    Choice,

    /// <summary>
    /// What <c>XLOOKUP</c> answers with when it finds nothing: whole for a single key. For each
    /// of several keys it is one value, and a reference is not taken for one.
    /// </summary>
    Fallback,

    /// <summary>A range or an array as a whole: the numbers of <c>SUM</c>, the values <c>MATCH</c> searches.</summary>
    Range,

    /// <summary>
    /// As <see cref="Range"/>, but an old formula computed what stands here from single values
    /// even inside <c>SUMPRODUCT</c>: the table of <c>VLOOKUP</c>.
    /// </summary>
    LookupTable,

    /// <summary>
    /// A range or an array as a whole, and even an old formula computed the expression in this
    /// place over whole ranges: the arguments of <c>SUMPRODUCT</c>.
    /// </summary>
    Array,

    /// <summary>
    /// As <see cref="Array"/>, except that a function handing on a reference in this place —
    /// <c>OFFSET</c>, <c>CHOOSE</c> — went by what surrounds the call: the source of <c>INDEX</c>.
    /// </summary>
    ArrayOrReference,

    /// <summary>A range as a whole. A value where a range belongs is <c>#VALUE!</c>: the range of <c>SUMIF</c>.</summary>
    Reference,

    /// <summary>
    /// A range or an array as a whole, in whose place an old formula took single values of a
    /// range but not of an array: <c>TRANSPOSE</c>.
    /// </summary>
    Table,

    /// <summary>The argument of <c>TYPE</c>, which tells an array from a value.</summary>
    Any,
}

/// <summary>What comes out of a function, as far as a formula from before dynamic arrays cares.</summary>
internal enum ResultKind : byte
{
    /// <summary>One value, unless the function was run once per element of something.</summary>
    Value,

    /// <summary>An array by nature: <c>TRANSPOSE</c>, <c>FILTER</c>, <c>XLOOKUP</c> with a wide result.</summary>
    Array,

    /// <summary>What an argument points at, or an argument itself: <c>INDEX</c>, <c>OFFSET</c>, <c>IF</c>.</summary>
    Reference,

    /// <summary>One value per row or column of a range: <c>ROW</c>, <c>COLUMN</c>.</summary>
    Position,

    /// <summary>As <see cref="Position"/>, for the functions whose own arguments never see what surrounds the call.</summary>
    Property,
}

/// <summary>
/// What a function that takes an array whole makes of elements that are ranges, which is what
/// <c>OFFSET</c> returns for several positions at once.
/// </summary>
internal enum RangeElements : byte
{
    /// <summary>An error in place of each, like anything that asks such an element for its value.</summary>
    Errors,

    /// <summary>The first cell of each.</summary>
    FirstCells,

    /// <summary><c>#N/A</c> in place of each.</summary>
    NotAvailable,

    /// <summary>Nothing at all.</summary>
    Nothing,
}

/// <summary>The references to several areas at once that a function can work with.</summary>
[Flags]
internal enum SeveralAreas : byte
{
    None = 0,

    /// <summary>Areas of one sheet: <c>(A1:A9,C1:C9)</c>.</summary>
    OfOneSheet = 1,

    /// <summary>The same area of several sheets: <c>Jan:Mar!A1:A9</c>.</summary>
    AcrossSheets = 2,

    Any = OfOneSheet | AcrossSheets,
}

/// <summary>What the kinds of parameters have in common.</summary>
internal static class ParameterKinds
{
    /// <summary>Whether a function is run once per cell of a range that is given here.</summary>
    public static bool TakesRangesApart(this ParameterKind kind) =>
        kind is ParameterKind.Value or ParameterKind.Single or ParameterKind.Condition;

    /// <summary>
    /// Whether a function is run once per element of an array that is given here. The parameters
    /// that make something of a range, or refuse it, still take one element of an array at a time.
    /// </summary>
    public static bool TakesArraysApart(this ParameterKind kind) =>
        kind.TakesRangesApart() || kind is ParameterKind.Strict or ParameterKind.StrictFlag or ParameterKind.FirstCell or
            ParameterKind.Option or ParameterKind.Reference;
}
