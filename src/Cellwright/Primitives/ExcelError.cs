using System.Collections.Frozen;

namespace Cellwright;

/// <summary>
/// Excel cell error values, including the errors of the dynamic-array and data-type era.
/// </summary>
/// <remarks>
/// Everything from <see cref="Spill"/> on is newer than the file format's own list of error
/// literals. Excel does not write those as text: the cell says <c>#VALUE!</c> for readers that
/// predate them and points, through its value metadata, at an <c>_error</c> rich value that
/// names the real one. Loading resolves that, and saving writes it the same way.
/// </remarks>
public enum ExcelError : byte
{
    /// <summary><c>#NULL!</c> — ranges do not intersect.</summary>
    Null = 0,

    /// <summary><c>#DIV/0!</c> — division by zero.</summary>
    DivisionByZero = 1,

    /// <summary><c>#VALUE!</c> — wrong operand type.</summary>
    Value = 2,

    /// <summary><c>#REF!</c> — invalid cell reference.</summary>
    Reference = 3,

    /// <summary><c>#NAME?</c> — unrecognized defined name or function.</summary>
    Name = 4,

    /// <summary><c>#NUM!</c> — invalid numeric value.</summary>
    Number = 5,

    /// <summary><c>#N/A</c> — value not available.</summary>
    NotAvailable = 6,

    /// <summary><c>#GETTING_DATA</c> — asynchronous data is still loading.</summary>
    GettingData = 7,

    /// <summary><c>#SPILL!</c> — dynamic array result is blocked.</summary>
    Spill = 8,

    /// <summary><c>#CALC!</c> — calculation engine error.</summary>
    Calc = 9,

    /// <summary><c>#CONNECT!</c> — a data connection could not be reached.</summary>
    Connect = 10,

    /// <summary><c>#BLOCKED!</c> — a resource the value needs is blocked.</summary>
    Blocked = 11,

    /// <summary><c>#UNKNOWN!</c> — a data type this version of Excel does not support.</summary>
    Unknown = 12,

    /// <summary><c>#FIELD!</c> — the referenced field does not exist in the data type.</summary>
    Field = 13,
}

/// <summary>
/// Conversions between <see cref="ExcelError"/> and the literal error strings used in xlsx files.
/// </summary>
public static class ExcelErrorText
{
    private static readonly FrozenDictionary<string, ExcelError> Lookup = new Dictionary<string, ExcelError>(StringComparer.Ordinal)
    {
        ["#NULL!"] = ExcelError.Null,
        ["#DIV/0!"] = ExcelError.DivisionByZero,
        ["#VALUE!"] = ExcelError.Value,
        ["#REF!"] = ExcelError.Reference,
        ["#NAME?"] = ExcelError.Name,
        ["#NUM!"] = ExcelError.Number,
        ["#N/A"] = ExcelError.NotAvailable,
        ["#GETTING_DATA"] = ExcelError.GettingData,
        ["#SPILL!"] = ExcelError.Spill,
        ["#CALC!"] = ExcelError.Calc,
        ["#CONNECT!"] = ExcelError.Connect,
        ["#BLOCKED!"] = ExcelError.Blocked,
        ["#UNKNOWN!"] = ExcelError.Unknown,
        ["#FIELD!"] = ExcelError.Field,
    }.ToFrozenDictionary();

    private static readonly FrozenDictionary<string, ExcelError>.AlternateLookup<ReadOnlySpan<char>> SpanLookup =
        Lookup.GetAlternateLookup<ReadOnlySpan<char>>();

    /// <summary>Returns the literal Excel representation, e.g. <c>#DIV/0!</c>.</summary>
    public static string ToText(this ExcelError error) => error switch
    {
        ExcelError.Null => "#NULL!",
        ExcelError.DivisionByZero => "#DIV/0!",
        ExcelError.Value => "#VALUE!",
        ExcelError.Reference => "#REF!",
        ExcelError.Name => "#NAME?",
        ExcelError.Number => "#NUM!",
        ExcelError.NotAvailable => "#N/A",
        ExcelError.GettingData => "#GETTING_DATA",
        ExcelError.Spill => "#SPILL!",
        ExcelError.Calc => "#CALC!",
        ExcelError.Connect => "#CONNECT!",
        ExcelError.Blocked => "#BLOCKED!",
        ExcelError.Unknown => "#UNKNOWN!",
        ExcelError.Field => "#FIELD!",
        _ => throw new ArgumentOutOfRangeException(nameof(error)),
    };

    /// <summary>
    /// The <c>errorType</c> an <c>_error</c> rich value names this error by, or -1 for an error
    /// the cell's own <c>v</c> element can spell. Excel refuses a file that writes one of the
    /// newer errors as text, so these are the ones that must go through a rich value.
    /// </summary>
    internal static int RichErrorType(this ExcelError error) => error switch
    {
        ExcelError.Spill => 8,
        ExcelError.Connect => 9,
        ExcelError.Blocked => 10,
        ExcelError.Unknown => 11,
        ExcelError.Field => 12,
        ExcelError.Calc => 13,
        _ => -1,
    };

    /// <summary>
    /// The error an <c>_error</c> rich value of the given type stands for, as Excel reads it.
    /// Types Excel itself shows as the cell's fallback are not mapped.
    /// </summary>
    internal static bool TryFromRichErrorType(int errorType, out ExcelError error)
    {
        (bool known, error) = errorType switch
        {
            3 => (true, ExcelError.Reference),
            4 => (true, ExcelError.Name),
            6 => (true, ExcelError.NotAvailable),
            8 => (true, ExcelError.Spill),
            9 => (true, ExcelError.Connect),
            10 => (true, ExcelError.Blocked),
            11 => (true, ExcelError.Unknown),
            12 => (true, ExcelError.Field),
            13 => (true, ExcelError.Calc),
            _ => (false, ExcelError.Value),
        };
        return known;
    }

    /// <summary>Tries to interpret <paramref name="text"/> as a literal Excel error string.</summary>
    public static bool TryParse(ReadOnlySpan<char> text, out ExcelError error) =>
        SpanLookup.TryGetValue(text, out error);
}
