using System.Globalization;

namespace Cellwright.Formulas;

/// <summary>
/// Excel's conversion rules between cell values. These are the subtle parts that make an
/// engine agree with Excel: blanks behave as zero or empty text depending on context, text
/// that looks numeric converts, and errors travel outwards untouched.
/// </summary>
internal static class Coercion
{
    /// <summary>The characters a number has as text before it gets an exponent.</summary>
    private const int TextRoom = 20;

    /// <summary>Converts to a number, or returns an error value.</summary>
    public static CellValue ToNumber(in CellValue value, ExcelDateSystem dateSystem) => value.Kind switch
    {
        CellValueKind.Number => value,
        CellValueKind.Blank => CellValue.Number(0),
        CellValueKind.Boolean => CellValue.Number(value.GetBoolean() ? 1 : 0),
        CellValueKind.DateTime or CellValueKind.TimeSpan => CellValue.Number(value.ToSerialNumber(dateSystem)),
        CellValueKind.Error => value,
        _ => ParseNumber(value.GetText(), dateSystem),
    };

    /// <summary>Converts to text the way <c>&amp;</c> and text functions do.</summary>
    public static string ToText(in CellValue value, ExcelDateSystem dateSystem) => value.Kind switch
    {
        CellValueKind.Blank => "",
        CellValueKind.Text => value.GetText(),
        CellValueKind.Boolean => value.GetBoolean() ? "TRUE" : "FALSE",
        CellValueKind.Number => FormatNumber(value.GetNumber()),
        CellValueKind.DateTime or CellValueKind.TimeSpan => FormatNumber(value.ToSerialNumber(dateSystem)),
        _ => value.ToString(),
    };

    /// <summary>Converts to a logical value, or returns an error.</summary>
    public static CellValue ToBoolean(in CellValue value) => value.Kind switch
    {
        CellValueKind.Boolean => value,
        CellValueKind.Blank => CellValue.Boolean(false),
        CellValueKind.Number => CellValue.Boolean(value.GetNumber() != 0),
        CellValueKind.Error => value,
        CellValueKind.Text => ParseBoolean(value.GetText()),
        _ => CellValue.Boolean(value.ToSerialNumber() != 0),
    };

    /// <summary>
    /// Compares two values with Excel's ordering: numbers sort before text, which sorts before
    /// logicals. A blank takes the type of the value it is compared with. Numbers are the same
    /// when their first fifteen digits are, see <see cref="CompareNumbers"/>.
    /// </summary>
    public static int Compare(in CellValue left, in CellValue right, ExcelDateSystem dateSystem)
    {
        int leftRank = TypeRank(left, right);
        int rightRank = TypeRank(right, left);
        if (leftRank != rightRank)
            return leftRank.CompareTo(rightRank);

        return leftRank switch
        {
            0 => CompareNumbers(ToNumberOrZero(left, dateSystem), ToNumberOrZero(right, dateSystem)),
            1 => TextOrder.Compare(TextOrEmpty(left), TextOrEmpty(right)),
            _ => BooleanOrFalse(left).CompareTo(BooleanOrFalse(right)),
        };
    }

    /// <summary>
    /// Compares two numbers by their first fifteen digits, which makes <c>0.1+0.2=0.3</c> true.
    /// Excel does so for its comparison operators, <c>SWITCH</c> and the criteria of
    /// <c>COUNTIF</c>. Lookups, sorting and <c>DELTA</c> compare the numbers as they are.
    /// </summary>
    public static int CompareNumbers(double left, double right)
    {
        // Two numbers that are written the same are no further apart than one in the last digit.
        int order = left.CompareTo(right);
        bool isClose = Math.Abs(left - right) <= Math.Min(Math.Abs(left), Math.Abs(right)) * 1.1e-14;
        return order != 0 && isClose && FirstDigits(left) == FirstDigits(right) ? 0 : order;
    }

    /// <summary>
    /// The first fifteen digits of a number and its power of ten. Exactly half of the last digit
    /// counts as a whole one: <c>2^52+9</c> ends with 510, not with 500.
    /// </summary>
    private static (long Digits, int Power) FirstDigits(double value)
    {
        // Written out this far, a number just below the half cannot pass for the half.
        Span<char> text = stackalloc char[48];
        Math.Abs(value).TryFormat(text, out int length, "E40", CultureInfo.InvariantCulture);
        ReadOnlySpan<char> written = text[..length];
        long digits = ((written[0] - '0') * 100_000_000_000_000L) +
            long.Parse(written[2..16], NumberStyles.None, CultureInfo.InvariantCulture);
        int power = int.Parse(written[43..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        if (written[16] >= '5')
            digits++;
        return digits < 1_000_000_000_000_000 ? (digits, power) : (digits / 10, power + 1);
    }

    /// <summary>Whether the value counts as text for comparison purposes.</summary>
    private static int TypeRank(in CellValue value, in CellValue other) => value.Kind switch
    {
        CellValueKind.Text => 1,
        CellValueKind.Boolean => 2,
        CellValueKind.Blank => other.Kind switch
        {
            CellValueKind.Text => 1,
            CellValueKind.Boolean => 2,
            _ => 0,
        },
        _ => 0,
    };

    private static double ToNumberOrZero(in CellValue value, ExcelDateSystem dateSystem)
    {
        CellValue number = ToNumber(value, dateSystem);
        return number.IsNumber ? number.GetNumber() : 0;
    }

    private static string TextOrEmpty(in CellValue value) => value.IsText ? value.GetText() : "";

    private static bool BooleanOrFalse(in CellValue value) => value.IsBoolean && value.GetBoolean();

    /// <summary>
    /// Parses text the way arithmetic does, see <see cref="NumberText"/>. Text that stands for no
    /// number is a <c>#VALUE!</c>, empty text included; only an empty cell is a zero.
    /// </summary>
    public static CellValue ParseNumber(string text, ExcelDateSystem dateSystem) =>
        NumberText.TryRead(text, dateSystem, out double number)
            ? CellValue.Number(Precision.Settle(number))
            : CellValue.Error(ExcelError.Value);

    // Blanks around it make it a text like any other.
    private static CellValue ParseBoolean(string text) => text switch
    {
        var s when s.Equals("TRUE", StringComparison.OrdinalIgnoreCase) => CellValue.Boolean(true),
        var s when s.Equals("FALSE", StringComparison.OrdinalIgnoreCase) => CellValue.Boolean(false),
        _ => CellValue.Error(ExcelError.Value),
    };

    /// <summary>
    /// Renders a number the way Excel's General format does for concatenation: up to fifteen
    /// significant digits, no trailing zeros, scientific notation only at the extremes.
    /// </summary>
    /// <param name="value">The number.</param>
    /// <param name="room">How many characters it may have without the sign before it gets an exponent.</param>
    public static string FormatNumber(double value, int room = TextRoom)
    {
        if (value == 0 || Precision.IsLost(value))
            return "0";

        double magnitude = Math.Abs(value);
        string digits = value.ToString("G15", CultureInfo.InvariantCulture);
        // G15 switches to exponents much earlier, even for 0.00001.
        if (magnitude is >= 1e-19 and < 1e21 && digits.Contains('E'))
        {
            string expanded = value.ToString("0.###################", CultureInfo.InvariantCulture);
            if (expanded.Length - (value < 0 ? 1 : 0) <= room &&
                double.Parse(expanded, CultureInfo.InvariantCulture) == double.Parse(digits, CultureInfo.InvariantCulture))
                return expanded;
        }
        return room == TextRoom ? WithoutLastDigit(digits) : digits;
    }

    // An exponent of three digits takes the place of the fifteenth of the number. From 99 on, for
    // rounding may carry into the exponent.
    private static string WithoutLastDigit(string digits)
    {
        int marker = digits.IndexOf('E', StringComparison.Ordinal);
        if (marker < 0)
            return digits;

        int exponent = int.Parse(digits.AsSpan(marker + 1), CultureInfo.InvariantCulture);
        if (Math.Abs(exponent) < 99)
            return digits;

        decimal mantissa = Math.Round(
            decimal.Parse(digits.AsSpan(0, marker), CultureInfo.InvariantCulture), 13, MidpointRounding.AwayFromZero);
        if (Math.Abs(mantissa) == 10)
        {
            mantissa /= 10;
            exponent++;
        }

        return string.Create(CultureInfo.InvariantCulture, $"{mantissa:0.#############}E{exponent:+00;-00}");
    }
}
