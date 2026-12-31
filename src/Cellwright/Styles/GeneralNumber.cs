using System.Globalization;

namespace Cellwright.Styles;

/// <summary>
/// A number without a format of its own, in as many characters as there is room for. Excel rounds it
/// or turns to powers of ten rather than show it in part.
/// </summary>
internal static class GeneralNumber
{
    /// <summary>The most characters Excel gives such a number in the widest column. The minus is not one of them.</summary>
    public const int MostPlaces = 11;

    /// <summary>How long <c>E+00</c> is, which stands behind the digits of a power of ten.</summary>
    private const int ExponentLength = 4;

    /// <summary>
    /// The number in at most so many characters, or <see langword="null"/> when they are too few to
    /// say how large it is.
    /// </summary>
    /// <param name="magnitude">The number without its sign.</param>
    /// <param name="places">How many characters there is room for; the decimal point is one.</param>
    /// <param name="culture">Culture for the decimal separator.</param>
    public static string? Fit(double magnitude, int places, CultureInfo culture)
    {
        if (places < 1)
            return null;
        if (magnitude == 0)
            return "0";

        places = Math.Min(places, MostPlaces);
        (long value, int power) = FifteenDigits.Split(magnitude, countsHalf: false);
        string digits = value.ToString(CultureInfo.InvariantCulture);

        // The power of ten of the first digit.
        int first = power + digits.Length - 1;
        digits = digits.TrimEnd('0');

        // A number below one keeps a place for the zero and the point: 0.0001 has one digit to show in six.
        int whole = Math.Max(first + 1, 1);
        int decimals = Math.Max(0, places - whole - 1);
        string? plain = whole > places ? null : Plain(digits, first, decimals, culture);
        if (plain?.Length > places)
            plain = null;

        // The powers of ten are the better way to write a small number once they show more of its digits.
        if (plain is not null && (first >= 0 || Shown(first + 1 + decimals) >= Shown(InPowers(places, first))))
            return plain;

        return Powers(digits, first, places, culture) ?? plain;

        int Shown(int places) => Math.Min(places, digits.Length);
    }

    /// <summary>How many digits there is room for beside the power of ten.</summary>
    private static int InPowers(int places, int first)
    {
        int exponent = Math.Abs(first) >= 100 ? ExponentLength + 1 : ExponentLength;
        return places - exponent < 1 ? 0 : Math.Max(1, places - exponent - 1);
    }

    private static string? Powers(string digits, int first, int places, CultureInfo culture)
    {
        int count = InPowers(places, first);
        if (count == 0)
            return null;

        (digits, first) = Round(digits, first, count);
        string point = digits.Length > 1 ? culture.NumberFormat.NumberDecimalSeparator : "";
        string text = string.Create(
            CultureInfo.InvariantCulture, $"{digits[..1]}{point}{digits[1..]}E{(first < 0 ? '-' : '+')}{Math.Abs(first):00}");

        // Rounding can add a digit to the exponent: 9.99E+99.
        return text.Length > places ? null : text;
    }

    private static string Plain(string digits, int first, int decimals, CultureInfo culture)
    {
        (digits, first) = Round(digits, first, first + 1 + decimals);
        if (digits.Length == 0)
            return "0";
        if (first < 0)
            return "0" + culture.NumberFormat.NumberDecimalSeparator + new string('0', -first - 1) + digits;
        return digits.Length <= first + 1
            ? digits.PadRight(first + 1, '0')
            : digits[..(first + 1)] + culture.NumberFormat.NumberDecimalSeparator + digits[(first + 1)..];
    }

    /// <summary>Keeps so many digits, rounding half away from zero, and says where the first one now stands.</summary>
    private static (string Digits, int First) Round(string digits, int first, int count)
    {
        if (count >= digits.Length)
            return (digits, first);
        if (count < 0 || digits[count] < '5')
            return (count <= 0 ? "" : digits[..count].TrimEnd('0'), first);

        // The digits before the one that goes up are nines, or there are none.
        string kept = digits[..count].TrimEnd('9');
        return kept.Length == 0 ? ("1", first + 1) : (kept[..^1] + (char)(kept[^1] + 1), first);
    }
}
