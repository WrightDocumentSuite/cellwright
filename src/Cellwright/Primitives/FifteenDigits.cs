using System.Globalization;
using System.Numerics;

namespace Cellwright;

/// <summary>
/// The fifteen digits Excel sees of a number. Where the rest is exactly half of the fifteenth digit
/// .NET rounds to an even one, and Excel never does: it drops the half when it writes a number and
/// in <c>ROUND</c>, and counts it as a whole digit in <c>ROUNDUP</c>, <c>ROUNDDOWN</c>, <c>INT</c>
/// and comparisons. 2^53 − 17 ends with 975, and with 970 in a cell.
/// </summary>
internal static class FifteenDigits
{
    /// <summary>How many digits there are.</summary>
    public const int Count = 15;

    private const int MantissaWidth = 52;

    /// <summary>The powers of ten a double holds exactly.</summary>
    private static readonly double[] Tens =
    [
        1, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19,
        1e20, 1e21, 1e22,
    ];

    /// <summary>The numbers of sixteen digits lie from the one to the other.</summary>
    private const long First = 1_000_000_000_000_000;
    private const long Last = 9_999_999_999_999_999;

    /// <summary>The powers of five below <see cref="Last"/>.</summary>
    private static readonly long[] FivesTo = CreateFives();

    /// <summary>
    /// The number to give to .NET for the digits Excel writes: the next one towards zero where
    /// there is a half to drop, and otherwise the number itself.
    /// </summary>
    public static double Of(double value) =>
        !IsHalf(value) ? value : value > 0 ? Math.BitDecrement(value) : Math.BitIncrement(value);

    /// <summary>Takes a number that is not below zero apart into its digits and the power of ten of the last one.</summary>
    /// <param name="magnitude">The number.</param>
    /// <param name="countsHalf">Whether half of the last digit counts as a whole one.</param>
    public static (long Digits, int Power) Split(double magnitude, bool countsHalf)
    {
        if (magnitude == 0)
            return (0, 0);
        if (IsHalf(magnitude))
            magnitude = countsHalf ? Math.BitIncrement(magnitude) : Math.BitDecrement(magnitude);

        Span<char> text = stackalloc char[32];
        magnitude.TryFormat(text, out int length, "E14", CultureInfo.InvariantCulture);
        long digits = text[0] - '0';
        foreach (char digit in text[2..(Count + 1)])
            digits = (digits * 10) + (digit - '0');
        return (digits, int.Parse(text[(Count + 2)..length], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) - Count + 1);
    }

    /// <summary>The number closest to a whole number of up to fifteen digits times a power of ten.</summary>
    public static double Join(long digits, int power) => power switch
    {
        >= 0 when power < Tens.Length => digits * Tens[power],
        < 0 when -power < Tens.Length => digits / Tens[-power],
        _ => double.Parse(string.Create(CultureInfo.InvariantCulture, $"{digits}E{power}"), CultureInfo.InvariantCulture),
    };

    /// <summary>
    /// Whether a number has exactly sixteen digits and a five at the end. It is then an odd number
    /// times the same power of two as its last digit is of ten, which few numbers are.
    /// </summary>
    private static bool IsHalf(double value)
    {
        long bits = BitConverter.DoubleToInt64Bits(value);
        int exponent = (int)(bits >> MantissaWidth) & 0x7FF;
        long mantissa = (bits & ((1L << MantissaWidth) - 1)) | (1L << MantissaWidth);
        int zeros = BitOperations.TrailingZeroCount(mantissa);
        mantissa >>= zeros;

        int place = exponent - 1023 - MantissaWidth + zeros;
        if (Math.Abs(place) >= FivesTo.Length)
            return false;

        if (place < 0)
            return mantissa <= Last / FivesTo[-place] && mantissa * FivesTo[-place] >= First;

        (long digits, long rest) = Math.DivRem(mantissa, FivesTo[place]);
        return rest == 0 && digits is >= First and <= Last && digits % 5 == 0;
    }

    private static long[] CreateFives()
    {
        var powers = new List<long>();
        for (long power = 1; power <= Last; power *= 5)
            powers.Add(power);
        return [.. powers];
    }
}
