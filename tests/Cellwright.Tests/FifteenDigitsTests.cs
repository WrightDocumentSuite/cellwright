using System.Globalization;
using Cellwright.Styles;
using Xunit;

namespace Cellwright.Tests;

/// <summary>Numbers whose sixteenth digit is a five with nothing behind it, as Excel 16.0 shows them.</summary>
public sealed class FifteenDigitsTests
{
    [Theory]
    [InlineData(100000000000001.5, "General", "100000000000001")]
    [InlineData(100000000000001.5, "0", "100000000000001")]
    [InlineData(-100000000000001.5, "0.0", "-100000000000001.0")]
    [InlineData(100000000000001.515625, "0", "100000000000002")]
    [InlineData(1000000000000015, "0", "1000000000000010")]
    [InlineData(1546651417059385E1, "0.00000000000000E+00", "1.54665141705938E+16")]
    [InlineData(7152557373046875E-22, "0.00000000000000E+00", "7.15255737304687E-07")]
    [InlineData(5.471710205078125, "General", "5.47171020507812")]
    [InlineData(0.5, "0", "1")]
    [InlineData(2.5, "0", "3")]
    public void ExactlyHalfOfTheLastDigitIsDropped(double number, string format, string expected) =>
        Assert.Equal(expected, NumberFormatRenderer.Format(CellValue.Number(number), format, CultureInfo.InvariantCulture, ExcelDateSystem.Date1900));

    /// <summary>
    /// The pattern that tells a half from the numbers next to it, against the digits written out in
    /// full: a number is one when sixteen digits, the last a five, are all it has.
    /// </summary>
    [Fact]
    public void AHalfIsToldFromItsNeighbours()
    {
        var random = new Random(15);
        int halves = 0;
        for (int i = 0; i < 200_000; i++)
        {
            int power = random.Next(-24, 8);
            double number = (random.NextInt64(1_000_000_000_000_000, 10_000_000_000_000_000) | 1) * Math.Pow(2, power) * (i % 3 == 0 ? 1 : 5);
            if (i % 2 == 0)
                number = Math.Round(number, Math.Clamp(-power, 0, 15));

            string digits = number.ToString("E40", CultureInfo.InvariantCulture);
            bool isHalf = digits[16] == '5' && digits.AsSpan(17, 25).TrimEnd('0').IsEmpty;
            halves += isHalf ? 1 : 0;
            Assert.Equal(isHalf ? Math.BitDecrement(number) : number, FifteenDigits.Of(number));
            Assert.Equal(-FifteenDigits.Of(number), FifteenDigits.Of(-number));
        }

        Assert.True(halves > 500, $"Only {halves} halves were met.");
    }

    [Theory]
    [InlineData(0, 0, 0)]
    [InlineData(1, 100000000000000, -14)]
    [InlineData(999999999999999.5, 100000000000000, 1)]
    [InlineData(5E-324, 494065645841247, -338)]
    [InlineData(double.MaxValue, 179769313486232, 294)]
    public void ANumberIsTakenApartAndPutTogether(double number, long digits, int power)
    {
        Assert.Equal((digits, power), FifteenDigits.Split(number, countsHalf: true));
        if (number < 1E300)
            Assert.Equal(double.Parse($"{digits}E{power}", CultureInfo.InvariantCulture), FifteenDigits.Join(digits, power));
    }
}
