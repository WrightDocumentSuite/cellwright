using System.Globalization;
using Cellwright.Styles;
using Xunit;

namespace Cellwright.Tests.Styles;

/// <summary>
/// A number without a format in columns of every width. The texts were read off Excel, in columns as
/// wide as so many digits of the font.
/// </summary>
public class GeneralNumberTests
{
    [Theory]
    [InlineData(0, "1:0")]
    [InlineData(12345.678, "1:# 5:12346 7:12345.7 8:12345.68 9:12345.678")]
    [InlineData(0.0000105, "1:0 5:1E-05 7:1.1E-05 8:1.05E-05 9:0.0000105")]
    [InlineData(0.00099999, "1:0 5:1E-03 6:0.001 10:0.00099999")]
    [InlineData(1234567890123, "1:# 5:1E+12 7:1.2E+12 8:1.23E+12 9:1.235E+12 10:1.2346E+12 11:1.23457E+12")]
    [InlineData(123456789012, "1:# 5:1E+11 7:1.2E+11 8:1.23E+11 9:1.235E+11 10:1.2346E+11 11:1.23457E+11")]
    [InlineData(12345678901, "1:# 5:1E+10 7:1.2E+10 8:1.23E+10 9:1.235E+10 10:1.2346E+10 11:12345678901")]
    [InlineData(1234567890, "1:# 5:1E+09 7:1.2E+09 8:1.23E+09 9:1.235E+09 10:1234567890")]
    [InlineData(123456789, "1:# 5:1E+08 7:1.2E+08 8:1.23E+08 9:123456789")]
    [InlineData(1234567, "1:# 5:1E+06 7:1234567")]
    [InlineData(12345, "1:# 5:12345")]
    [InlineData(3.14159265358979, "1:3 3:3.1 4:3.14 5:3.142 6:3.1416 7:3.14159 8:3.141593 9:3.1415927 10:3.14159265 11:3.141592654")]
    [InlineData(0.000123456789, "1:0 5:1E-04 6:0.0001 7:0.00012 8:0.000123 9:0.0001235 10:0.00012346 11:0.000123457")]
    [InlineData(0.0000123456789, "1:0 5:1E-05 7:1.2E-05 8:1.23E-05 9:1.235E-05 10:1.2346E-05 11:1.23457E-05")]
    [InlineData(0.00001, "1:0 5:1E-05 7:0.00001")]
    [InlineData(123.456789, "1:# 3:123 5:123.5 6:123.46 7:123.457 8:123.4568 9:123.45679 10:123.456789")]
    [InlineData(99999.5, "1:# 5:1E+05 6:100000 7:99999.5")]
    [InlineData(9999999.9, "1:# 5:1E+07 8:10000000 9:9999999.9")]
    [InlineData(999999999999, "1:# 5:1E+12")]
    [InlineData(0.1, "1:0 3:0.1")]
    [InlineData(0.999999, "1:1 8:0.999999")]
    [InlineData(1E+20, "1:# 5:1E+20")]
    [InlineData(1.5E+100, "1:# 6:2E+100 8:1.5E+100")]
    [InlineData(1E-20, "1:0 5:1E-20")]
    [InlineData(123456789.123, "1:# 5:1E+08 7:1.2E+08 8:1.23E+08 9:123456789 11:123456789.1")]
    [InlineData(1000000, "1:# 5:1E+06 7:1000000")]
    [InlineData(12345678.9, "1:# 5:1E+07 7:1.2E+07 8:12345679 10:12345678.9")]
    [InlineData(0.5, "1:1 3:0.5")]
    [InlineData(1.0000001, "1:1 9:1.0000001")]
    [InlineData(9.99999999, "1:# 2:10 10:9.99999999")]
    [InlineData(100000000000, "1:# 5:1E+11")]
    [InlineData(99999999999, "1:# 5:1E+11 11:99999999999")]
    [InlineData(0.0001, "1:0 5:1E-04 6:0.0001")]
    [InlineData(0.00012345678901, "1:0 5:1E-04 6:0.0001 7:0.00012 8:0.000123 9:0.0001235 10:0.00012346 11:0.000123457")]
    public void ShowsWhatExcelShowsInThatManyPlaces(double number, string expected)
    {
        string? shown = null;
        var steps = expected.Split(' ').Select(step => step.Split(':')).ToDictionary(step => int.Parse(step[0], CultureInfo.InvariantCulture), step => step[1]);

        for (int places = 1; places <= 20; places++)
        {
            shown = steps.GetValueOrDefault(places, shown!);
            Assert.Equal($"{places}:{shown}", $"{places}:{GeneralNumber.Fit(number, places, CultureInfo.InvariantCulture) ?? "#"}");
        }
    }

    [Theory]
    [InlineData(-3.14159265358979, "", 5, "-3.142")]
    [InlineData(-0.05, "", 2, "-0")]
    [InlineData(3.14159265358979, "General\" kg\"", 4, "3.14 kg")]
    [InlineData(-3.14159265358979, "0;-General", 3, "-3.1")]
    [InlineData(1234567, "@", 5, "1E+06")]
    [InlineData(1234567, "@", 4, null)]
    [InlineData(1234567, "0", 1, "1234567")]
    [InlineData(-5, "yyyy", 11, null)]
    public void OnlyGeneralLooksAtTheRoom(double number, string code, int places, string? expected) =>
        Assert.Equal(expected, NumberFormatRenderer.FormatToFit(
            CellValue.Number(number), code, CultureInfo.InvariantCulture, ExcelDateSystem.Date1900, _ => places));

    [Fact]
    public void AsksForTheRoomBesideWhatStandsRoundTheNumber()
    {
        var asked = new List<string>();
        NumberFormatRenderer.FormatToFit(
            CellValue.Number(-2), "\"about \"General\" kg\"", CultureInfo.InvariantCulture, ExcelDateSystem.Date1900,
            text => { asked.Add(text); return 11; });
        Assert.Equal(["-about  kg"], asked);
    }

    [Fact]
    public void WritesTheSeparatorOfTheCulture() =>
        Assert.Equal("1,235E+12", GeneralNumber.Fit(1234567890123, 9, CultureInfo.GetCultureInfo("de-DE")));
}
