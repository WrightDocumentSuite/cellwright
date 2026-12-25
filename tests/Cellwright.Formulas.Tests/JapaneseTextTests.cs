using System.Globalization;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Numbers and days in the characters of Japanese, and characters of either width. An Excel for
/// Russia answers <c>#N/A</c> to the first two and leaves the widths alone, so the answers here are
/// not from the surveys: the numerals and the eras follow workbooks saved by an Excel that has them,
/// the widths the tables of Windows.
/// </summary>
public sealed class JapaneseTextTests
{
    [Theory]
    [InlineData("NUMBERSTRING(123456,1)", "十二万三千四百五十六")]
    [InlineData("NUMBERSTRING(123456,2)", "壱拾弐萬参阡四百伍拾六")]
    [InlineData("NUMBERSTRING(123456,3)", "一二三四五六")]
    [InlineData("NUMBERSTRING(0,1)", "〇")]
    [InlineData("NUMBERSTRING(1111,1)", "千百十一")]
    [InlineData("NUMBERSTRING(1111,2)", "壱阡壱百壱拾壱")]
    [InlineData("NUMBERSTRING(10000,1)", "一万")]
    [InlineData("NUMBERSTRING(100010001,1)", "一億一万一")]
    [InlineData("NUMBERSTRING(1E+16,1)", "一〇〇〇〇兆")]
    [InlineData("NUMBERSTRING(1E+300,1)", "1E+300")]
    [InlineData("NUMBERSTRING(1E+300,3)", "#VALUE!")]
    [InlineData("NUMBERSTRING(2.5,3)", "三")]
    [InlineData("NUMBERSTRING(-1,1)", "#NUM!")]
    [InlineData("NUMBERSTRING(5,4)", "#NUM!")]
    [InlineData("NUMBERSTRING(\"x\",1)", "#VALUE!")]
    public void NumbersAreSpelledOut(string formula, string expected) => Assert.Equal(expected, Answer(formula));

    [Theory]
    [InlineData("DATESTRING(DATE(2019,4,30))", "平成31年04月30日")]
    [InlineData("DATESTRING(DATE(2019,5,1))", "令和01年05月01日")]
    [InlineData("DATESTRING(DATE(1989,1,7))", "昭和64年01月07日")]
    [InlineData("DATESTRING(DATE(1912,7,29))", "明治45年07月29日")]
    [InlineData("DATESTRING(60)", "明治33年02月29日")]
    [InlineData("DATESTRING(0)", "明治33年01月00日")]
    [InlineData("DATESTRING(-1)", "#VALUE!")]
    [InlineData("DATESTRING(2958466)", "#VALUE!")]
    public void DaysHaveTheYearOfTheirEra(string formula, string expected) => Assert.Equal(expected, Answer(formula));

    [Theory]
    [InlineData("DATESTRING(0)", "明治37年01月01日")]
    [InlineData("DATESTRING(-1)", "-明治37年01月02日")]
    [InlineData("DATESTRING(2957004)", "#VALUE!")]
    public void FromNineteenHundredAndFourDaysMayBeNegative(string formula, string expected) =>
        Assert.Equal(expected, Answer(formula, system: ExcelDateSystem.Date1904));

    [Theory]
    [InlineData("ASC(\"ＡＢＣ　１２３！\")", "ABC 123!")]
    [InlineData("ASC(\"ガパヴア漢字ひら\")", "ｶﾞﾊﾟｳﾞｱ漢字ひら")]
    [InlineData("ASC(\"「コーヒー」、￥１００。\")", "｢ｺｰﾋｰ｣､¥100｡")]
    [InlineData("DBCS(\"ABC 123!\")", "ＡＢＣ　１２３！")]
    [InlineData("DBCS(\"ｶﾞﾊﾟｳﾞｱ漢字\")", "ガパヴア漢字")]
    [InlineData("DBCS(\"ｱﾞﾟ\")", "ア゛゜")]
    [InlineData("LEN(ASC(REPT(\"ガ\",32767)))", "#VALUE!")]
    public void WhereThereAreTwoWidthsOneBecomesTheOther(string formula, string expected) =>
        Assert.Equal(expected, Answer(formula, "ja-JP"));

    [Theory]
    [InlineData("ASC(\"ＡＢＣ　ガ\")", "ＡＢＣ　ガ")]
    [InlineData("DBCS(\"ABC ｶﾞ\")", "ABC ｶﾞ")]
    public void ElsewhereTheWidthStays(string formula, string expected)
    {
        Assert.Equal(expected, Answer(formula));
        Assert.Equal(expected, Answer(formula, "ru-RU"));
    }

    [Fact]
    public void EveryWideCharacterComesBackFromItsNarrowForm()
    {
        const string Wide = "！～Ａｚ０９　。「」、・ヲァィゥェォャュョッーアンガザダバパヴヷヺ゛゜ㄱㅎㅏㅔㅕㅚㅛㅠㅡㅣㅤ￠￡￢￣￤￥￦";
        Assert.Equal(Wide, Answer($"DBCS(ASC(\"{Wide}\"))", "ko-KR"));
        Assert.DoesNotContain(Answer($"ASC(\"{Wide}\")", "ko-KR"), narrow => Wide.Contains(narrow, StringComparison.Ordinal));
    }

    private static string Answer(string formula, string? culture = null, ExcelDateSystem system = ExcelDateSystem.Date1900)
    {
        var book = Workbook.Create();
        book.DateSystem = system;
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("A1").SetFormula(formula);
        book.Calculate(culture is null
            ? new CalculateOptions()
            : new CalculateOptions { FormatCulture = CultureInfo.GetCultureInfo(culture) });
        return sheet["A1"].ToString();
    }
}
