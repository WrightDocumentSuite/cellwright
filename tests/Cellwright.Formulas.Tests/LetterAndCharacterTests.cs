using System.Globalization;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Text functions where Excel does not go by Unicode: the character set of the machine, the letters
/// it has capitals for, and characters that take two places. The answers are those of Excel 16.0.
/// </summary>
public sealed class LetterAndCharacterTests
{
    /// <summary><c>CHAR</c> and <c>CODE</c> go by the set of the culture, a Western one unless told otherwise.</summary>
    [Theory]
    [InlineData("", 128, "\u20AC")]
    [InlineData("", 233, "\u00E9")]
    [InlineData("en-US", 150, "\u2013")]
    [InlineData("ru-RU", 128, "\u0402")]
    [InlineData("ru-RU", 136, "\u20AC")]
    [InlineData("ru-RU", 255, "\u044F")]
    [InlineData("el-GR", 225, "\u03B1")]
    [InlineData("ja-JP", 177, "\uFF71")]
    public void CharactersHaveTheNumbersOfTheCodePage(string culture, int code, string character)
    {
        Assert.Equal(character, Eval($"CHAR({code})", culture).GetText());
        Assert.Equal(code, Eval($"CODE(\"{character}\")", culture).GetNumber());
    }

    /// <summary>What the set does not have is a question mark, and no letter that looks like it.</summary>
    [Theory]
    [InlineData("", "\u044F")]
    [InlineData("ru-RU", "\u00E9")]
    [InlineData("ru-RU", "\u00F1")]
    public void CharactersOutsideTheCodePageAreQuestionMarks(string culture, string character) =>
        Assert.Equal(63, Eval($"CODE(\"{character}\")", culture).GetNumber());

    /// <summary>A character of an East Asian set has two bytes, and they are one number.</summary>
    [Fact]
    public void TwoBytesAreOneCode() => Assert.Equal(0x82A0, Eval("CODE(\"\u3042\")", "ja-JP").GetNumber());

    [Theory]
    [InlineData("UPPER(\"\u03AC\u03AD\u03AE\u0390\")", "\u0391\u0395\u0397\u03AA")]           // Greek capitals carry no accent
    [InlineData("PROPER(\"\u03AC\u03AD\u03AE\")", "\u0386\u03AD\u03AE")]                        // unless one begins the word
    [InlineData("UPPER(\"\u00B5\u017F\u10D0\")", "\u00B5\u017F\u10D0")]
    [InlineData("UPPER(\"i\u0131\")", "II")]
    [InlineData("LOWER(\"I\u0130\")", "ii")]
    [InlineData("LOWER(\"\u039F\u03A3\")", "\u03BF\u03C2")]                                       // the sigma that ends a word
    [InlineData("LOWER(\"\u039F\u03A3, \u03A3\u039F\")", "\u03BF\u03C2, \u03C3\u03BF")]
    [InlineData("LOWER(\"\u039F\u03A3)\")", "\u03BF\u03C3)")]                                     // a bracket is no end to Excel
    [InlineData("LOWER(\"\u039F\u03A31\")", "\u03BF\u03C31")]
    [InlineData("UPPER(\"stra\u00DFe\")", "STRA\u00DFE")]
    public void LettersChangeCaseAsInExcel(string formula, string expected) =>
        Assert.Equal(expected, Eval(formula).GetText());

    /// <summary>From either end an emoji is one character. Counted from a position it is two.</summary>
    [Theory]
    [InlineData("LEFT(\"\U0001F600ab\",1)", "\U0001F600")]
    [InlineData("LEFT(\"\U0001F600ab\",2)", "\U0001F600a")]
    [InlineData("RIGHT(\"ab\U0001F600\",1)", "\U0001F600")]
    [InlineData("RIGHT(\"ab\U0001F600\",2)", "b\U0001F600")]
    [InlineData("LEN(\"\U0001F600ab\")", "4")]
    [InlineData("MID(\"\U0001F600ab\",3,1)", "a")]
    [InlineData("FIND(\"a\",\"\U0001F600ab\")", "3")]
    [InlineData("REPLACE(\"\U0001F600ab\",1,2,\"x\")", "xab")]
    public void PairsCountOnceFromTheEnds(string formula, string expected) =>
        Assert.Equal(expected, Eval(formula).ToString());

    /// <summary>A cell holds 32,767 characters. The operator cuts what is more, the functions refuse.</summary>
    [Theory]
    [InlineData("LEN(REPT(\"a\",32767)&\"xyz\")", "32767")]
    [InlineData("RIGHT(REPT(\"a\",32766)&\"xyz\",2)", "ax")]
    [InlineData("LEN(CONCATENATE(REPT(\"a\",32767),\"xyz\"))", "32767")]
    [InlineData("CONCAT(REPT(\"a\",32767),\"x\")", "#CALC!")]
    [InlineData("TEXTJOIN(\",\",TRUE,REPT(\"a\",32767),\"x\")", "#CALC!")]
    [InlineData("REPT(\"a\",32768)", "#VALUE!")]
    [InlineData("SUBSTITUTE(REPT(\"a\",32767),\"a\",\"bb\",1)", "#VALUE!")]
    public void TextIsNoLongerThanACellHolds(string formula, string expected) =>
        Assert.Equal(expected, Eval(formula).ToString());

    private static CellValue Eval(string formula, string culture = "")
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("B2").SetFormula(formula);
        book.Calculate(new CalculateOptions { FormatCulture = CultureInfo.GetCultureInfo(culture) });
        return sheet["B2"];
    }
}
