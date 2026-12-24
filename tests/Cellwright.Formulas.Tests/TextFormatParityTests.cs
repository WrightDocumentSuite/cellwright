using Xunit;

namespace Cellwright.Formulas.Tests;

public sealed class TextFormatParityTests
{
    private static CellValue Text(double value, string mask, ExcelDateSystem dateSystem = ExcelDateSystem.Date1900)
    {
        var book = Workbook.Create();
        book.DateSystem = dateSystem;
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = value;
        sheet["B1"] = mask;
        return sheet.Evaluate("TEXT(A1,B1)", "C1");
    }

    [Theory]
    [InlineData(1.2345678919, "General", "1.234567892")]
    [InlineData(123456789.123, "General", "123456789.1")]
    [InlineData(1e-9, "General", "0.000000001")]
    [InlineData(1.23456789e-9, "General", "1.23457E-09")]
    [InlineData(1.123459e11, "General", "1.12346E+11")]
    [InlineData(-1e10, "General", "-10000000000")]
    [InlineData(10, "[<10]#\" Wow\"", "10")]
    [InlineData(11, "[<= 10]#\" Wow\"", "11")]
    [InlineData(10, "[<>10]#\" Wow\"", "10")]
    [InlineData(10, "[Red][=10]#\" Wow\"", "10 Wow")]
    [InlineData(-3, "[>10]0;[<0](0);0", "(3)")]
    [InlineData(4, "[>10]0;[<0](0);0\" other\"", "4 other")]
    [InlineData(-1234.5, "0.00;@", "-1234.50")]
    [InlineData(-2, "[<0]0.0;@", "-2.0")]
    [InlineData(-2, "[<0]0.0", "2.0")]
    [InlineData(-2, "0.0;[<-5]0.00;\"z\"", "-z")]
    [InlineData(-1234.5, "[$€-407]0.00", "-€1234.50")]
    [InlineData(43863.520844907407, "h_xmm", "12 30")]
    [InlineData(43863.520844907407, "h mm d mm", "12 30 2 02")]
    [InlineData(1234567, ",#", ",1234567")]
    [InlineData(1234567, "#,##.#", "1,234,567.")]
    [InlineData(1234567, "#,.#,", "1.2")]
    [InlineData(1234567, "?,?????????", "    1,234,567")]
    [InlineData(314159, "$000,000,000", "$000,314,159")]
    [InlineData(1.25, "0.0", "1.3")]
    [InlineData(1.005, "0.00", "1.01")]
    [InlineData(3.14159, "[h]:m:s.000", "75:23:53.376")]
    [InlineData(-3.14159, "[mm]:ss.0", "-4523:53.4")]
    [InlineData(-3.14159, "[s].000", "-271433.376")]
    [InlineData(-3.14159, "[s]\" / \"ss", "-271433 / 271433")]
    [InlineData(3.14159, "s:m\" @ hour \"[hh]", "53:23 @ hour 75")]
    [InlineData(36191.170208437499, "h:m:s.00 A/P", "4:5:6.01 A")]
    [InlineData(36191.170208437499, "hh:mm:ss.000 am/pm", "04:05:06.009 AM")]
    [InlineData(17816.607951388887, "hh:mm:ss a/p", "02:35:27 p")]
    [InlineData(59.9998 / 86400, "mm:ss.00", "01:00.00")]
    [InlineData(0, "yyyy-mm-dd", "1900-01-00")]
    [InlineData(60.5, "dd.mm.yyyy hh:mm", "29.02.1900 12:00")]
    [InlineData(59.999999, "yyyy-mm-dd hh:mm:ss", "1900-02-29 00:00:00")]
    [InlineData(123456.789, "|####.####|e+|#|", "|12.3457|e|+4|")]
    [InlineData(0.0000123456789, "|####.####|e-|#|", "|1234.5679|e|-8|")]
    [InlineData(123456.789, "|?,??????.????|e+|?|", "|  123,456.789 |e|+0|")]
    [InlineData(0, "|????.????|e-|?|", "|0000.    |e|0|")]
    [InlineData(1.234e142, "|#.#|e+|?????|", "|1.2|e|+  142|")]
    [InlineData(1.234e-142, "|#.#|e+|000,00|", "|1.2|e|-00142|")]
    [InlineData(-123456.789, "|#%e+#|", "-|1%e+5|")]
    [InlineData(0.5, "##0.0E+00", "500.0E-03")]
    [InlineData(9.9999, "0.00E+00", "1.00E+01")]
    [InlineData(0, "0.00E-00", "0.00E00")]
    [InlineData(23.75, @"|#\:#=/=#|", "|23:3=/=4|")]
    [InlineData(0.75, @"|#\:#=/=#|", "|3=/=4|")]
    [InlineData(1, @"|#\:#=/=#|", "|1|")]
    [InlineData(0, @"|#\:#=/=?|", "|0      |")]
    [InlineData(0.75, @"|#\:#=/=?|", "|3=/=4|")]
    [InlineData(0, @"|#\:0=/=?|", "|0=/=1|")]
    [InlineData(-3.75, "|#_#=/=#|", "-|15 =/=4|")]
    [InlineData(1, "|#_#/#|", "|1 /1|")]
    [InlineData(0, @"|#\:? ?0#/000", "|:0  00/001")]
    [InlineData(0.75, @"|?\:?0=/=#|", "|   3=/=4|")]
    [InlineData(0.75, "# ?/??", " 3/4 ")]
    [InlineData(2.5, "# ??/16", "2  8/16")]
    [InlineData(5, "# #/#", "5")]
    // General is a part of a format like any other, and the minus comes before all of them.
    [InlineData(5, "General\" kg\"", "5 kg")]
    [InlineData(-5, "General\" kg\"", "-5 kg")]
    [InlineData(-5, "\"x \"General", "-x 5")]
    [InlineData(-5, "General;[Red]-General", "-5")]
    [InlineData(-5, "General_);(General)", "(5)")]
    [InlineData(5, "General_)", "5 ")]
    [InlineData(5, "[Blue]GENERAL", "5")]
    [InlineData(5, "$General", "$5")]
    [InlineData(5, "General%", "5%")]
    [InlineData(0, "General;-General;\"zero\"", "zero")]
    [InlineData(12, "[>10]General\" many\";General\" few\"", "12 many")]
    [InlineData(-12, "[>10]General\" many\";General\" few\"", "-12 few")]
    [InlineData(1234567890123, "General\" kg\"", "1.23457E+12 kg")]
    // A colour that begins like the minutes is a colour.
    [InlineData(5, "[Magenta]0.00", "5.00")]
    [InlineData(-5, "0.00;[Magenta]-0.00", "-5.00")]
    [InlineData(45000, "[magenta]yyyy-mm-dd", "2023-03-15")]
    // An elapsed unit counts on without a calendar, and behind a date it is the time of day.
    [InlineData(1e15, "[h]", "24000000000000000")]
    [InlineData(2958466, "[h]", "71003184")]
    [InlineData(0.99999, "[h]", "23")]
    [InlineData(0.999999, "[h]", "24")]
    [InlineData(-0.5, "[hhhh]", "-0012")]
    [InlineData(45000.5, "yyyy-mm-dd [h]:mm", "2023-03-15 12:00")]
    [InlineData(3.5, "[h] dddd", "84 Tuesday")]
    [InlineData(2958465.99999, "yyyy-mm-dd hh:mm", "9999-12-31 23:59")]
    [InlineData(-1, "yyyy;\"before\"", "before")]
    public void Text_RendersExcelMask(double value, string mask, string expected) =>
        Assert.Equal(expected, Text(value, mask).GetText());

    /// <summary>
    /// The calendar that starts in 1900 has nothing before its first day, and none goes past the
    /// year 9999. General may not show a number next to digits that show it as well.
    /// </summary>
    [Theory]
    [InlineData(-1, "yyyy-mm-dd")]
    [InlineData(-0.5, "h:mm")]
    [InlineData(-1, "yyyy;(yyyy)")]
    [InlineData(-3.5, "dd [h]:mm")]
    [InlineData(2958465.999999, "yyyy-mm-dd hh:mm")]
    [InlineData(2958466, "yyyy-mm-dd")]
    [InlineData(2958466, "h:mm")]
    [InlineData(1e15, "h:mm")]
    [InlineData(1e300, "yyyy")]
    [InlineData(2957004, "yyyy-mm-dd", ExcelDateSystem.Date1904)]
    [InlineData(-3e6, "yyyy-mm-dd", ExcelDateSystem.Date1904)]
    [InlineData(5, "General 0")]
    [InlineData(5, "General General")]
    public void WhatNoFormatShows_IsAValueError(
        double value, string mask, ExcelDateSystem dateSystem = ExcelDateSystem.Date1900) =>
        Assert.Equal(ExcelError.Value, Text(value, mask, dateSystem).GetError());

    /// <summary>The calendar that starts in 1904 shows as many days before its first one as after it.</summary>
    [Theory]
    [InlineData(-1, "yyyy-mm-dd", "-1904-01-02")]
    [InlineData(-1.25, "yyyy-mm-dd hh:mm", "-1904-01-02 06:00")]
    [InlineData(-0.5, "h:mm", "-12:00")]
    [InlineData(-1, "yyyy;(yyyy)", "(1904)")]
    [InlineData(0, "yyyy-mm-dd", "1904-01-01")]
    [InlineData(2957003, "yyyy-mm-dd", "9999-12-31")]
    public void Text_BeforeTheFirstDayOf1904(double value, string mask, string expected) =>
        Assert.Equal(expected, Text(value, mask, ExcelDateSystem.Date1904).GetText());

    /// <summary>The same under a Russian regional format, where Excel wants its own letters and names.</summary>
    [Theory]
    [InlineData("TEXT(-5,\"Основной\"\" кг\"\"\")", "-5 кг")]
    [InlineData("TEXT(-5,\"Основной;[Красный]-Основной\")", "-5")]
    [InlineData("TEXT(5,\"ОСНОВНОЙ\"\" кг\"\"\")", "5 кг")]
    [InlineData("TEXT(3.5,\"[ч]:мм:сс\")", "84:00:00")]
    [InlineData("TEXT(3.5,\"ДД [ч]:мм\")", "03 12:00")]
    [InlineData("TEXT(-0.5,\"[чччч]\")", "-0012")]
    [InlineData("TEXT(2958466,\"ч:мм\")", "#VALUE!")]
    [InlineData("TEXT(5,\"Основной 0\")", "#VALUE!")]
    public void Text_UnderARussianFormat(string formula, string expected)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.Cell("A1").SetFormula(formula);
        var russian = new CalculateOptions { FormatCulture = System.Globalization.CultureInfo.GetCultureInfo("ru-RU") };
        sheet.Workbook.Calculate(russian);
        Assert.Equal(expected, sheet["A1"].ToString());
    }

    [Theory]
    [InlineData(2, "[>10]0;[<0]0.00")]
    [InlineData(2, "[>10]0;@")]
    [InlineData(0, "0.0;[<-5]0.00")]
    [InlineData(-1, "yyyy;@")]
    public void ANumberNoSectionClaims_ReturnsValueError(double value, string code) =>
        Assert.Equal(ExcelError.Value, Text(value, code).GetError());
}
