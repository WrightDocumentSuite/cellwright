using Xunit;

namespace Cellwright.Formulas.Tests;

public sealed class TextFormatParityTests
{
    private static CellValue Text(double value, string mask)
    {
        var book = Workbook.Create();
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
    public void Text_RendersExcelMask(double value, string mask, string expected) =>
        Assert.Equal(expected, Text(value, mask).GetText());

    [Fact]
    public void TwoUnmatchedConditionsWithoutFallback_ReturnValueError() =>
        Assert.Equal(ExcelError.Value, Text(2, "[>10]0;[<0]0.00").GetError());
}
