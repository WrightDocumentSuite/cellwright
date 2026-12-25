using System.Globalization;
using Cellwright.Styles;
using Xunit;

namespace Cellwright.Tests.Styles;

/// <summary>
/// The number format renderer, checked against what Excel puts in the cell. Every case here was
/// read off a real sheet rather than derived from the format grammar.
/// </summary>
public sealed class NumberFormatRendererTests
{
    private static string Format(CellValue value, string code, ExcelDateSystem dateSystem = ExcelDateSystem.Date1900) =>
        NumberFormatRenderer.Format(value, code, CultureInfo.InvariantCulture, dateSystem);

    [Theory]
    [InlineData(1234.567, "0", "1235")]
    [InlineData(1234.567, "0.00", "1234.57")]
    [InlineData(1234.567, "#,##0.00", "1,234.57")]
    [InlineData(1234567.0, "#,##0", "1,234,567")]
    [InlineData(0.5, "0.00", "0.50")]
    [InlineData(0.5, ".00", ".50")]
    [InlineData(0.5, "#.##", ".5")]
    [InlineData(-1234.5, "#,##0.00", "-1,234.50")]
    [InlineData(0.0, "0.00", "0.00")]
    [InlineData(12.0, "0000", "0012")]
    [InlineData(0.256, "0%", "26%")]
    [InlineData(0.256, "0.0%", "25.6%")]
    [InlineData(1234567.0, "#,##0,", "1,235")]
    [InlineData(1234567.0, "0.0,,", "1.2")]
    public void Numbers(double value, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code));
    }

    [Theory]
    [InlineData(-1234.5, "#,##0.00;(#,##0.00)", "(1,234.50)")]
    [InlineData(1234.5, "#,##0.00;(#,##0.00)", "1,234.50")]
    [InlineData(0.0, "0.00;(0.00);\"zero\"", "zero")]
    [InlineData(-5.0, "0;[Red]-0", "-5")]
    public void SectionsPickThemselvesBySign(double value, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code));
    }

    [Theory]
    [InlineData(12345.0, "0.00E+00", "1.23E+04")]
    [InlineData(0.00012, "0.00E+00", "1.20E-04")]
    [InlineData(12345.0, "0.0E+0", "1.2E+4")]
    public void ScientificNotation(double value, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code));
    }

    /// <summary>
    /// Fractions. The room the format leaves the denominator is the whole instruction: one digit
    /// can only reach halves and quarters and thirds, three digits get close to anything.
    /// </summary>
    [Theory]
    [InlineData(2.5, "# ?/?", "2 1/2")]
    [InlineData(2.25, "# ?/?", "2 1/4")]
    [InlineData(0.75, "# ?/?", " 3/4")]
    [InlineData(-2.5, "# ?/?", "-2 1/2")]
    [InlineData(2.75, "# ??/16", "2 12/16")]
    [InlineData(0.3125, "# ??/16", "  5/16")]
    [InlineData(1.0 / 3.0, "?/?", "1/3")]
    [InlineData(2.0 / 3.0, "# ?/?", " 2/3")]
    [InlineData(3.14159265358979, "# ???/???", "3  16/113")]
    [InlineData(3.14159265358979, "?/???", "355/113")]
    public void Fractions(double value, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code));
    }

    /// <summary>
    /// A whole number has no ratio to show, and a rounding that fills the denominator carries
    /// into the whole part rather than printing a ratio of one.
    /// </summary>
    [Fact]
    public void AWholeNumberLeavesTheRatioBlank()
    {
        Assert.Equal("5    ", Format(CellValue.Number(5), "# ?/?"));
        Assert.Equal("5 ", Format(CellValue.Number(5), "# #/#"));

        // A single digit cannot get closer to 0.99 than one whole, so the whole part takes it.
        Assert.Equal("1    ", Format(CellValue.Number(0.99), "# ?/?"));

        // Nine tenths, on the other hand, is nearer eight ninths than it is to one.
        Assert.Equal(" 8/9", Format(CellValue.Number(0.9), "# ?/?"));
    }

    [Theory]
    [InlineData(1234.5, "$#,##0.00", "$1,234.50")]
    [InlineData(1234.5, "#,##0.00\" руб.\"", "1,234.50 руб.")]
    [InlineData(5.0, "0 \\k\\g", "5 kg")]
    [InlineData(5.0, "_-0_-", "5")]
    public void LiteralsAndPadding(double value, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code));
    }

    [Theory]
    [InlineData("2026-07-25", "yyyy-mm-dd", "2026-07-25")]
    [InlineData("2026-07-25", "d/m/yyyy", "25/7/2026")]
    [InlineData("2026-07-25", "dd-mmm-yy", "25-Jul-26")]
    [InlineData("2026-07-25", "mmmm yyyy", "July 2026")]
    [InlineData("2026-07-25", "mmmmm", "J")]
    [InlineData("2026-07-25", "dddd", "Saturday")]
    [InlineData("2026-07-25", "ddd", "Sat")]
    [InlineData("2026-07-25 14:05:09", "h:mm", "14:05")]
    [InlineData("2026-07-25 14:05:09", "hh:mm:ss", "14:05:09")]
    [InlineData("2026-07-25 14:05:09", "h:mm AM/PM", "2:05 PM")]
    [InlineData("2026-07-25 09:05:09", "h:mm AM/PM", "9:05 AM")]
    [InlineData("2026-07-25 09:05:09", "h:mm A/P", "9:05 A")]
    [InlineData("2026-07-25 14:05:09", "yyyy-mm-dd hh:mm", "2026-07-25 14:05")]
    [InlineData("2026-01-05", "m/d/yy", "1/5/26")]
    public void DatesAndTimes(string moment, string code, string expected)
    {
        var value = CellValue.DateTime(DateTime.Parse(moment, CultureInfo.InvariantCulture));

        Assert.Equal(expected, Format(value, code));
    }

    [Theory]
    [InlineData(1.5, "[h]:mm", "36:00")]
    [InlineData(1.5, "[m]", "2160")]
    [InlineData(0.5, "[h]:mm:ss", "12:00:00")]
    public void ElapsedTimesCountPastMidnight(double days, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(days), code));
    }

    /// <summary>
    /// Excel fills a cell with number signs where the calendar has no such date. Only the count of
    /// elapsed hours goes on, and here it does so beside minutes and below zero as well.
    /// </summary>
    [Theory]
    [InlineData(2958465, "yyyy-mm-dd", "9999-12-31")]
    [InlineData(2958466, "yyyy-mm-dd", "#####")]
    [InlineData(2958466, "h:mm", "#####")]
    [InlineData(1e15, "h:mm", "#####")]
    [InlineData(1e300, "yyyy-mm-dd hh:mm", "#####")]
    [InlineData(-1, "yyyy-mm-dd", "#####")]
    [InlineData(-0.5, "h:mm", "#####")]
    [InlineData(1e15, "[h]", "24000000000000000")]
    [InlineData(3000000, "[h]:mm", "72000000:00")]
    [InlineData(-0.5, "[h]:mm", "-12:00")]
    [InlineData(-1, "yyyy-mm-dd", "-1904-01-02", ExcelDateSystem.Date1904)]
    [InlineData(2957004, "yyyy-mm-dd", "#####", ExcelDateSystem.Date1904)]
    public void NumbersNoCalendarHas(
        double value, string code, string expected, ExcelDateSystem dateSystem = ExcelDateSystem.Date1900)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code, dateSystem));
    }

    /// <summary>
    /// A format without a digit before the point shows the whole part all the same. The answers are
    /// what Excel 16.0 displays in a cell.
    /// </summary>
    [Theory]
    [InlineData(4, ".00", "4.00")]
    [InlineData(1234.5, ".00", "1234.50")]
    [InlineData(-1234.5, ".00", "-1234.50")]
    [InlineData(0.5, ".00", ".50")]
    [InlineData(0, ".00", ".00")]
    [InlineData(4, ".##", "4.")]
    [InlineData(4, ".", "4.")]
    [InlineData(0.999, ".00", "1.00")]
    [InlineData(4, "$.00", "$4.00")]
    [InlineData(4, ".00%", "400.00%")]
    [InlineData(-4, ".00;(.00)", "(4.00)")]
    [InlineData(1234.5, "x.", "x1235.")]
    [InlineData(1234.5, ".00.00", "1234.50.00")]
    [InlineData(4, ".00E+00", ".40E+01")]
    [InlineData(1234.5, ".00E+00", ".12E+04")]
    [InlineData(0.5, ".00E+00", ".50E+00")]
    [InlineData(0.004, ".00E+00", ".40E-02")]
    [InlineData(0.999, ".00E+00", ".10E+01")]
    [InlineData(0, ".00E+00", ".00E+00")]
    [InlineData(-12, ".#E+0", "-.1E+2")]
    public void AFormatMayBeginWithThePoint(double value, string code, string expected) =>
        Assert.Equal(expected, Format(CellValue.Number(value), code));

    /// <summary>
    /// A minus goes with the last digit that is rounded away, but not where no digit is shown at
    /// all, nor where the section writes it.
    /// </summary>
    [Theory]
    [InlineData(-0.004, "0.00", "0.00")]
    [InlineData(-0.4, "0", "0")]
    [InlineData(-0.0004, "0.0%", "0.0%")]
    [InlineData(-0.004, "[$\u20AC-407]0.0", "\u20AC0.0")]
    [InlineData(-0.004, "0.00;-0.00", "-0.00")]
    [InlineData(-0.004, "0.00E+00", "-4.00E-03")]
    [InlineData(-0.004, "?/?", "0/1")]
    [InlineData(-0.004, "# ?/?", "-0    ")]
    [InlineData(-0.004, "\"x\"", "-x")]
    [InlineData(-4, "(\"x\")", "-(x)")]
    [InlineData(-4, "\"x\";\"z\"", "z")]
    [InlineData(-0.004, "[<5]\"x\";\"z\"", "-x")]
    public void TheMinusOfNothing(double value, string code, string expected) =>
        Assert.Equal(expected, Format(CellValue.Number(value), code));

    /// <summary>General shows the number as it is, with whatever stands around it.</summary>
    [Theory]
    [InlineData(1234.5, "General\" kg\"", "1234.5 kg")]
    [InlineData(-1234.5, "General\" kg\"", "-1234.5 kg")]
    [InlineData(-1234.5, "General;[Red]-General", "-1234.5")]
    [InlineData(-1234.5, "General_);[Red](General)", "(1234.5)")]
    [InlineData(1234.5, "[Blue]General", "1234.5")]
    [InlineData(5, "[Magenta]0.00", "5.00")]
    [InlineData(-5, "0.00;[Magenta]-0.00", "-5.00")]
    public void GeneralAndColoursInsideAFormat(double value, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code));
    }

    /// <summary>
    /// An m is minutes behind hours or seconds that no other m has used up, whatever stands in
    /// between, and right in front of seconds. The number is 12:30:01 on 2 February 2020.
    /// </summary>
    [Theory]
    [InlineData("h d mm", "12 2 30")]
    [InlineData("s yy mm", "1 20 30")]
    [InlineData("s mm", "1 30")]
    [InlineData("ssmm", "0130")]
    [InlineData("h mm mm", "12 30 02")]
    [InlineData("mm h mm", "02 12 30")]
    [InlineData("h mm d mm", "12 30 2 02")]
    [InlineData("m mm ss.00", "2 30 01.00")]
    [InlineData("mm d s", "02 2 1")]
    [InlineData("mm yy s", "02 20 1")]
    [InlineData("mm.00", "30.00")]
    [InlineData("h:mmm", "12:Feb")]
    [InlineData("mm AM/PM ss", "30 PM 01")]
    [InlineData("mm AM/PM h", "02 PM 12")]
    [InlineData("ss AM/PM mm", "01 PM 30")]
    [InlineData("yyyymmddhhmmss", "20200202123001")]
    [InlineData("h\"x\"mm", "12x30")]
    [InlineData("h\\xmm", "12x30")]
    [InlineData("h-mm", "12-30")]
    [InlineData("mm\"x\"ss", "30x01")]
    [InlineData("d\"h\"mm", "2h02")]
    [InlineData("mm\"s\"d", "02s2")]
    [InlineData("h[$-409]mm", "1230")]
    [InlineData("h[Red]:mm", "12:30")]
    [InlineData("mm[$x-409]ss", "30x01")]
    [InlineData("d[$-409]mm", "202")]
    [InlineData("d[$h-409]mm", "2h02")]
    [InlineData("[Red]mm", "02")]
    [InlineData("[>0]mm", "02")]
    [InlineData("[$-409]mmmm\\ d\\,\\ yyyy;@", "February 2, 2020")]
    [InlineData("[$x-409]mmmm", "xFebruary")]
    [InlineData("[$-409]d\\-mmm\\-yy;@", "2-Feb-20")]
    public void MonthsAndMinutes(string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(43863.520844907407), code));
    }

    /// <summary>Of a part in brackets the currency is shown, down to the first hyphen, and nothing else.</summary>
    [Theory]
    [InlineData(1234.5, "[$€-2]\\ #,##0.00", "€ 1,234.50")]
    [InlineData(-1234.5, "[$€-2]\\ #,##0.00", "-€ 1,234.50")]
    [InlineData(-1234.5, "#,##0.00\\ [$kr.-406]", "-1,234.50 kr.")]
    [InlineData(1234.5, "[$USD]\\ #,##0.00", "USD 1,234.50")]
    [InlineData(-1234.5, "[$₽-419]#,##0;[Red]\\-[$₽-419]#,##0", "-₽1,235")]
    [InlineData(1234.5, "[$-409]#,##0.00", "1,234.50")]
    [InlineData(1234.5, "[$A-B-409]0", "A1235")]
    [InlineData(1234.5, "[$]0", "1235")]
    [InlineData(1234.5, "[$0-409]0", "01235")]
    [InlineData(1234.5, "[$\"-409]0", "\"1235")]
    [InlineData(1234.5, "[$;-409]0", ";1235")]
    [InlineData(1234.5, "0[$.-409]0", "123.5")]
    [InlineData(1234.5, "0.0,[$k-409]", "1.2k")]
    [InlineData(1234.5, "0[$k-409],", "1235k,")]
    [InlineData(1234.5, "#[$-409],##0", "1,235")]
    [InlineData(-1234.5, "[$€-2]0.00E+00", "-€1.23E+03")]
    [InlineData(-1234.5, "[$€-2]# ?/?", "-€1234 1/2")]
    [InlineData(-1234.5, "[$€-2]General", "-€1234.5")]
    [InlineData(1234.5, "General[$€-2]", "1234.5€")]
    public void CurrenciesInBrackets(double value, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code));
    }

    [Fact]
    public void ACurrencyInBracketsStandsBesideTextToo()
    {
        Assert.Equal("€txt", Format(CellValue.Text("txt"), "0;0;0;[$€-2]@"));
        Assert.Equal("txt", Format(CellValue.Text("txt"), "[$€-2]0;@"));
    }

    /// <summary>
    /// A last section with a place for text is for text alone: numbers share the others as if it
    /// were not there, and a number none of them claims has no form at all.
    /// </summary>
    [Theory]
    [InlineData(-1234.5, "0.00;@", "-1234.50")]
    [InlineData(0, "0.00;(0.00);@", "0.00")]
    [InlineData(-1234.5, "0.00;(0.00);@", "(1234.50)")]
    [InlineData(-1234.5, "0;\"n\"@", "-1235")]
    [InlineData(-1234.5, "General;@", "-1234.5")]
    [InlineData(-1234.5, ";@", "-")]
    [InlineData(1234.5, ";@", "")]
    [InlineData(-1234.5, "yyyy;@", "#####")]
    [InlineData(-1234.5, "yyyy;\"neg\";@", "neg")]
    [InlineData(2, "[>100]0.0;@", "#####")]
    [InlineData(2, "[>100]0.0", "2")]
    [InlineData(-2, "[<0]0.0;@", "-2.0")]
    [InlineData(-2, "[<0]0.0", "2.0")]
    [InlineData(-2, "[<0]0.0;0.00;@", "2.0")]
    [InlineData(-2, "[>100]\"big\";\"small\";@", "-small")]
    [InlineData(0, "[>100]\"big\";\"small\";@", "small")]
    [InlineData(0, "[>100]0;[<0]-0;\"else\";@", "else")]
    [InlineData(0, "[>100]0.0;[<0]0.00;@", "#####")]
    [InlineData(0, "0.0;[<-5]0.00", "#####")]
    [InlineData(2, "0.0;[<-5]0.00", "2.0")]
    [InlineData(0, "0.0;[<=0]\"none\"", "none")]
    [InlineData(5, "0.0;[=5]\"five\"", "5.0")]
    public void NumbersLeaveTheSectionForTextAlone(double value, string code, string expected)
    {
        Assert.Equal(expected, Format(CellValue.Number(value), code));
    }

    [Theory]
    [InlineData("0.00;[Magenta]-0.00", TemporalKind.None)]
    [InlineData("[magenta]General", TemporalKind.None)]
    [InlineData("[Magenta]dd.mm.yyyy", TemporalKind.Date)]
    [InlineData("[h]:mm", TemporalKind.Duration)]
    [InlineData("[Red][mm]:ss", TemporalKind.Duration)]
    [InlineData("[ss].00", TemporalKind.Duration)]
    [InlineData("h:mm", TemporalKind.Date)]
    [InlineData("#,##0 [$kr-41D]", TemporalKind.None)]
    [InlineData("_-* #,##0.00 _D_M_-", TemporalKind.None)]
    [InlineData("0*d", TemporalKind.None)]
    [InlineData("h_smm", TemporalKind.Date)]
    internal void AFormatSaysWhatKindOfNumberACellHolds(string code, TemporalKind expected) =>
        Assert.Equal(expected, NumberFormatClassifier.ClassifyCode(code));

    /// <summary>
    /// What a number is taken for when the workbook is read, and that a number no date or duration
    /// can hold neither stops the reading nor gets lost.
    /// </summary>
    [Theory]
    [InlineData(-5, "0.00;[Magenta]-0.00", CellValueKind.Number)]
    [InlineData(1.5, "[h]:mm", CellValueKind.TimeSpan)]
    [InlineData(1e15, "[h]:mm", CellValueKind.Number)]
    [InlineData(-1e300, "[h]:mm", CellValueKind.Number)]
    [InlineData(45000, "yyyy-mm-dd", CellValueKind.DateTime)]
    [InlineData(3e6, "yyyy-mm-dd", CellValueKind.Number)]
    [InlineData(2958465.9999999999, "yyyy-mm-dd", CellValueKind.Number)]
    [InlineData(-1, "yyyy-mm-dd", CellValueKind.Number)]
    public async Task ANumberSurvivesTheFormatItHas(double number, string code, CellValueKind expected)
    {
        Workbook book = Workbook.Create();
        book.Sheets.Add("S").Cell("A1").SetValue(number).SetStyle(CellStyle.Default.NumberFormat(code));
        using var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;

        Workbook loaded = await Workbook.LoadAsync(stream, new LoadOptions(), TestContext.Current.CancellationToken);

        CellValue value = loaded.Sheets[0]["A1"];
        Assert.Equal(expected, value.Kind);
        Assert.Equal(number, value.ToSerialNumber(), tolerance: 1e-9);
    }

    /// <summary>One number without a date is no reason not to export the sheet around it.</summary>
    [Fact]
    public void AnExportGoesOnPastANumberNoCalendarHas()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.Cell("A1").SetValue("Due");
        sheet.Cell("A2").SetValue(3_000_000).SetStyle(CellStyle.Default.NumberFormat("yyyy-mm-dd"));
        sheet.Cell("A3").SetValue(1e15).SetStyle(CellStyle.Default.NumberFormat("h:mm"));
        sheet.Cell("A4").SetValue(45_000).SetStyle(CellStyle.Default.NumberFormat("yyyy-mm-dd"));

        string csv = sheet.ToCsv(CsvOptions.Default with { UseFormattedValues = true, NewLine = "\n" });
        string markdown = sheet.Workbook.ToMarkdown().Text;

        Assert.Equal("Due\n#####\n#####\n2023-03-15\n", csv);
        Assert.Contains("2023-03-15", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void TextGoesThroughTheFourthSectionOrUntouched()
    {
        Assert.Equal("hello", Format(CellValue.Text("hello"), "0.00"));
        Assert.Equal("<hello>", Format(CellValue.Text("hello"), "0.00;-0.00;0.00;\"<\"@\">\""));
        Assert.Equal("", Format(CellValue.Blank, "0.00"));
    }

    [Fact]
    public void GeneralAndAnEmptyCodeShowTheValueAsIs()
    {
        Assert.Equal("1234.5", Format(CellValue.Number(1234.5), "General"));
        Assert.Equal("1234.5", Format(CellValue.Number(1234.5), ""));
    }

    [Fact]
    public void CultureDecidesTheSeparators()
    {
        var german = CultureInfo.GetCultureInfo("de-DE");

        Assert.Equal("1.234,57", NumberFormatRenderer.Format(CellValue.Number(1234.567), "#,##0.00", german));
        Assert.Equal("Juli", NumberFormatRenderer.Format(
            CellValue.DateTime(new DateTime(2026, 7, 25)), "mmmm", german));
    }
}
