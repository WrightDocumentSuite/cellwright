using System.Text.RegularExpressions;
using Cellwright.Styles;
using Xunit;

namespace Cellwright.Pdf.Tests;

/// <summary>
/// How tall lines and rows are, and where in its cell a text stands. The expected numbers were measured
/// on what Excel 16 prints, and the fonts say the same about their lines as the real ones.
/// </summary>
public sealed class LineHeightTests : IDisposable
{
    /// <summary>What a point of a row comes to in print under Calibri 11: a row of 15 points takes 14.52.</summary>
    private const double Print = 14.52 / 15;

    private const string Letters = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 ";

    private readonly TestFont _fonts = new();
    private readonly PdfExportOptions _options = new();

    public LineHeightTests() => _fonts
        .Install(_options, "Calibri", Letters, lines: TestFont.LineTables.Calibri)
        .Install(_options, "Arial", Letters, lines: TestFont.LineTables.Arial);

    public void Dispose() => _fonts.Dispose();

    [Theory]
    [InlineData("Calibri", 8, 10.80, false)]
    [InlineData("Calibri", 11, 14.53, false)]
    [InlineData("Calibri", 11, 14.53, true)]
    [InlineData("Calibri", 18, 22.92, false)]
    [InlineData("Calibri", 36, 45.01, false)]
    [InlineData("Arial", 10, 12.36, false)]
    [InlineData("Arial", 10, 12.36, true)]
    [InlineData("Arial", 24, 28.56, false)]
    public void LinesAreAsFarApartAsExcelPrintsThem(string font, double size, double excel, bool rich)
    {
        (Workbook book, Worksheet sheet) = Book();
        FontStyle style = FontStyle.Default with { Name = font, Size = size };
        Set(sheet, "A1", "a\nb\nc", style, Alignment.Default with { WrapText = true });
        if (rich)
        {
            sheet.Cell("A1").SetRichText(new RichText(
                new RichTextRun("a\n", style with { Underline = UnderlineStyle.Single }), new RichTextRun("b\nc", style)));
        }

        sheet.Row(1).SetHeight(200);

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal(excel, (Y(rendered, "a") - Y(rendered, "c")) / 2, 0.35);
    }

    [Theory]
    [InlineData("Calibri", 11, VerticalAlignment.Top, 11.03)]
    [InlineData("Calibri", 11, VerticalAlignment.Center, 53.99)]
    [InlineData("Calibri", 11, VerticalAlignment.Bottom, 96.74)]
    [InlineData("Calibri", 24, VerticalAlignment.Top, 23.31)]
    [InlineData("Calibri", 24, VerticalAlignment.Bottom, 92.78)]
    [InlineData("Arial", 24, VerticalAlignment.Top, 22.83)]
    [InlineData("Arial", 24, VerticalAlignment.Bottom, 94.10)]
    // Small text stands where the standard font would, so a row in several sizes has one baseline.
    [InlineData("Arial", 8, VerticalAlignment.Bottom, 96.74)]
    public void TextStandsInItsCellWhereExcelPrintsIt(string font, double size, VerticalAlignment vertical, double excel)
    {
        (Workbook book, Worksheet sheet) = Book();
        Set(sheet, "A1", "a", FontStyle.Default with { Name = font, Size = size }, Alignment.Default with { Vertical = vertical });
        sheet.Row(1).SetHeight(104);

        using Rendered rendered = Rendered.Of(book, _options);

        double top = rendered.Document.Pages[0].Height - (sheet.PageSetup.Margins!.Value.Top * 72);
        Assert.Equal(excel, top - Y(rendered, "a"), 0.75);
    }

    [Theory]
    [InlineData("Calibri", 8, 1, 15)]
    [InlineData("Calibri", 11, 1, 15)]
    [InlineData("Calibri", 11, 2, 30)]
    [InlineData("Calibri", 11, 5, 75)]
    [InlineData("Calibri", 12, 5, 78.75)]
    [InlineData("Calibri", 18, 1, 23.25)]
    [InlineData("Calibri", 18, 5, 116.25)]
    [InlineData("Arial", 12, 1, 15.75)]
    [InlineData("Arial", 14, 2, 36)]
    public void ARowWithoutAHeightIsAsTallAsExcelMakesIt(string font, double size, int lines, double excel)
    {
        (Workbook book, Worksheet sheet) = Book();
        Set(
            sheet,
            "A2",
            string.Join('\n', Enumerable.Repeat("a", lines)),
            FontStyle.Default with { Name = font, Size = size },
            Alignment.Default with { WrapText = lines > 1 });

        // The screen Excel measures on has whole pixels, and a line of ours may be one off.
        Assert.Equal(excel * Print, Heights(book, 2)[0], (0.83 * lines) + 0.01);

        sheet.AutoFitRows(new AutoFitOptions { FontFiles = new Dictionary<string, string>(_options.FontFiles) });
        Assert.Equal(excel, sheet.Row(2).Height!.Value, (0.76 * lines) + 0.01);
    }

    [Theory]
    [InlineData("Calibri", 11, 14.52)]
    [InlineData("Calibri", 18, 22.92)]
    [InlineData("Arial", 10, 12.36)]
    [InlineData("Arial", 14, 17.16)]
    public async Task ARowWithNothingOfItsOwnGoesByTheStandardFont(string font, int size, double excel)
    {
        (Workbook book, Worksheet _) = Book();

        Workbook edited = await BookFile.WithStandardFont(book, font, size);

        // The default height in the file is one Excel does not go by.
        Assert.All(Heights(edited, 3), height => Assert.Equal(excel, height, 0.12));
    }

    [Theory]
    [InlineData("defaultRowHeight=\"30\"", 15, 45)]
    [InlineData("defaultRowHeight=\"30\" customHeight=\"1\"", 30, 30)]
    public async Task ASheetThatInsistsOnItsDefaultHeightGetsIt(string format, double plain, double wrapped)
    {
        (Workbook book, Worksheet sheet) = Book();
        Set(sheet, "A3", "a\nb\nc", FontStyle.Default, Alignment.Default with { WrapText = true });

        Workbook edited = await BookFile.Edited(book, "xl/worksheets/sheet1.xml", text => BookFile.Once(
            Regex.Replace(text, "<sheetFormatPr[^>]*/>", string.Empty), "<(cols|sheetData)>", $"<sheetFormatPr {format}/><$1>"));

        Same([plain, wrapped, plain], Heights(edited, 4));

        edited.Sheets.Copy("Sheet1", "Copy");
        edited.Sheets.Remove("Sheet1");
        Same([plain, wrapped, plain], Heights(edited, 4));
    }

    [Fact]
    public void AnEmptyCellInALargeFontMakesItsRowTallerToo()
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet.Cell("D2").SetStyle(CellStyle.Default with { Font = FontStyle.Default with { Size = 18 } });

        Same([23.25, 15], Heights(book, 3));

        sheet.AutoFitRows(new AutoFitOptions { FontFiles = new Dictionary<string, string>(_options.FontFiles) });
        Assert.Equal(23.25, sheet.Row(2).Height!.Value, 0.01);
    }

    [Fact]
    public void AMergedCellTakesOneLineHoweverItsTextWraps()
    {
        (Workbook book, Worksheet sheet) = Book();
        Alignment wrap = Alignment.Default with { WrapText = true };
        Set(sheet, "A2", "a\nb\nc", FontStyle.Default, wrap);
        Set(sheet, "A3", "a\nb\nc", FontStyle.Default with { Size = 18 }, wrap);
        sheet.Merge(RangeRef.Parse("A2:B2"));
        sheet.Merge(RangeRef.Parse("A3:B3"));

        Same([15, 23.25], Heights(book, 3));
    }

    [Theory]
    [InlineData(90)]
    [InlineData(180)]
    [InlineData(45)]
    [InlineData(135)]
    [InlineData(Alignment.StackedRotation)]
    public void ARowIsTallEnoughForTurnedText(int rotation)
    {
        const string Text = "turnedways";
        (Workbook book, Worksheet sheet) = Book();
        Set(sheet, "A2", Text, FontStyle.Default, Alignment.Default with { TextRotation = rotation });
        sheet.Column("A").SetWidth(20);

        double height = Heights(book, 2)[0];

        // Ten letters of 0.6 em; Excel leaves about a third of an em more at the ends.
        double length = 10 * 0.6 * 11;
        double expected = rotation switch
        {
            Alignment.StackedRotation => 10 * 15.0,
            45 or 135 => (length + 3.85 + 14.4) * Math.Sqrt(0.5),
            _ => length + 3.85,
        };
        Assert.InRange(height / Print, expected - 0.9, expected + 0.8);

        using Rendered rendered = Rendered.Of(book, _options);
        Assert.Equal(Text.Length, rendered.Letters().Count(letter => letter.Text != "x"));
    }

    /// <summary>
    /// A line is taller than its letters, so a row that other programs made a little lower than Excel
    /// would still shows them all.
    /// </summary>
    [Theory]
    [InlineData(VerticalAlignment.Bottom, 26.5, true)]
    [InlineData(VerticalAlignment.Center, 27, true)]
    [InlineData(VerticalAlignment.Top, 28, true)]
    [InlineData(VerticalAlignment.Bottom, 25, false)]
    [InlineData(VerticalAlignment.Center, 25, false)]
    [InlineData(VerticalAlignment.Top, 26, false)]
    public void TheLastLineIsDrawnWhenItsLettersFit(VerticalAlignment vertical, double height, bool drawn)
    {
        (Workbook book, Worksheet sheet) = Book();
        Set(sheet, "A1", "a\nb", FontStyle.Default, Alignment.Default with { WrapText = true, Vertical = vertical });
        sheet.Row(1).SetHeight(height / Print);

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.NotNull(rendered.Find("a"));
        Assert.Equal(drawn, rendered.Find("b") is not null);
    }

    [Theory]
    [InlineData(15, false)]
    [InlineData(8, true)]
    public void ARowTooLowForItsLineCutsItAtTheEdge(double height, bool cut)
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet["A1"] = "a";
        sheet["B1"] = CellValue.Blank;
        sheet.Row(1).SetHeight(height);

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal(cut, rendered.Content().Contains("\nW\nn\n", StringComparison.Ordinal));
    }

    [Fact]
    public void AHeaderStartsInTheStandardFontAndKeepsOneBaseline()
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet.PageSetup.Header = new HeaderFooterText { Default = "&La&20b" };
        sheet.PageSetup.Footer = new HeaderFooterText { Default = "&Lc&20d" };

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal(11, rendered.Letters().Single(letter => letter.Text == "a").FontSize, 0.01);
        Assert.Equal(Y(rendered, "a"), Y(rendered, "b"), 0.01);
        Assert.Equal(Y(rendered, "c"), Y(rendered, "d"), 0.01);

        // Excel prints a header of 20 points 20.04 below its margin, and a footer 6.7 above.
        double height = rendered.Document.Pages[0].Height;
        Assert.Equal(20.04, height - (sheet.PageSetup.Margins!.Value.Header * 72) - Y(rendered, "b"), 0.75);
        Assert.Equal(6.7, Y(rendered, "d") - (sheet.PageSetup.Margins!.Value.Footer * 72), 1.0);
    }

    [Fact]
    public void ARowNumberStandsOnTheLineOfItsRow()
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet.PageSetup.PrintHeadings = true;
        sheet.Row(1).SetHeight(60);

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal(Y(rendered, "x"), Y(rendered, "1"), 0.01);
    }

    /// <summary>
    /// The columns of a file were made to the digits of its own font. Where that is not here, the digits
    /// of the font drawn instead are the wrong measure: those of Arial made such columns an eighth wider.
    /// </summary>
    [Theory]
    [InlineData("\u5B8B\u4F53", 12, 6)]
    [InlineData("Aptos Narrow", 11, 6.6)]
    [InlineData("Arial", 10, 6)]
    public async Task AColumnIsMeasuredByTheStandardFont(string font, int size, double digit)
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet["A1"] = "a";
        sheet["B1"] = "b";
        sheet.Column("A").SetWidth(20);

        Workbook edited = await BookFile.WithStandardFont(book, font, size);
        using Rendered rendered = Rendered.Of(edited, _options);

        // The digits of the test fonts are 0.6 em, so a stand-in is told from a measured font. On paper
        // they have a whole number of dots, 600 to the inch, whatever pixels they have on the screen.
        Assert.Equal(20 * digit, rendered.Find("b")!.Value.X - rendered.Find("a")!.Value.X, 0.76);
    }

    /// <summary>Whether rows of these heights in the file were printed as tall as Excel prints them.</summary>
    private static void Same(double[] expected, double[] actual)
    {
        Assert.Equal(expected.Length, actual.Length);
        Assert.All(expected.Zip(actual), pair => Assert.Equal(pair.First * Print, pair.Second, 0.3));
    }

    /// <summary>A sheet with a letter in the first rows of its second column, by which their heights are seen.</summary>
    private static (Workbook Book, Worksheet Sheet) Book()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.PageSetup.Margins = PageMargins.Normal;
        for (int row = 1; row <= 4; row++)
            sheet[row, 3] = "x";

        return (book, sheet);
    }

    private static void Set(Worksheet sheet, string cell, string text, FontStyle font, Alignment alignment)
    {
        sheet[cell] = text;
        sheet.Cell(cell).SetStyle(CellStyle.Default with { Font = font, Alignment = alignment });
    }

    private static double Y(Rendered rendered, string letter) => rendered.Find(letter)!.Value.Y;

    /// <summary>How tall the rows from the second to the given one are printed.</summary>
    private double[] Heights(Workbook book, int last)
    {
        using Rendered rendered = Rendered.Of(book, _options);
        double[] lines = [.. rendered.Letters().Where(letter => letter.Text == "x").Select(letter => letter.Origin.Y)];
        return [.. Enumerable.Range(1, last - 1).Select(row => Math.Round(lines[row - 1] - lines[row], 3))];
    }
}
