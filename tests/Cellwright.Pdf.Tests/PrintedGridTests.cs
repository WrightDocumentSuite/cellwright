using Cellwright.Pdf.Fonts;
using Cellwright.Styles;
using Inkwright;
using Xunit;

namespace Cellwright.Pdf.Tests;

/// <summary>
/// How wide columns come out on paper, and what a value that has to fit its column looks like there. The
/// expected numbers and texts are what Excel 16 prints; the fonts have digits as wide as the real ones.
/// </summary>
public sealed class PrintedGridTests : IDisposable
{
    private const string Characters = " #%+-./:0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz";

    private readonly TestFont _fonts = new();
    private readonly PdfExportOptions _options = new();

    public PrintedGridTests() => _fonts
        .Install(_options, "Calibri", Characters, width: 507, lines: TestFont.LineTables.Calibri)
        .Install(_options, "Arial", Characters, width: 556, lines: TestFont.LineTables.Arial);

    public void Dispose() => _fonts.Dispose();

    /// <summary>
    /// Letters on a screen are narrower than the font draws them, and Excel stretches the columns by as
    /// much in print. Without that a number that just fits its column on the screen would not on paper.
    /// </summary>
    [Theory]
    [InlineData("Calibri", 11, null, null, null, 51.60)]
    [InlineData("Calibri", 11, 5.7109375, null, null, 32.28)]
    [InlineData("Calibri", 11, null, 15.0, null, 84.60)]
    [InlineData("Calibri", 11, null, null, 12, 77.35)]
    [InlineData("Calibri", 11, null, 15.0, 12, 84.60)]
    [InlineData("Calibri", 11, 5.7109375, 15.0, 12, 32.28)]
    [InlineData("Arial", 10, null, null, null, 50.52)]
    public async Task AColumnIsAsWideAsExcelPrintsIt(
        string font, double size, double? width, double? defaultWidth, int? baseWidth, double excel)
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet["A1"] = "a";
        sheet["B1"] = "b";
        if (width is double stated)
            sheet.Column("A").SetWidth(stated);

        book = await BookFile.WithStandardFont(book, font, size);
        book.Sheets[0].DefaultColumnWidth = defaultWidth;
        book.Sheets[0].BaseColumnWidth = baseWidth;

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal(excel, rendered.Find("b")!.Value.X - rendered.Find("a")!.Value.X, 0.1);
    }

    [Theory]
    [InlineData(507, 11, 7, 5.64)]
    [InlineData(507, 10, 7, 5.04)]
    [InlineData(507, 12, 8, 6.12)]
    [InlineData(556, 10, 7, 5.52)]
    [InlineData(556, 12, 9, 6.72)]
    [InlineData(600, 10, 8, 6.00)]
    public void ADigitHasWholePixelsAndWholeDots(int width, double size, int pixels, double points)
    {
        _fonts.Install(_options, "Digits", Characters, width: width);
        using PdfDocument document = PdfDocument.Create();
        var digits = new DigitMetrics(document.Fonts.Embed(_options.FontFiles["Digits"]));

        Assert.Equal(pixels, digits.OnScreen(size));
        Assert.Equal(points, digits.InPrint(size), 0.001);
    }

    [Fact]
    public void AFontThatListsItsWidthsForTheScreenIsTakenAtItsWord()
    {
        _fonts.Install(_options, "Listed", Characters, width: 556, tuned: (Em: 13, Digit: 8));
        using PdfDocument document = PdfDocument.Create();
        var digits = new DigitMetrics(document.Fonts.Embed(_options.FontFiles["Listed"]));

        Assert.Equal(8, digits.OnScreen(10));
        Assert.Equal(9, digits.OnScreen(12));
        Assert.Equal(5.52, digits.InPrint(10), 0.001);
    }

    /// <summary>A number in no format of its own gives up decimals, then all but its power of ten.</summary>
    [Theory]
    [InlineData(1234567890123, 4, "####")]
    [InlineData(1234567890123, 5, "1E+12")]
    [InlineData(1234567890123, 7, "1.2E+12")]
    [InlineData(1234567890123, 8, "1.23E+12")]
    [InlineData(1234567890123, 30, "1.23457E+12")]
    [InlineData(12345678901, 11, "12345678901")]
    [InlineData(12345678901, 10, "1.2346E+10")]
    [InlineData(1d / 3, 4, "0.33")]
    [InlineData(1d / 3, 1, "0")]
    [InlineData(1d / 3, 30, "0.333333333")]
    [InlineData(-3.14159265358979, 4, "-3.1")]
    [InlineData(99999.5, 6, "100000")]
    public void ANumberIsRoundedToItsColumn(double value, int digits, string excel) =>
        Assert.Equal(excel, Shown(value, digits, CellStyle.Default));

    /// <summary>What cannot be rounded is not cut either: half a date would be read as another date.</summary>
    [Theory]
    [InlineData("yyyy-mm-dd", 9, "#########")]
    [InlineData("yyyy-mm-dd", 10, "2023-03-15")]
    [InlineData("0.00", 7, "#######")]
    [InlineData("0.00", 8, "45000.00")]
    public void AValueInAFormatFitsOrIsHashes(string format, int digits, string excel) =>
        Assert.Equal(excel, Shown(45000, digits, CellStyle.Default with { NumberFormat = format }));

    [Fact]
    public void AnswersAndErrorsFitOrAreHashesToo()
    {
        Assert.Equal("####", Shown(false, 4, CellStyle.Default));
        Assert.Equal("FALSE", Shown(false, 5, CellStyle.Default));
        Assert.Equal("####", Shown(ExcelError.DivisionByZero, 4, CellStyle.Default));
    }

    [Fact]
    public void ADateGoesRightAsTheNumberItIs()
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet["A1"] = new DateTime(2023, 3, 15);
        sheet["A2"] = 45000;
        sheet.Column("A").SetWidth(20);
        sheet.Cell("A1").SetStyle(CellStyle.Default with { NumberFormat = "yyyy-mm-dd" });

        using Rendered rendered = Rendered.Of(book, _options);
        double[] ends = [.. rendered.Letters()
            .GroupBy(letter => Math.Round(letter.Origin.Y))
            .Select(line => line.Max(letter => letter.Origin.X))];

        Assert.Equal(2, ends.Length);
        Assert.Equal(ends[0], ends[1], 0.01);
        Assert.True(ends[0] > sheet.PageSetup.Margins!.Value.Left * 72 + 80, $"the values end at {ends[0]}");
    }

    /// <summary>A step of indent is three spaces of the standard font, whatever the cell is set in.</summary>
    [Theory]
    [InlineData(HorizontalAlignment.Left, 1)]
    [InlineData(HorizontalAlignment.Right, -1)]
    public void AnIndentKeepsTheTextOffTheSideItIsAlignedTo(HorizontalAlignment side, int direction)
    {
        (Workbook book, Worksheet sheet) = Book();
        for (int indent = 0; indent <= 2; indent++)
        {
            sheet[indent + 1, 1] = "x";
            sheet.Cell(indent + 1, 1).SetStyle(CellStyle.Default with
            {
                Font = FontStyle.Default with { Name = "Arial", Size = 16 },
                Alignment = Alignment.Default with { Horizontal = side, Indent = indent },
            });
        }

        sheet.Column("A").SetWidth(20);

        using Rendered rendered = Rendered.Of(book, _options);
        double[] at = [.. rendered.Letters().Where(letter => letter.Text == "x").Select(letter => letter.Origin.X)];

        Assert.Equal(3 * 5.64 * direction, at[1] - at[0], 0.01);
        Assert.Equal(3 * 5.64 * direction, at[2] - at[1], 0.01);
    }

    [Fact]
    public void AFittedColumnShowsItsNumberInFull()
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet["A1"] = 12345678901;
        sheet["B1"] = 1d / 3;
        sheet["C1"] = new DateTime(2023, 3, 15);
        sheet.Cell("C1").SetStyle(CellStyle.Default with { NumberFormat = "yyyy-mm-dd" });
        sheet.AutoFitColumns(new AutoFitOptions { FontFiles = new Dictionary<string, string>(_options.FontFiles) });

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal("123456789010.3333333332023-03-15", rendered.Lines().Single());
    }

    /// <summary>What a cell shows in a column with room for so many digits.</summary>
    private string Shown(CellValue value, int digits, CellStyle style)
    {
        (Workbook book, Worksheet sheet) = Book();
        sheet["A1"] = value;
        sheet.Cell("A1").SetStyle(style);
        sheet.Column("A").SetWidth(digits + (5 / 7d));

        using Rendered rendered = Rendered.Of(book, _options);
        return string.Concat(rendered.Letters().Select(letter => letter.Text));
    }

    private static (Workbook Book, Worksheet Sheet) Book()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.PageSetup.Margins = PageMargins.Normal;
        return (book, sheet);
    }
}
