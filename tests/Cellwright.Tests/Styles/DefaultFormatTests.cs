using System.IO.Compression;
using System.Text.RegularExpressions;
using Cellwright.Model;
using Cellwright.Styles;
using Xunit;

namespace Cellwright.Tests.Styles;

/// <summary>
/// The format of cells that name none. It is the first one of the file and need not be Calibri 11: of the
/// real workbooks we test with, a third start from something else. Those cells used to turn to Calibri.
/// </summary>
public sealed class DefaultFormatTests
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ItIsReadFromTheFileAndSaved(bool preserve)
    {
        var options = new LoadOptions { PreserveUnknownParts = preserve, LeaveOpen = true };
        Workbook book = await Workbook.LoadAsync(await StartingFrom("Arial", 10), options, Cancel);
        Check(book);

        using var saved = new MemoryStream();
        await book.SaveAsync(saved, new SaveOptions { LeaveOpen = true }, Cancel);
        saved.Position = 0;
        Check(await Workbook.LoadAsync(saved, options, Cancel));

        // Excel measures columns with the font of the named style Normal, so that has to be the same one.
        string styles = Part(saved);
        string font = Regex.Match(styles, "<font>.*?</font>").Value;
        Assert.Contains("val=\"Arial\"", font, StringComparison.Ordinal);
        Assert.Contains("<sz val=\"10\"", font, StringComparison.Ordinal);
        Assert.Matches("<cellStyleXfs count=\"\\d+\"><xf numFmtId=\"0\" fontId=\"0\"", styles);
        Assert.Matches("<cellXfs count=\"\\d+\"><xf numFmtId=\"0\" fontId=\"0\"", styles);
    }

    [Fact]
    public async Task AStyleOfItsOwnStaysWhatItWas()
    {
        Workbook book = await Workbook.LoadAsync(await StartingFrom("Arial", 10), null, Cancel);
        Worksheet sheet = book.Sheets[0];

        Assert.Equal("Georgia", sheet.Cell("A2").StyleValue.Font.Name);

        // Asking for the default of the library by name gives that, not the default of the file.
        sheet.Cell("A2").SetStyle(CellStyle.Default);
        Assert.Equal("Calibri", sheet.Cell("A2").StyleValue.Font.Name);
        sheet.Cell("A2").SetStyle(StyleId.Default);
        Assert.Equal("Arial", sheet.Cell("A2").StyleValue.Font.Name);
    }

    [Fact]
    public async Task ADefaultFormatThatIsADateDoesNotShiftTheFixedOnes()
    {
        MemoryStream file = await StartingFrom(
            "Arial", 10, text => new Regex("(<cellXfs count=\"\\d+\"><xf numFmtId=)\"0\"").Replace(text, "$1\"22\"", 1));

        Workbook book = await Workbook.LoadAsync(file, null, Cancel);
        Worksheet sheet = book.Sheets[0];
        sheet["D1"] = CellValue.TimeSpan(TimeSpan.FromHours(30));
        using var saved = new MemoryStream();
        await book.SaveAsync(saved, new SaveOptions { LeaveOpen = true }, Cancel);
        saved.Position = 0;

        CellStyle duration = (await Workbook.LoadAsync(saved, null, Cancel)).Sheets[0].Cell("D1").StyleValue;
        Assert.Equal("[h]:mm:ss", duration.NumberFormat);
        Assert.Equal("Arial", duration.Font.Name);
    }

    /// <summary>
    /// Excel counts an empty cell that a file states as used, also when its format is no different from
    /// that of the cells around. In old workbooks the used range often ends with such cells.
    /// </summary>
    [Fact]
    public void AnEmptyCellStatedWithTheDefaultFormatIsUsed()
    {
        var arial = new CellStyle { Font = FontStyle.Default with { Name = "Arial", Size = 10 } };
        Workbook book = Workbook.Create();
        book.StylePool.StartFrom(arial);
        Worksheet sheet = book.Sheets.Add("S");
        var sink = new WorksheetContentSink(sheet, styleMap: [0, 0], relationships: [], preserveMarkup: false, _ => { });

        sink.OnCell(new CellRef(1, 1), CellValue.Text("text"), rawStyleIndex: 1, formula: null);
        Assert.Equal(StyleId.Default, sheet.Cell("A1").Style);
        sink.OnCell(new CellRef(2, 2), CellValue.Blank, rawStyleIndex: 1, formula: null);
        Assert.Equal(RangeRef.Parse("A1:B2"), sheet.UsedRange);
        sink.OnPooledCell(new CellRef(3, 3), CellValue.Blank, StyleId.Default, formula: null);
        Assert.Equal(RangeRef.Parse("A1:C3"), sheet.UsedRange);

        Assert.Equal(arial, sheet.Cell("C3").StyleValue);
        Assert.Equal(StyleId.Default, book.RegisterStyle(arial));
    }

    private static CancellationToken Cancel => TestContext.Current.CancellationToken;

    private static void Check(Workbook book)
    {
        Assert.Equal(("Arial", 10), (book.GetStyle(default).Font.Name, book.GetStyle(default).Font.Size));

        Worksheet sheet = book.Sheets[0];
        foreach (string cell in (string[])["A1", "B1", "C9"])
            Assert.Equal(("Arial", 10), (sheet.Cell(cell).StyleValue.Font.Name, sheet.Cell(cell).StyleValue.Font.Size));

        Assert.Equal("m/d/yy h:mm", sheet.Cell("B1").StyleValue.NumberFormat);
        Assert.Equal("Georgia", sheet.Cell("A2").StyleValue.Font.Name);
    }

    /// <summary>A workbook whose cells without a format of their own are set in the given font.</summary>
    private static async Task<MemoryStream> StartingFrom(string font, int size, Func<string, string>? more = null)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = "plain";
        sheet["B1"] = new DateTime(2026, 12, 31, 12, 30, 0);
        sheet["A2"] = "own";
        sheet.Cell("A2").SetStyle(CellStyle.Default with { Font = FontStyle.Default with { Name = "Georgia" } });

        var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, Cancel);
        string text = Part(stream).Replace("val=\"Calibri\"", $"val=\"{font}\"", StringComparison.Ordinal);
        text = new Regex("<sz val=\"11\"").Replace(text, $"<sz val=\"{size}\"", 1);
        if (more is not null)
        {
            string changed = more(text);
            Assert.NotEqual(text, changed);
            text = changed;
        }

        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.GetEntry("xl/styles.xml")!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("xl/styles.xml").Open());
            await writer.WriteAsync(text);
        }

        stream.Position = 0;
        return stream;
    }

    private static string Part(MemoryStream file)
    {
        using var zip = new ZipArchive(file, ZipArchiveMode.Read, leaveOpen: true);
        using var reader = new StreamReader(zip.GetEntry("xl/styles.xml")!.Open());
        return reader.ReadToEnd();
    }
}
