using System.IO.Compression;
using System.Text;
using System.Text.Json;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// <c>SHEET</c> and <c>SHEETS</c> count tabs, and a tab need not be a worksheet: a chart sheet has a
/// number too, though <see cref="Workbook.Sheets"/> does not list it.
/// </summary>
public sealed class SheetNumberTests
{
    private static CancellationToken Cancel => TestContext.Current.CancellationToken;

    /// <summary>What Excel 16.0 (build 20326) answered in the workbook built by <see cref="BookAsync"/>.</summary>
    [Fact]
    public async Task SheetsAreNumberedAsExcelNumbersThem()
    {
        Workbook book = await BookAsync();
        Worksheet sheet = book.Sheets["Two words"];
        List<JsonElement> lines = [.. ReadLines()];
        for (int i = 0; i < lines.Count; i++)
            sheet.Cell(i + 1, 5).SetFormula(lines[i].GetProperty("formula").GetString()!);
        book.Calculate();

        var failures = new List<string>();
        for (int i = 0; i < lines.Count; i++)
        {
            JsonElement excel = lines[i].GetProperty("excel");
            CellValue actual = sheet[i + 1, 5];
            bool same = excel.ValueKind switch
            {
                JsonValueKind.Number => actual.IsNumber && actual.GetNumber() == excel.GetDouble(),
                JsonValueKind.True => actual.IsBoolean && actual.GetBoolean(),
                _ => actual.ToString() == excel.GetString(),
            };
            if (!same)
                failures.Add($"{lines[i].GetProperty("formula").GetString()}: expected {excel.GetRawText()}, got {actual}");
        }

        Assert.Equal(75, lines.Count);
        Assert.True(failures.Count == 0, string.Join("\n", failures));
    }

    [Fact]
    public void ASheetThatMovesTakesItsNumberAlong()
    {
        var book = Workbook.Create();
        Worksheet first = book.Sheets.Add("First");
        book.Sheets.Add("Second");
        first.Cell("A1").SetFormula("SHEET()");
        first.Cell("A2").SetFormula("SHEET(\"Second\")");
        first.Cell("A3").SetFormula("SHEET(Second!A1)");
        first.Cell("A4").SetFormula("SHEETS()");
        first.Cell("A5").SetFormula("SHEET(\"Third\")");
        book.Calculate();
        Assert.Equal([1, 2, 2, 2], Numbers());
        Assert.Equal("#N/A", first["A5"].ToString());

        book.Sheets.Move("Second", 0);
        book.Calculate();
        Assert.Equal([2, 1, 1, 2], Numbers());

        book.Sheets.Add("Third");
        book.Calculate();
        Assert.Equal([2, 1, 1, 3], Numbers());
        Assert.Equal(3, first["A5"].GetNumber());

        book.Sheets["Third"].Name = "Last";
        book.Calculate();
        Assert.Equal("#N/A", first["A5"].ToString());

        double[] Numbers() => [.. new[] { "A1", "A2", "A3", "A4" }.Select(cell => first[cell].GetNumber())];
    }

    [Fact]
    public async Task AChartSheetKeepsItsPlaceWhenWorksheetsComeAndGo()
    {
        Workbook book = await BookAsync();
        Worksheet sheet = book.Sheets["Two words"];
        sheet.Cell("A1").SetFormula("SHEET(\"Chart\")");
        sheet.Cell("A2").SetFormula("SHEETS()");
        book.Sheets.Remove("Three");
        book.Calculate();
        Assert.Equal(3, sheet["A1"].GetNumber());
        Assert.Equal(4, sheet["A2"].GetNumber());

        using var saved = new MemoryStream();
        await book.SaveAsync(saved, new SaveOptions { LeaveOpen = true }, Cancel);
        saved.Position = 0;
        Workbook reloaded = await Workbook.LoadAsync(saved, new LoadOptions { LeaveOpen = true }, Cancel);
        reloaded.Calculate(new CalculateOptions { Force = true });
        Assert.Equal(3, reloaded.Sheets["Two words"]["A1"].GetNumber());
        Assert.Equal(4, reloaded.Sheets["Two words"]["A2"].GetNumber());
    }

    /// <summary>
    /// The tabs One, Two words, Chart (a chart sheet), Three (hidden) and Four, a table on the last,
    /// names, and cells with the names of sheets in them.
    /// </summary>
    private static async Task<Workbook> BookAsync()
    {
        using MemoryStream file = Package();
        Workbook book = await Workbook.LoadAsync(file, new LoadOptions { LeaveOpen = true }, Cancel);
        book.Sheets["Three"].Visibility = SheetVisibility.Hidden;
        Worksheet four = book.Sheets["Four"];
        four["H1"] = "a";
        four["H2"] = 1;
        four["H3"] = 2;
        four.Tables.Add("Tbl", "H1:H3");
        book.Names.Add("Cell", "'Two words'!$B$2");
        book.Names.Add("Num", "5");
        book.Names.Add("Txt", "\"Three\"");
        book.Names.Add("Across", "One:Four!$A$1");
        Worksheet two = book.Sheets["Two words"];
        two["Z1"] = "Three";
        two["Z2"] = "Four";
        two["Z3"] = 4;
        return book;
    }

    private static MemoryStream Package()
    {
        const string sheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        const string relationType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        string[] tabs = ["One", "Two words", "Chart", "Three", "Four"];
        static bool IsChart(string name) => name == "Chart";
        static string Part(string name, int number) => IsChart(name) ? "chartsheets/sheet1.xml" : $"worksheets/sheet{number}.xml";

        var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            Write(archive, "[Content_Types].xml", $"""
                <?xml version="1.0"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="{sheetType}sheet.main+xml"/>
                  {string.Concat(tabs.Select((name, i) => $"<Override PartName=\"/xl/{Part(name, i)}\" ContentType=\"{sheetType}{(IsChart(name) ? "chartsheet" : "worksheet")}+xml\"/>"))}
                </Types>
                """);
            Write(archive, "_rels/.rels", $"""
                <?xml version="1.0"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="{relationType}officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            Write(archive, "xl/workbook.xml", $"""
                <?xml version="1.0"?>
                <workbook xmlns="{main}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>{string.Concat(tabs.Select((name, i) => $"<sheet name=\"{name}\" sheetId=\"{i + 1}\" r:id=\"rId{i + 1}\"/>"))}</sheets>
                </workbook>
                """);
            Write(archive, "xl/_rels/workbook.xml.rels", $"""
                <?xml version="1.0"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  {string.Concat(tabs.Select((name, i) => $"<Relationship Id=\"rId{i + 1}\" Type=\"{relationType}{(IsChart(name) ? "chartsheet" : "worksheet")}\" Target=\"{Part(name, i)}\"/>"))}
                </Relationships>
                """);
            for (int i = 0; i < tabs.Length; i++)
            {
                Write(archive, "xl/" + Part(tabs[i], i), IsChart(tabs[i])
                    ? $"""<?xml version="1.0"?><chartsheet xmlns="{main}"/>"""
                    : $"""<?xml version="1.0"?><worksheet xmlns="{main}"><sheetData/></worksheet>""");
            }
        }

        stream.Position = 0;
        return stream;
    }

    private static void Write(ZipArchive archive, string path, string content)
    {
        using var writer = new StreamWriter(archive.CreateEntry(path).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    private static IEnumerable<JsonElement> ReadLines()
    {
        DirectoryInfo? directory = new(AppContext.BaseDirectory);
        while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "Cellwright.slnx")))
            directory = directory.Parent;
        Assert.NotNull(directory);
        foreach (string line in File.ReadLines(Path.Combine(directory.FullName, "tests", "Cellwright.Formulas.Tests", "excel-sheet-numbers.jsonl")))
        {
            using JsonDocument document = JsonDocument.Parse(line);
            yield return document.RootElement.Clone();
        }
    }
}
