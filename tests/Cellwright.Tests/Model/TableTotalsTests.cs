using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Xunit;

namespace Cellwright.Tests.Model;

/// <summary>
/// Excel refuses a whole workbook when a table part and the cells of its totals row disagree.
/// Which combinations it accepts was found by opening each of them in Excel 16, and the
/// expectations here are its answers.
/// </summary>
public sealed class TableTotalsTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>The part Excel itself writes for <see cref="Book"/>, with a filter and a calculated column added.</summary>
    private const string ExcelPart =
        """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:E5" totalsRowCount="1"><autoFilter ref="A1:E4"/><tableColumns count="5"><tableColumn id="1" name="Region" totalsRowLabel="Total"/><tableColumn id="2" name="Qty" totalsRowFunction="sum"/><tableColumn id="3" name="Price" totalsRowFunction="average"/><tableColumn id="4" name="Amount" totalsRowFunction="custom"><calculatedColumnFormula>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]</calculatedColumnFormula><totalsRowFormula>SUM(Sales[Amount])*2</totalsRowFormula></tableColumn><tableColumn id="5" name="Note"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>
        """;

    private static Workbook Book()
    {
        Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets.Add("Data");
        string[] columns = ["Region", "Qty", "Price", "Amount", "Note"];
        for (int i = 0; i < columns.Length; i++)
            sheet[1, i + 1] = columns[i];
        for (int row = 2; row <= 4; row++)
        {
            sheet[row, 1] = $"r{row}";
            sheet[row, 2] = row;
            sheet[row, 3] = row * 10;
            sheet[row, 4] = row * 100;
            sheet[row, 5] = "x";
        }

        sheet["A5"] = "Total";
        sheet.Cell("B5").SetFormula("SUBTOTAL(109,Sales[Qty])");
        sheet.Cell("C5").SetFormula("SUBTOTAL(101,Sales[Price])");
        sheet.Cell("D5").SetFormula("SUM(Sales[Amount])*2");
        sheet.Tables.Add(new ExcelTable
        {
            Name = "Sales",
            Range = RangeRef.Parse("A1:E5"),
            Columns = columns,
            HasTotalsRow = true,
        });
        return workbook;
    }

    /// <summary>The workbook as it comes from a file whose table part Excel wrote.</summary>
    private static async Task<Workbook> LoadedFromExcelAsync(Action<ZipArchive>? change = null)
    {
        using MemoryStream stream = await SaveAsync(Book());
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            Replace(archive, "xl/tables/table1.xml", _ => ExcelPart);
            change?.Invoke(archive);
        }

        stream.Position = 0;
        return await Workbook.LoadAsync(
            stream, new LoadOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
    }

    private static void Replace(ZipArchive archive, string name, Func<string, string> change)
    {
        ZipArchiveEntry entry = archive.GetEntry(name)!;
        string text;
        using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
            text = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(change(text));
    }

    private static async Task<MemoryStream> SaveAsync(Workbook workbook)
    {
        var stream = new MemoryStream();
        await workbook.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;
        using (SpreadsheetDocument document = SpreadsheetDocument.Open(stream, isEditable: false))
        {
            ValidationErrorInfo? error = new OpenXmlValidator()
                .Validate(document, TestContext.Current.CancellationToken)
                .FirstOrDefault();
            Assert.True(error is null, $"{error?.Path?.XPath} {error?.Description}");
        }

        stream.Position = 0;
        return stream;
    }

    /// <summary>Saves the workbook and returns one part of the package, or null when it is not there.</summary>
    private static async Task<string?> PartAsync(Workbook workbook, string prefix)
    {
        using MemoryStream stream = await SaveAsync(workbook);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        ZipArchiveEntry? entry = archive.Entries
            .SingleOrDefault(e => e.FullName.StartsWith(prefix, StringComparison.Ordinal));
        if (entry is null)
            return null;
        using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
        return await reader.ReadToEndAsync(TestContext.Current.CancellationToken);
    }

    private static Task<string?> TablePartAsync(Workbook workbook) => PartAsync(workbook, "xl/tables/");

    /// <summary>The <c>totalsRowFunction</c> of every column, with a dash where there is none.</summary>
    private static string Declared(string? part) => string.Join(' ', XElement.Parse(part!)
        .Descendants(Main + "tableColumn")
        .Select(column => (string?)column.Attribute("totalsRowFunction") ?? "-"));

    private static async Task<XElement?> CellAsync(Workbook workbook, string cell) =>
        XElement.Parse((await PartAsync(workbook, "xl/worksheets/sheet1.xml"))!)
            .Descendants(Main + "c")
            .SingleOrDefault(c => (string?)c.Attribute("r") == cell);

    [Fact]
    public async Task ANewTableDeclaresTheFormulasOfItsTotalsRow()
    {
        string? part = await TablePartAsync(Book());

        Assert.Equal("- custom custom custom -", Declared(part));
        Assert.Contains("totalsRowCount=\"1\"", part, StringComparison.Ordinal);
        Assert.DoesNotContain("totalsRowFormula", part, StringComparison.Ordinal);
    }

    [Fact]
    public async Task WithoutATotalsRowNothingIsDeclared()
    {
        Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets.Add("Data");
        sheet["A1"] = "Qty";
        sheet["A2"] = 1;
        sheet.Cell("A3").SetFormula("A2*2");
        sheet.Tables.Add("Sales", "A1:A3");

        Assert.Equal("-", Declared(await TablePartAsync(workbook)));
        Assert.Null((await CellAsync(workbook, "A2"))!.Element(Main + "f"));
    }

    public static TheoryData<CellValue, string, string> Constants() => new()
    {
        { 900, "900", "900" },
        { -0.00000015, "-1.5E-07", "-1.5E-07" },
        { true, "TRUE", "1" },
        { false, "FALSE", "0" },
        { new DateTime(2026, 12, 23, 12, 0, 0), "46379.5", "46379.5" },
        { TimeSpan.FromHours(36), "1.5", "1.5" },
        { CellValue.Error(ExcelError.NotAvailable), "#N/A", "#N/A" },
        // Excel reads no formula that spells an error newer than the format.
        { CellValue.Error(ExcelError.Spill), "#VALUE!", "#VALUE!" },
    };

    [Theory]
    [MemberData(nameof(Constants))]
    public async Task AConstantOfTheTotalsRowIsWrittenAsAFormula(CellValue constant, string formula, string cached)
    {
        Workbook workbook = Book();
        workbook.Sheets[0].Cell("E5").SetValue(constant);

        XElement cell = (await CellAsync(workbook, "E5"))!;

        Assert.Equal(formula, cell.Element(Main + "f")?.Value);
        Assert.Equal(cached, cell.Element(Main + "v")?.Value);
        Assert.Equal("- custom custom custom custom", Declared(await TablePartAsync(workbook)));
        // The model keeps what was put into it: only the file spells the constant as a formula.
        Assert.Null(workbook.Sheets[0].Cell("E5").Formula);
        Assert.Equal(constant, workbook.Sheets[0].Cell("E5").Value);
    }

    [Fact]
    public async Task ConstantsAroundTheTotalsRowStayConstants()
    {
        Workbook workbook = Book();
        Worksheet sheet = workbook.Sheets[0];
        sheet["F5"] = 1;
        sheet["B6"] = 2;

        foreach (string cell in new[] { "B4", "F5", "B6" })
            Assert.Null((await CellAsync(workbook, cell))!.Element(Main + "f"));
    }

    [Fact]
    public async Task AnUntouchedPartIsKeptAsItCame()
    {
        Workbook workbook = await LoadedFromExcelAsync();
        workbook.Sheets[0]["B2"] = 50;

        Assert.Equal(ExcelPart, await TablePartAsync(workbook));
    }

    /// <summary>What a cell of the totals row may become while Excel still accepts the original part.</summary>
    [Theory]
    [InlineData("A5", null)]
    [InlineData("B5", null)]
    [InlineData("B5", 100.0)]
    [InlineData("B5", "text")]
    [InlineData("B5", "=SUBTOTAL(109,Sales[Qty])")]
    [InlineData("D5", "=SUM(D2:D4)")]
    [InlineData("E5", "text")]
    public async Task AnEditTheOriginalPartAllowsKeepsIt(string cell, object? content)
    {
        Workbook workbook = await LoadedFromExcelAsync();
        Put(workbook.Sheets[0].Cell(cell), content);

        Assert.Equal(ExcelPart, await TablePartAsync(workbook));
    }

    /// <summary>What Excel refuses under the original part, and what the part has to say instead.</summary>
    [Theory]
    [InlineData("A5", "Sum", "- custom custom custom -")]
    [InlineData("A5", "=COUNTA(A2:A4)", "custom custom custom custom -")]
    [InlineData("A5", 5.0, "custom custom custom custom -")]
    [InlineData("B5", "=SUM(B2:B4)", "- custom custom custom -")]
    [InlineData("B5", "=100", "- custom custom custom -")]
    [InlineData("D5", null, "- custom custom - -")]
    [InlineData("D5", "text", "- custom custom - -")]
    [InlineData("D5", 5.0, "- custom custom custom -")]
    [InlineData("E5", 5.0, "- custom custom custom custom")]
    [InlineData("E5", "=1+1", "- custom custom custom custom")]
    public async Task AnEditTheOriginalPartForbidsRegeneratesIt(string cell, object? content, string declared)
    {
        Workbook workbook = await LoadedFromExcelAsync();
        Put(workbook.Sheets[0].Cell(cell), content);

        Assert.Equal(declared, Declared(await TablePartAsync(workbook)));
    }

    [Fact]
    public async Task ATotalReadAsASharedFormulaCountsAsUntouched()
    {
        Workbook workbook = await LoadedFromExcelAsync(static archive =>
            Replace(archive, "xl/worksheets/sheet1.xml", static xml => xml
                .Replace("<f>SUBTOTAL(109,Sales[Qty])</f>", "<f t=\"shared\" ref=\"B5:C5\" si=\"0\">SUBTOTAL(109,B2:B4)</f>", StringComparison.Ordinal)
                .Replace("<f>SUBTOTAL(101,Sales[Price])</f>", "<f t=\"shared\" si=\"0\"/>", StringComparison.Ordinal)));

        Assert.Equal(ExcelPart, await TablePartAsync(workbook));
        Assert.Equal("SUBTOTAL(109,C2:C4)", workbook.Sheets[0].Cell("C5").Formula);
    }

    /// <summary>Such files came out of Cellwright 0.2.0. Loading and saving one makes it open again.</summary>
    [Fact]
    public async Task APartThatNeverMatchedItsTotalsRowIsRepaired()
    {
        Workbook workbook = await LoadedFromExcelAsync(static archive =>
            Replace(archive, "xl/tables/table1.xml", static _ =>
                """
                <table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:E5" totalsRowCount="1"><autoFilter ref="A1:E4"/><tableColumns count="5"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Price"/><tableColumn id="4" name="Amount"/><tableColumn id="5" name="Note"/></tableColumns></table>
                """));

        Assert.Equal("- custom custom custom -", Declared(await TablePartAsync(workbook)));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(3)]
    [InlineData(5)]
    public async Task AMovedTotalsRowIsStillDeclared(int insertedBefore)
    {
        Workbook workbook = await LoadedFromExcelAsync();
        workbook.Sheets[0].InsertRows(insertedBefore);

        string? part = await TablePartAsync(workbook);

        Assert.Equal("- custom custom custom -", Declared(part));
        Assert.True(workbook.Sheets[0].Tables[0].HasTotalsRow);
        Assert.Equal(6, workbook.Sheets[0].Tables[0].Range.End.Row);
    }

    [Theory]
    [InlineData(5, 1, "A1:E4")]
    [InlineData(4, 2, "A1:E3")]
    public async Task DeletingTheTotalsRowTurnsTotalsOff(int first, int count, string left)
    {
        Workbook workbook = await LoadedFromExcelAsync();
        Worksheet sheet = workbook.Sheets[0];

        sheet.DeleteRows(first, count);

        ExcelTable table = Assert.Single(sheet.Tables);
        Assert.False(table.HasTotalsRow);
        Assert.True(table.HasHeaderRow);
        Assert.Equal(RangeRef.Parse(left), table.Range);
        string? part = await TablePartAsync(workbook);
        Assert.DoesNotContain("totalsRow", part, StringComparison.Ordinal);
        Assert.Contains($"<autoFilter ref=\"{left}\"/>", part, StringComparison.Ordinal);
        Assert.Null((await CellAsync(workbook, $"B{table.Range.End.Row}"))!.Element(Main + "f"));
    }

    [Fact]
    public async Task DeletingTheHeaderRowTurnsTheHeaderOff()
    {
        Workbook workbook = await LoadedFromExcelAsync();
        Worksheet sheet = workbook.Sheets[0];

        sheet.DeleteRows(1);

        ExcelTable table = Assert.Single(sheet.Tables);
        Assert.False(table.HasHeaderRow);
        Assert.True(table.HasTotalsRow);
        Assert.Equal(RangeRef.Parse("A1:E4"), table.Range);
        Assert.Equal(["Region", "Qty", "Price", "Amount", "Note"], table.Columns);
        string? part = await TablePartAsync(workbook);
        Assert.Contains("headerRowCount=\"0\"", part, StringComparison.Ordinal);
        Assert.DoesNotContain("autoFilter", part, StringComparison.Ordinal);
        Assert.Equal("- custom custom custom -", Declared(part));
    }

    /// <summary>Excel refuses a table without a row of data, so what is left stops being one.</summary>
    [Theory]
    [InlineData(2, 3)]
    [InlineData(2, 4)]
    [InlineData(1, 4)]
    public async Task ATableWithoutDataIsNoLongerATable(int first, int count)
    {
        Workbook workbook = await LoadedFromExcelAsync();

        workbook.Sheets[0].DeleteRows(first, count);

        Assert.Empty(workbook.Sheets[0].Tables);
        Assert.Null(await TablePartAsync(workbook));
    }

    [Fact]
    public async Task ATableWithoutAHeaderHasNoFilterAndSurvivesOnOneRow()
    {
        Workbook workbook = Workbook.Create();
        Worksheet sheet = workbook.Sheets.Add("Data");
        sheet["A2"] = 1;
        sheet["B2"] = 2;
        sheet.Tables.Add("Sales", "A2:B2", hasHeaderRow: false);

        sheet.InsertRows(1);

        Assert.Equal(RangeRef.Parse("A3:B3"), Assert.Single(sheet.Tables).Range);
        string? part = await TablePartAsync(workbook);
        Assert.Contains("headerRowCount=\"0\"", part, StringComparison.Ordinal);
        Assert.DoesNotContain("autoFilter", part, StringComparison.Ordinal);
    }

    /// <summary>Such files came out of Cellwright 0.2.0 as well, and Excel refuses them.</summary>
    [Fact]
    public async Task ATableWithoutAHeaderLosesTheFilterAnEarlierVersionGaveIt()
    {
        const string Part = """<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A2:E4" headerRowCount="0" totalsRowShown="0">FILTER<tableColumns count="5"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Price"/><tableColumn id="4" name="Amount"/><tableColumn id="5" name="Note"/></tableColumns></table>""";
        Workbook broken = await LoadedFromExcelAsync(static archive =>
            Replace(archive, "xl/tables/table1.xml", static _ =>
                Part.Replace("FILTER", """<autoFilter ref="A2:E4"/>""", StringComparison.Ordinal)));
        Workbook sound = await LoadedFromExcelAsync(static archive =>
            Replace(archive, "xl/tables/table1.xml", static _ =>
                Part.Replace("FILTER", "", StringComparison.Ordinal)));

        string? repaired = await TablePartAsync(broken);

        Assert.Contains("headerRowCount=\"0\"", repaired, StringComparison.Ordinal);
        Assert.DoesNotContain("autoFilter", repaired, StringComparison.Ordinal);
        Assert.Equal(Part.Replace("FILTER", "", StringComparison.Ordinal), await TablePartAsync(sound));
    }

    private static void Put(Cell cell, object? content)
    {
        switch (content)
        {
            case null:
                cell.SetValue(CellValue.Blank);
                break;
            case double number:
                cell.SetValue(number);
                break;
            case string text when text.StartsWith('='):
                cell.SetFormula(text);
                break;
            case string text:
                cell.SetValue(text);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(content));
        }
    }
}
