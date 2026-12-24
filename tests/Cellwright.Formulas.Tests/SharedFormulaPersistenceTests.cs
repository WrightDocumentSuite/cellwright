using System.IO.Compression;
using System.Text;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Shared formulas are how Excel stores a filled-down column: the first cell holds the text and
/// the others only say which group they are in. Saving has to keep what they compute whether or
/// not anything ever calculated the workbook.
/// </summary>
public sealed class SharedFormulaPersistenceTests
{
    private const string SharedColumn =
        "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">A1*2</f><v>2</v></c></row>" +
        "<row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><f t=\"shared\" si=\"0\"/><v>4</v></c></row>" +
        "<row r=\"3\"><c r=\"A3\"><v>3</v></c><c r=\"B3\"><f t=\"shared\" si=\"0\"/><v>6</v></c></row>";

    /// <summary>The range encloses B2, which holds a plain value and belongs to no group.</summary>
    private const string SharedColumnWithAHole =
        "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><f t=\"shared\" ref=\"B1:B3\" si=\"0\">A1*2</f><v>2</v></c></row>" +
        "<row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"B2\"><v>99</v></c></row>" +
        "<row r=\"3\"><c r=\"A3\"><v>3</v></c><c r=\"B3\"><f t=\"shared\" si=\"0\"/><v>6</v></c></row>";

    private static async Task<MemoryStream> PackageWithRowsAsync(string rows)
    {
        Workbook workbook = Workbook.Create();
        workbook.Sheets.Add("S")["A1"] = 1;

        var saved = new MemoryStream();
        await workbook.SaveAsync(saved, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);

        using (var archive = new ZipArchive(saved, ZipArchiveMode.Update, leaveOpen: true))
        {
            ZipArchiveEntry sheetEntry = archive.Entries.Single(static e => e.FullName.Contains("worksheets/sheet", StringComparison.Ordinal));
            string xml;
            using (var reader = new StreamReader(sheetEntry.Open(), Encoding.UTF8))
                xml = await reader.ReadToEndAsync(TestContext.Current.CancellationToken);

            int start = xml.IndexOf("<sheetData", StringComparison.Ordinal);
            int end = xml.IndexOf("</sheetData>", StringComparison.Ordinal);
            string rewritten = string.Concat(xml.AsSpan(0, start), $"<sheetData>{rows}", xml.AsSpan(end));

            sheetEntry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(sheetEntry.FullName).Open(), new UTF8Encoding(false));
            await writer.WriteAsync(rewritten);
        }

        saved.Position = 0;
        return saved;
    }

    private static async Task<Workbook> LoadAsync(Stream stream)
    {
        stream.Position = 0;
        return await Workbook.LoadAsync(stream, new LoadOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
    }

    private static async Task<Workbook> SaveAndReloadAsync(Workbook workbook)
    {
        using var stream = new MemoryStream();
        await workbook.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        return await LoadAsync(stream);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task OverwritingAMemberSurvivesCalculationAndSave(bool calculateFirst)
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumn);
        Workbook book = await LoadAsync(package);
        book.Sheets[0]["B2"] = 999;
        if (calculateFirst)
            book.Calculate();

        Workbook saved = await SaveAndReloadAsync(book);
        saved.Calculate();
        Worksheet sheet = saved.Sheets[0];
        Assert.Null(sheet.Cell("B2").Formula);
        Assert.Equal(999, sheet["B2"].GetNumber());
        Assert.Equal("A3*2", sheet.Cell("B3").Formula);
    }

    /// <summary>
    /// A filled formula is written out for every cell it was filled into, whatever it is made of:
    /// a list of areas keeps its brackets, and what is bracketed only by habit loses them.
    /// </summary>
    [Theory]
    [InlineData("SUM((A1,A2))", "SUM((A3,A4))", 3)]
    [InlineData("SUM((A1,A2,A1:A3),1)", "SUM((A3,A4,A3:A5),1)", 7)]
    [InlineData("SUM((A1:A2,A3) A1:A1)+1", "SUM((A3:A4,A5) A3:A3)+1", 4)]
    [InlineData("SUM(A1:(A2) A1)", "SUM(A3:A4 A3)", 3)]
    [InlineData("INDEX((A1,$A$2),1,1,2)*2", "INDEX((A3,$A$2),1,1,2)*2", 4)]
    [InlineData("-A1^2%", "-A3^2%", 0)]
    [InlineData("LET(x,(A1,$A$1),SUM(x))", "LET(x,(A3,$A$1),SUM(x))", 4)]
    public async Task AFilledFormulaComesOutInEveryCell(string first, string last, double expected)
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumn.Replace("A1*2", first, StringComparison.Ordinal));
        Workbook book = await LoadAsync(package);
        book.Calculate();

        Worksheet sheet = book.Sheets[0];
        Assert.Equal(first, sheet.Cell("B1").Formula);
        Assert.Equal(last, sheet.Cell("B3").Formula);
        if (expected != 0)
            Assert.Equal(expected, sheet["B3"].GetNumber());

        Workbook saved = await SaveAndReloadAsync(book);
        saved.Calculate();
        Assert.Equal(last, saved.Sheets[0].Cell("B3").Formula);
        Assert.Equal(sheet["B3"], saved.Sheets[0]["B3"]);
    }

    [Fact]
    public async Task ClearingAMemberAndChangingItsMasterDoNotRecreateTheMember()
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumn);
        Workbook book = await LoadAsync(package);
        book.Sheets[0].Cell("B1").SetFormula("42");
        book.Sheets[0].Cell("B2").Clear();
        book.Calculate();
        Assert.True(book.Sheets[0]["B2"].IsBlank);
        Assert.Equal(42, book.Sheets[0]["B1"].GetNumber());
        Assert.Equal(6, book.Sheets[0]["B3"].GetNumber());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ShiftingBeforeFirstCalculationKeepsMemberFormulas(bool rows)
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumn);
        Workbook book = await LoadAsync(package);
        if (rows)
            book.Sheets[0].InsertRows(1);
        else
            book.Sheets[0].InsertColumns(1);

        Workbook saved = await SaveAndReloadAsync(book);
        saved.Sheets[0][rows ? "A3" : "B2"] = 50;
        saved.Calculate();
        Assert.Equal(100, saved.Sheets[0][rows ? "B3" : "C2"].GetNumber());
    }

    [Fact]
    public async Task SavingWithoutCalculatingKeepsTheFormulasOfMembers()
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumn);

        Workbook reloaded = await SaveAndReloadAsync(await LoadAsync(package));
        Worksheet sheet = reloaded.Sheets["S"];

        Assert.Equal("A1*2", sheet.Cell("B1").Formula);
        Assert.Equal("A2*2", sheet.Cell("B2").Formula);
        Assert.Equal("A3*2", sheet.Cell("B3").Formula);
        Assert.Equal(4.0, sheet["B2"].GetNumber());
    }

    [Fact]
    public async Task FormulasKeptBySavingStillCalculate()
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumn);
        Workbook reloaded = await SaveAndReloadAsync(await LoadAsync(package));
        Worksheet sheet = reloaded.Sheets["S"];

        sheet["A3"] = 10;
        reloaded.Calculate();

        Assert.Equal(20.0, sheet["B3"].GetNumber());
    }

    [Fact]
    public async Task SavingTwiceWithoutCalculatingChangesNothing()
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumn);
        Workbook loaded = await LoadAsync(package);

        Workbook once = await SaveAndReloadAsync(loaded);
        Workbook twice = await SaveAndReloadAsync(once);

        Assert.Equal("A3*2", twice.Sheets["S"].Cell("B3").Formula);
    }

    [Fact]
    public async Task SavingLeavesAPlainValueInsideTheRangeAlone()
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumnWithAHole);

        Workbook reloaded = await SaveAndReloadAsync(await LoadAsync(package));
        Worksheet sheet = reloaded.Sheets["S"];

        Assert.Null(sheet.Cell("B2").Formula);
        Assert.Equal(99.0, sheet["B2"].GetNumber());
        Assert.Equal("A3*2", sheet.Cell("B3").Formula);
    }

    [Fact]
    public async Task CalculatingLeavesAPlainValueInsideTheRangeAlone()
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumnWithAHole);
        Workbook loaded = await LoadAsync(package);

        loaded.Calculate();
        Worksheet sheet = loaded.Sheets["S"];

        Assert.Null(sheet.Cell("B2").Formula);
        Assert.Equal(99.0, sheet["B2"].GetNumber());
        Assert.Equal(6.0, sheet["B3"].GetNumber());
    }

    [Fact]
    public async Task CopyingASheetBeforeSavingKeepsMembers()
    {
        using MemoryStream package = await PackageWithRowsAsync(SharedColumn);
        Workbook loaded = await LoadAsync(package);

        loaded.Sheets.Copy("S", "Copy");
        Workbook reloaded = await SaveAndReloadAsync(loaded);

        Assert.Equal("A3*2", reloaded.Sheets["Copy"].Cell("B3").Formula);
    }
}
