using System.IO.Compression;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// What the answers of Excel in <see cref="ExcelNewestFunctionTests"/> do not show of the newest
/// functions: how they behave in a workbook that is edited, saved, read again and stopped.
/// </summary>
public sealed class NewestFunctionTests
{
    [Fact]
    public void ATableByGroupFollowsItsData()
    {
        Workbook book = Sales(out Worksheet sheet);
        sheet.Cell("H1").SetFormula("GROUPBY(A1:A4,C1:C4,SUM)");
        book.Calculate();
        Assert.Equal("H1:I3", sheet.Cell("H1").SpillRange.ToString());
        Assert.Equal(40, sheet["I1"].GetNumber());

        sheet["A2"] = "west";
        book.Calculate();
        Assert.Equal("H1:I4", sheet.Cell("H1").SpillRange.ToString());
        Assert.Equal("west", sheet["H3"].GetText());
        Assert.Equal(20, sheet["I3"].GetNumber());

        sheet["C1"] = 11;
        book.Calculate();
        Assert.Equal(101, sheet["I4"].GetNumber());
    }

    [Theory]
    [InlineData("GROUPBY(A:A,C:C,SUM)", "GROUPBY(A1:.A99,C1:.C99,SUM)")]
    [InlineData("PIVOTBY(A:A,B:B,C:C,SUM)", "PIVOTBY(TRIMRANGE(A:A),TRIMRANGE(B:B),TRIMRANGE(C:C),SUM)")]
    public void WholeColumnsHaveOneMoreGroupForTheirBlankRest(string whole, string trimmed)
    {
        Workbook book = Sales(out Worksheet sheet);
        sheet.Cell("H1").SetFormula(whole);
        sheet.Cell("R1").SetFormula(trimmed);
        book.Calculate();

        RangeRef all = sheet.Cell("H1").SpillRange!.Value;
        RangeRef used = sheet.Cell("R1").SpillRange!.Value;
        Assert.Equal(used.RowCount + 1, all.RowCount);
        Assert.Equal(
            sheet[used.End.Row, used.End.Column].GetNumber(),
            sheet[all.End.Row, all.End.Column].GetNumber());
    }

    [Fact]
    public async Task AFunctionPassedByNameIsMarkedInTheFile()
    {
        Workbook book = Sales(out Worksheet sheet);
        sheet.Cell("H1").SetFormula("LET(f,MAX,f(C1:C4))");
        sheet.Cell("H2").SetFormula("SUM(BYROW(B1:C4,SUM))");
        sheet.Cell("H3").SetFormula("SUM(C1:.C99)");
        book.Names.Add("Totals", "BYROW(S!$B$1:$C$4,SUM)");
        book.Calculate();

        using MemoryStream file = await SaveAsync(book);
        string cells = ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("_xlfn.LET(_xlpm.f,_xleta.MAX,_xlpm.f(C1:C4))", cells, StringComparison.Ordinal);
        Assert.Contains("SUM(_xlfn.BYROW(B1:C4,_xleta.SUM))", cells, StringComparison.Ordinal);
        Assert.Contains("SUM(_xlfn._TRO_TRAILING(C1:C99))", cells, StringComparison.Ordinal);
        Assert.Contains("_xlfn.BYROW(S!$B$1:$C$4,_xleta.SUM)", ReadPart(file, "xl/workbook.xml"), StringComparison.Ordinal);

        Workbook again = await Workbook.LoadAsync(file, cancellationToken: TestContext.Current.CancellationToken);
        Assert.Equal("LET(f,MAX,f(C1:C4))", again.Sheets["S"].Cell("H1").Formula);
        Assert.Equal("SUM(BYROW(B1:C4,SUM))", again.Sheets["S"].Cell("H2").Formula);
        Assert.Equal("SUM(C1:.C99)", again.Sheets["S"].Cell("H3").Formula);
        Assert.Equal("BYROW(S!$B$1:$C$4,SUM)", Assert.Single(again.Names).RefersTo);
        again.Calculate(new CalculateOptions { Force = true });
        Assert.Equal(40, again.Sheets["S"]["H1"].GetNumber());
        Assert.Equal(100, again.Sheets["S"]["H3"].GetNumber());
    }

    /// <summary>A name of the workbook comes first, and the file must not turn it into a function.</summary>
    [Fact]
    public async Task ANameLikeAFunctionStaysAName()
    {
        Workbook book = Sales(out Worksheet sheet);
        book.Names.Add("Max", "7");
        sheet.Cell("H1").SetFormula("LET(f,Max,f)");
        sheet.Cell("H2").SetFormula("LET(f,_xleta.MAX,f(C1:C4))");
        book.Calculate();
        Assert.Equal(7, sheet["H1"].GetNumber());
        Assert.Equal(40, sheet["H2"].GetNumber());

        using MemoryStream file = await SaveAsync(book);
        string cells = ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("_xlfn.LET(_xlpm.f,Max,_xlpm.f)", cells, StringComparison.Ordinal);
        Workbook again = await Workbook.LoadAsync(file, cancellationToken: TestContext.Current.CancellationToken);
        Assert.Equal("LET(f,Max,f)", again.Sheets["S"].Cell("H1").Formula);
        Assert.Equal("LET(f,_xleta.MAX,f(C1:C4))", again.Sheets["S"].Cell("H2").Formula);
    }

    [Theory]
    [InlineData("SUM(A2:.C9)", "SUM(A3:.C10)", "SUM(A2:.D9)")]
    [InlineData("SUM($A$2.:.$C$9)", "SUM($A$3.:.$C$10)", "SUM($A$2.:.$D$9)")]
    [InlineData("SUM(A:.C)", "SUM(A:.C)", "SUM(A:.D)")]
    [InlineData("SUM(S!A2.:C9)", "SUM(S!A3.:C10)", "SUM(S!A2.:D9)")]
    public void ATrimmedRangeMovesWithTheSheet(string formula, string afterARow, string afterAColumn)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("H20").SetFormula(formula);
        sheet.InsertRows(1);
        Assert.Equal(afterARow, sheet.Cell("H21").Formula);

        sheet.Cell("H21").SetFormula(formula);
        sheet.InsertColumns(2);
        Assert.Equal(afterAColumn, sheet.Cell("I21").Formula);
    }

    /// <summary>A trimmed range is computed anew when something is written beyond its last value.</summary>
    [Fact]
    public void ATrimmedRangeGrowsWithItsData()
    {
        Workbook book = Sales(out Worksheet sheet);
        sheet.Cell("H1").SetFormula("ROWS(C:.C)");
        sheet.Cell("H2").SetFormula("ROWS(C1:.C99)");
        book.Calculate();
        Assert.Equal(4, sheet["H1"].GetNumber());

        sheet["C9"] = 1;
        book.Calculate();
        Assert.Equal(9, sheet["H1"].GetNumber());
        Assert.Equal(9, sheet["H2"].GetNumber());
    }

    /// <summary>
    /// The pattern stays below the limit of steps in every place of a long text, which would take
    /// minutes. It is what someone could put into a workbook on purpose.
    /// </summary>
    [Fact]
    public void ASlowPatternCanBeStopped()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = new string('a', 30_000);
        sheet.Cell("B1").SetFormula("REGEXTEST(A1,\"(?:a|a){18}[bc]\")");

        using var stop = new CancellationTokenSource(TimeSpan.FromMilliseconds(200));
        Assert.ThrowsAny<OperationCanceledException>(() => book.Calculate(new CalculateOptions { CancellationToken = stop.Token }));
    }

    private static Workbook Sales(out Worksheet sheet)
    {
        Workbook book = Workbook.Create();
        sheet = book.Sheets.Add("S");
        (string Region, int Year, int Amount)[] rows = [("east", 2020, 10), ("north", 2020, 20), ("east", 2021, 30), ("north", 2021, 40)];
        for (int row = 0; row < rows.Length; row++)
        {
            sheet[row + 1, 1] = rows[row].Region;
            sheet[row + 1, 2] = rows[row].Year;
            sheet[row + 1, 3] = rows[row].Amount;
        }

        return book;
    }

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        var file = new MemoryStream();
        await book.SaveAsync(file, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        file.Position = 0;
        return file;
    }

    private static string ReadPart(MemoryStream file, string name)
    {
        file.Position = 0;
        using var archive = new ZipArchive(file, ZipArchiveMode.Read, leaveOpen: true);
        using var reader = new StreamReader(archive.GetEntry(name)!.Open());
        string text = reader.ReadToEnd();
        file.Position = 0;
        return text;
    }
}
