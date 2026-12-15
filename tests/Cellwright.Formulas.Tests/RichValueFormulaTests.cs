using Cellwright.Tests.Shared;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Calculation over rich values: the errors a formula can produce that the file format cannot
/// spell, formulas that are dynamic arrays without spilling, and the fields of a data type.
/// </summary>
public sealed class RichValueFormulaTests
{
    // Dynamic arrays that occupy one cell ----------------------------------------------------------

    [Fact]
    public async Task ABlockedSpillIsSavedAsADynamicArrayHoldingARichError()
    {
        Workbook book = Numbers(out Worksheet sheet);
        sheet["C2"] = "in the way";
        sheet.Cell("C1").SetFormula("A1:A3*2");
        book.Calculate();
        Assert.Equal(ExcelError.Spill, sheet["C1"].GetError());

        using MemoryStream saved = await SaveAsync(book);
        string cells = RichDataFixture.ReadPart(saved, "sheet1.xml");

        // As Excel writes it. Spelled #SPILL!, or without the array mark, Excel either refuses
        // the file or reads the formula as one from before dynamic arrays and shows 2.
        Assert.Contains(
            "<c r=\"C1\" cm=\"1\" vm=\"1\" t=\"e\"><f t=\"array\" ref=\"C1\">A1:A3*2</f><v>#VALUE!</v></c>",
            cells, StringComparison.Ordinal);

        Workbook loaded = await LoadAsync(saved);
        Worksheet reloaded = loaded.Sheets[0];
        Assert.Equal(ExcelError.Spill, reloaded["C1"].GetError());

        // Still a dynamic array: with the obstruction gone it spills.
        reloaded.Cell("C2").Clear();
        loaded.Calculate();
        Assert.Equal(2.0, reloaded["C1"].GetNumber());
        Assert.Equal(6.0, reloaded["C3"].GetNumber());
        Assert.Equal(RangeRef.Parse("C1:C3"), reloaded.Cell("C1").SpillRange);
    }

    [Theory]
    // An array function with nothing to return, and the same behind a function taking one value.
    [InlineData("FILTER(A1:A3,A1:A3>5)", true)]
    [InlineData("IFERROR(FILTER(A1:A3,A1:A3>5),\"none\")", true)]
    // One value, but from an array function or from an operator applied to a whole range.
    [InlineData("SEQUENCE(1)", true)]
    [InlineData("SUM(A1:A3*2)", true)]
    [InlineData("AND(A1:A3>0)", true)]
    [InlineData("INDIRECT(\"A1\")", true)]
    // Ordinary formulas, whatever ranges they are given.
    [InlineData("SUM(A1:A3)", false)]
    [InlineData("SUMPRODUCT((A1:A3>1)*A1:A3)", false)]
    [InlineData("SUM(FILTER(A1:A3,A1:A3>1))", false)]
    [InlineData("VLOOKUP(2,A1:A3,1,0)", false)]
    [InlineData("A1+1", false)]
    public async Task AFormulaThatDoesNotSpillIsStillMarkedForWhatItIs(string formula, bool dynamic)
    {
        Workbook book = Numbers(out Worksheet sheet);
        sheet.Cell("E1").SetFormula(formula);
        book.Calculate();

        using MemoryStream saved = await SaveAsync(book);
        string cells = RichDataFixture.ReadPart(saved, "sheet1.xml");
        int start = cells.IndexOf("<c r=\"E1\"", StringComparison.Ordinal);
        string cell = cells[start..cells.IndexOf("</c>", start, StringComparison.Ordinal)];

        Assert.Equal(dynamic, cell.Contains("<f t=\"array\" ref=\"E1\">", StringComparison.Ordinal));
        Assert.Equal(dynamic, cell.Contains(" cm=\"1\"", StringComparison.Ordinal));
    }

    [Fact]
    public async Task TextAnArraySpilledIsStoredAsAFormulaResult()
    {
        Workbook book = Numbers(out Worksheet sheet);
        sheet.Cell("C1").SetFormula("A1:A3&\"x\"");
        book.Calculate();

        using MemoryStream saved = await SaveAsync(book);
        string cells = RichDataFixture.ReadPart(saved, "sheet1.xml");

        // As a shared string a spilled cell shows #VALUE! in Excel until it recalculates.
        Assert.Contains("<c r=\"C2\" t=\"str\"><v>2x</v></c>", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"C3\" t=\"str\"><v>3x</v></c>", cells, StringComparison.Ordinal);
    }

    [Fact]
    public async Task AWorkbookThatArrivedWithMetadataStillGetsItsNewSpillsMarked()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        Worksheet sheet = book.Sheets[0];
        sheet["H1"] = 1;
        sheet["H2"] = 2;
        sheet.Cell("J1").SetFormula("H1:H2*10");
        var warnings = new List<WorkbookWarning>();
        book.Calculate();

        var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true, OnWarning = warnings.Add }, TestContext.Current.CancellationToken);
        string cells = RichDataFixture.ReadPart(stream, "sheet1.xml");

        // The part the file brought already has a record for dynamic arrays; the new anchor uses it.
        Assert.Contains("<c r=\"J1\" cm=\"1\"><f t=\"array\" ref=\"J1:J2\">H1:H2*10</f>", cells, StringComparison.Ordinal);
        Assert.DoesNotContain(warnings, w => w.Code == "DynamicArrayAsLegacy");
    }

    // Fields of a data type ----------------------------------------------------------------------

    [Fact]
    public async Task FieldValueReadsWhatTheWorkbookWasSavedWith()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        Worksheet sheet = book.Sheets[0];
        sheet.Cell("A3").SetFormula("FIELDVALUE(A1,\"Name\")");
        sheet.Cell("A4").SetFormula("_FV(A1,\"Population\")*2");
        sheet.Cell("A5").SetFormula("_FV(A1,\"founded\")");
        sheet.Cell("A6").SetFormula("_FV(A1,\"Landlocked\")");
        sheet.Cell("A7").SetFormula("_FV(A1,\"Area\")");
        sheet.Cell("A8").SetFormula("ARRAYTOTEXT(_FV(A1,\"Language(s)\",TRUE))");
        sheet.Cell("A9").SetFormula("_FV(A1,\"Language(s)\",TRUE)");
        book.Calculate();

        Assert.Equal("Ruritania", sheet["A3"].GetText());
        Assert.Equal(500000.0, sheet["A4"].GetNumber());
        Assert.Equal(1234.0, sheet["A5"].GetNumber());
        Assert.True(sheet["A6"].GetBoolean());
        Assert.Equal(ExcelError.Field, sheet["A7"].GetError());
        Assert.Equal("German, Ruritanian", sheet["A8"].GetText());
        Assert.Equal("German", sheet["A9"].GetText());
        Assert.Equal("Ruritanian", sheet["A10"].GetText());
        Assert.Equal(RangeRef.Parse("A9:A10"), sheet.Cell("A9").SpillRange);
    }

    [Fact]
    public async Task AFieldThatIsItselfRichKeepsWhatItIs()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        Worksheet sheet = book.Sheets[0];
        sheet.Cell("A3").SetFormula("_FV(A1,\"Capital\")");
        sheet.Cell("A4").SetFormula("A1");
        sheet.Cell("A5").SetFormula("_FV(A4,\"Name\")");
        sheet.Cell("A6").SetFormula("_FV(_FV(A1,\"Capital\"),\"Name\")");
        book.Calculate();

        // A data type is #VALUE! to anything that computes with it, and itself to the cell.
        Assert.Equal(ExcelError.Value, sheet["A3"].GetError());
        Assert.Equal("Strelsau", sheet.Cell("A3").RichValue!.Text);

        // A plain reference shows the data type too, and its fields can be asked there.
        Assert.Equal("Ruritania", sheet.Cell("A4").RichValue!.Text);
        Assert.Equal("Ruritania", sheet["A5"].GetText());

        // The capital is a data type nobody loaded the record of: it has no fields to give.
        Assert.Equal(ExcelError.Field, sheet["A6"].GetError());

        // The formula the file came with computes what the file cached, and keeps its format.
        Assert.Equal(250000.0, sheet["D1"].GetNumber());
        Assert.Equal(RichValueKind.FormattedNumber, sheet.Cell("D1").RichValue!.Kind);

        using MemoryStream saved = await SaveAsync(book);
        string cells = RichDataFixture.ReadPart(saved, "sheet1.xml");
        Assert.Contains("<c r=\"D1\" cm=\"1\" vm=\"2\"><f t=\"array\" ref=\"D1\">_FV(A1,\"Population\")</f><v>250000</v></c>", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"A4\" vm=\"1\" t=\"e\"><f>A1</f><v>#VALUE!</v></c>", cells, StringComparison.Ordinal);
    }

    [Theory]
    // Checked in Excel: asking anything but a data type for a field is #FIELD!.
    [InlineData("FIELDVALUE(5,\"Name\")")]
    [InlineData("FIELDVALUE(\"Ruritania\",\"Name\")")]
    [InlineData("FIELDVALUE(E1,\"Name\")")]
    [InlineData("FIELDVALUE(C1,\"Name\")")]
    [InlineData("FIELDVALUE(B1,\"Name\")")]
    public async Task OnlyADataTypeHasFields(string formula)
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);

        Assert.Equal(ExcelError.Field, book.Sheets[0].Evaluate(formula, "H5").GetError());
    }

    [Fact]
    public async Task AResultThatStopsBeingRichLetsGoOfTheRichValue()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        Worksheet sheet = book.Sheets[0];
        sheet.Cell("A3").SetFormula("_FV(A1,\"Capital\")");
        book.Calculate();
        Assert.NotNull(sheet.Cell("A3").RichValue);

        // The source is no longer a data type, so the formula has nothing rich to show.
        sheet["A1"] = "Ruritania";
        book.Calculate();

        Assert.Equal(ExcelError.Field, sheet["A3"].GetError());
        Assert.Null(sheet.Cell("A3").RichValue);
        Assert.Null(sheet.Cell("A1").RichValue);
    }

    // Errors as values -----------------------------------------------------------------------------

    [Theory]
    // Checked in Excel: a lookup for an error answers with that error.
    [InlineData("XLOOKUP(C1,A1:A3,A1:A3)", ExcelError.Spill)]
    [InlineData("XLOOKUP(NA(),A1:A3,A1:A3)", ExcelError.NotAvailable)]
    [InlineData("XLOOKUP(C1,A1:A3,A1:A3,\"none\")", ExcelError.Spill)]
    [InlineData("MATCH(C1,A1:A3,0)", ExcelError.Spill)]
    [InlineData("XMATCH(1/0,A1:A3)", ExcelError.DivisionByZero)]
    [InlineData("VLOOKUP(C1,A1:B3,2,0)", ExcelError.Spill)]
    [InlineData("HLOOKUP(C1,A1:B3,2,0)", ExcelError.Spill)]
    public void ALookupForAnErrorAnswersWithTheError(string formula, ExcelError expected)
    {
        Workbook book = Numbers(out Worksheet sheet);
        sheet["C2"] = "in the way";
        sheet.Cell("C1").SetFormula("A1:A3*2");
        sheet.Cell("G1").SetFormula(formula);
        book.Calculate();

        Assert.Equal(expected, sheet["G1"].GetError());
    }

    [Theory]
    // Checked in Excel.
    [InlineData(ExcelError.Null, 1)]
    [InlineData(ExcelError.NotAvailable, 7)]
    [InlineData(ExcelError.GettingData, 8)]
    [InlineData(ExcelError.Spill, 9)]
    [InlineData(ExcelError.Connect, 10)]
    [InlineData(ExcelError.Blocked, 11)]
    [InlineData(ExcelError.Unknown, 12)]
    [InlineData(ExcelError.Field, 13)]
    [InlineData(ExcelError.Calc, 14)]
    public void ErrorTypeNumbersTheNewerErrorsToo(ExcelError error, int expected)
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = CellValue.Error(error);

        Assert.Equal(expected, sheet.Evaluate("ERROR.TYPE(A1)", "B1").GetNumber());
    }

    // Helpers --------------------------------------------------------------------------------------

    private static Workbook Numbers(out Worksheet sheet)
    {
        var book = Workbook.Create();
        sheet = book.Sheets.Add("S");
        sheet["A1"] = 1;
        sheet["A2"] = 2;
        sheet["A3"] = 3;
        sheet["B1"] = 10;
        sheet["B2"] = 20;
        sheet["B3"] = 30;
        return book;
    }

    private static async Task<Workbook> LoadAsync(MemoryStream source)
    {
        source.Position = 0;
        return await Workbook.LoadAsync(source, new LoadOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
    }

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;
        return stream;
    }
}
