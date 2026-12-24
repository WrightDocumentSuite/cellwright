using System.IO.Compression;
using System.Text;
using Cellwright.Formulas;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Dynamic arrays through the file: a spilled formula is written as an array formula with the
/// metadata that says it is dynamic, and comes back a spill rather than a CSE relic.
/// </summary>
public sealed class SpillRoundTripTests
{
    private static async Task<Workbook> RoundTripAsync(Workbook book)
    {
        using var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;
        return await Workbook.LoadAsync(
            stream, new LoadOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
    }

    /// <summary>
    /// A dynamic array formula that comes to a range shows the whole range, whichever
    /// function handed it over. The formula is written into a file Excel would recognise as
    /// dynamic, because that is the only way a workbook can say so.
    /// </summary>
    [Theory]
    [InlineData("INDEX(A1:C3,0,2)", "E1:E3", 10.0, 30.0)]
    [InlineData("INDEX(A1:C3,2,0)", "E1:G1", 2.0, 200.0)]
    [InlineData("OFFSET(A1,1,1,2,2)", "E1:F2", 20.0, 300.0)]
    public async Task AnImportedDynamicFormulaReturningARangeSpillsIt(
        string formula, string expectedSpill, double first, double last)
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        for (int row = 1; row <= 3; row++)
        {
            sheet[row, 1] = row;
            sheet[row, 2] = row * 10;
            sheet[row, 3] = row * 100;
        }

        // Any spilling formula gets the dynamic-array marking; its text is then swapped.
        sheet.Cell("E1").SetFormula("SEQUENCE(2)");
        book.Calculate();

        using var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            ZipArchiveEntry entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                xml = await reader.ReadToEndAsync(TestContext.Current.CancellationToken);
            Assert.Contains("_xlfn.SEQUENCE(2)", xml, StringComparison.Ordinal);
            xml = xml.Replace("_xlfn.SEQUENCE(2)", formula.Replace("\"", "&quot;", StringComparison.Ordinal), StringComparison.Ordinal);

            using Stream target = entry.Open();
            target.SetLength(0);
            await target.WriteAsync(Encoding.UTF8.GetBytes(xml), TestContext.Current.CancellationToken);
        }

        stream.Position = 0;
        Workbook loaded = await Workbook.LoadAsync(
            stream, new LoadOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        loaded.Calculate(new CalculateOptions { Force = true });

        Worksheet result = loaded.Sheets[0];
        RangeRef spill = RangeRef.Parse(expectedSpill);
        Assert.Equal(spill, result.Cell("E1").SpillRange);
        Assert.Equal(first, result["E1"].GetNumber());
        Assert.Equal(last, result[spill.End.Row, spill.End.Column].GetNumber());
    }

    private static async Task<string> PartOfAsync(Workbook book, string suffix)
    {
        using var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;

        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            if (!entry.FullName.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
                continue;

            using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
            return await reader.ReadToEndAsync(TestContext.Current.CancellationToken);
        }

        return string.Empty;
    }

    [Fact]
    public async Task OrdinaryFileFormulas_IntersectReferencesBeforeApplyingOperators()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A1"] = 1;
        sheet["A2"] = 2;
        sheet["A3"] = 3;
        sheet["B1"] = "word";
        sheet["B2"] = 4;
        sheet.Cell("D2").SetFormula("A1:A3*10");
        sheet.Cell("D3").SetFormula("-A1:A3");
        sheet.Cell("D5").SetFormula("A1:A3+1");
        sheet.Cell("D6").SetFormula("A1:B3>0");
        sheet.Cell("B5").SetFormula("+A1:B1");
        sheet.Cell("B6").SetFormula("A1:B1&\"!\"");
        sheet.Cell("B7").SetFormula("A2:B2>=A1:B1");
        sheet.Cell("E2").SetFormula("SUM(A1:A3*10)");
        sheet.Cell("E3").SetFormula("SUMPRODUCT((A1:A3>1)*A1:A3)");
        sheet.Cell("E4").SetFormula("SUM(A1:A3)");

        // Without a prior calculation these are ordinary <f> cells, with no array metadata.
        Workbook loaded = await RoundTripAsync(book);
        Worksheet s = loaded.Sheets[0];
        loaded.Calculate();
        Assert.Equal(20, s["D2"].GetNumber());
        Assert.Equal(-3, s["D3"].GetNumber());
        Assert.Equal(ExcelError.Value, s["D5"].GetError());
        Assert.Equal(ExcelError.Value, s["D6"].GetError());
        Assert.Equal("word", s["B5"].GetText());
        Assert.Equal("word!", s["B6"].GetText());
        Assert.False(s["B7"].GetBoolean());
        Assert.Equal(20, s["E2"].GetNumber());
        Assert.Equal(5, s["E3"].GetNumber());
        Assert.Equal(6, s["E4"].GetNumber());
        Assert.Null(s.Cell("D2").SpillRange);
        s["A2"] = 5;
        loaded.Calculate();
        Assert.Equal(50, s["D2"].GetNumber());
    }

    [Fact]
    public async Task TheSameExpression_CanBeScalarOrDynamicOnOneSheet()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A1"] = 2;
        sheet["A2"] = 3;
        sheet.Cell("C1").SetFormula("A1:A2*2");
        book.Calculate();
        Assert.Equal(6, sheet["C2"].GetNumber());
        sheet.Cell("E1").SetFormula("A1:A2*2");

        Workbook loaded = await RoundTripAsync(book);
        Worksheet s = loaded.Sheets[0];
        loaded.Calculate();
        Assert.Equal(6, s["C2"].GetNumber());
        Assert.Equal(4, s["E1"].GetNumber());
        Assert.True(s["E2"].IsBlank);
        s.Cell("E1").SetFormula("A1:A2*2");
        loaded.Calculate();
        Assert.Equal(6, s["E2"].GetNumber());
        Assert.True(s.Cell("E2").IsSpilled);
    }

    [Fact]
    public async Task OrdinaryName_UsesFirstArrayElement_AndCseMasterReadsTopLeft()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        book.Names.Add("GridValues", "{1,2,3;4,5,6}");
        sheet.Cell("D2").SetFormula("GridValues");
        sheet.Cell("D3").SetFormula("D2");
        sheet["A1"] = 12;
        sheet.Cell("H8").SetFormula("A1:B2");
        sheet.ArrayFormulas[CellRef.Parse("H8")] = RangeRef.Parse("H8:I9");

        Workbook loaded = await RoundTripAsync(book);
        loaded.Calculate();
        Worksheet s = loaded.Sheets[0];
        Assert.Equal(1, s["D2"].GetNumber());
        Assert.Equal(1, s["D3"].GetNumber());
        Assert.True(s["E2"].IsBlank);
        Assert.Equal(12, s["H8"].GetNumber());
        Assert.Null(s.Cell("H8").SpillRange);
    }

    [Fact]
    public async Task BlockedDynamicFormula_KeepsItsModeAcrossSheetCopyAndRowInsertion()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A1"] = 2;
        sheet["A2"] = 3;
        sheet.Cell("B1").SetFormula("A1:A2*2");
        Workbook loaded = await RoundTripAsync(book);
        Worksheet original = loaded.Sheets[0];
        original.Cell("C1").SetFormula("A1:A2*2");
        original["C2"] = 100;
        loaded.Calculate();
        Assert.Equal(ExcelError.Spill, original["C1"].GetError());

        Worksheet copy = loaded.Sheets.Copy(original, "Copy");
        copy.InsertRows(1);
        copy["C3"] = CellValue.Blank;
        loaded.Calculate();
        Assert.Equal(4, copy["B2"].GetNumber());
        Assert.True(copy["B3"].IsBlank);
        Assert.Equal(6, copy["C3"].GetNumber());
        Assert.Equal(100, original["C2"].GetNumber());
    }

    /// <summary>
    /// The same text means one value of its row in a file that does not mark it, and the whole
    /// range when it is entered. A file keeps the two apart once the formula has been calculated.
    /// </summary>
    [Fact]
    public async Task ABareRangeIsOneValueInAnUnmarkedFileAndSpillsWhenEntered()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A1"] = 2;
        sheet["A2"] = 3;
        sheet.Cell("B2").SetFormula("A1:A2");

        Workbook unmarked = await RoundTripAsync(book);
        Worksheet s = unmarked.Sheets[0];
        s.Cell("C2").SetFormula("A1:A2");
        s.Cell("D2").SetFormula("@A1:A2");
        unmarked.Calculate();
        Assert.Equal(3, s["B2"].GetNumber());
        Assert.True(s["B3"].IsBlank);
        Assert.Equal(2, s["C2"].GetNumber());
        Assert.Equal(3, s["C3"].GetNumber());
        Assert.Equal(3, s["D2"].GetNumber());
        Assert.True(s["D3"].IsBlank);

        Workbook again = await RoundTripAsync(unmarked);
        again.Calculate(new CalculateOptions { Force = true });
        Assert.Null(again.Sheets[0].Cell("B2").SpillRange);
        Assert.Equal(RangeRef.Parse("C2:C3"), again.Sheets[0].Cell("C2").SpillRange);
        Assert.Null(again.Sheets[0].Cell("D2").SpillRange);
    }

    [Fact]
    public async Task DynamicRangeReference_RepopulatesItsRectangleAfterReload()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A2"] = 4;
        sheet["B1"] = "value";
        sheet.Cell("F4").SetFormula("A1:B2");
        // The metadata explicitly identifies this range expression as a dynamic array.
        sheet.SpillTable[CellRef.Parse("F4")] = RangeRef.Parse("F4:G5");
        Workbook loaded = await RoundTripAsync(book);
        Worksheet s = loaded.Sheets[0];
        s["A2"] = 6;
        loaded.Calculate();
        Assert.Equal(0, s["F4"].GetNumber());
        Assert.Equal("value", s["G4"].GetText());
        Assert.Equal(6, s["F5"].GetNumber());
        Assert.Equal(0, s["G5"].GetNumber());
        Assert.Equal(RangeRef.Parse("F4:G5"), s.Cell("F4").SpillRange);
    }

    [Fact]
    public async Task Intersection_AppliesBeforeCriteriaMatchingAndCurrencyConversion()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.Cell("A1").SetFormula("1/0");
        sheet.Cell("A2").SetFormula("1+\"x\"");
        sheet["B1"] = 10;
        sheet["B2"] = 20;
        sheet.Cell("C2").SetFormula("DOLLAR(1)");
        sheet.Cell("E2").SetFormula("DOLLAR(C1:C3)");
        sheet.Cell("E3").SetFormula("SUMIF(A1:A2,B1:C1,B1)");
        sheet.Cell("E4").SetFormula("COUNTIF(A1:A2,1/0)");
        sheet.Cell("E5").SetFormula("SUMIF(A1:A2,1/0,B1)");
        sheet.Cell("E6").SetFormula("DOLLAR(DOLLAR(-1234.5))");

        Workbook loaded = await RoundTripAsync(book);
        Worksheet s = loaded.Sheets[0];
        loaded.Calculate();
        Assert.Equal("$1.00", s["E2"].GetText());
        Assert.Equal(20, s["E3"].GetNumber());
        Assert.Equal(1, s["E4"].GetNumber());
        Assert.Equal(10, s["E5"].GetNumber());
        Assert.Equal("($1,234.50)", s["E6"].GetText());
        s["B2"] = 30;
        loaded.Calculate();
        Assert.Equal(30, s["E3"].GetNumber());
    }

    [Fact]
    public async Task ASpillIsWrittenAsADynamicArrayFormula()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.Cell("A1").SetFormula("SEQUENCE(3)");
        book.Calculate();

        string sheetXml = await PartOfAsync(book, "sheet1.xml");
        string metadata = await PartOfAsync(book, "metadata.xml");

        Assert.Contains("t=\"array\"", sheetXml, StringComparison.Ordinal);
        Assert.Contains("ref=\"A1:A3\"", sheetXml, StringComparison.Ordinal);
        Assert.Contains("cm=\"1\"", sheetXml, StringComparison.Ordinal);
        Assert.Contains("XLDAPR", metadata, StringComparison.Ordinal);
        Assert.Contains("dynamicArrayProperties", metadata, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ASpillComesBackASpillNotACseFormula()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.Cell("A1").SetFormula("SEQUENCE(3)");
        book.Calculate();

        Workbook reloaded = await RoundTripAsync(book);
        Worksheet read = reloaded.Sheets[0];

        // The rectangle is known before any recalculation: the file said where it spilled.
        Assert.Equal(RangeRef.Parse("A1:A3"), read.Cell("A1").SpillRange);
        Assert.True(read.Cell("A2").IsSpilled);
        Assert.Equal(2d, read["A2"].GetNumber());
    }

    [Fact]
    public async Task AReloadedSpillRecalculatesOverItsOwnCells()
    {
        // The cached values occupy the rectangle; a recalculation must recognise them as the
        // formula's own output rather than somebody's cells standing in the way.
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.Cell("A1").SetFormula("SEQUENCE(3)");
        book.Calculate();

        Workbook reloaded = await RoundTripAsync(book);
        reloaded.Calculate();

        Assert.Equal(3d, reloaded.Sheets[0]["A3"].GetNumber());
        Assert.NotEqual(ExcelError.Spill, reloaded.Sheets[0]["A1"].Kind == CellValueKind.Error
            ? reloaded.Sheets[0]["A1"].GetError()
            : default);
    }

    [Fact]
    public async Task ASpillReferenceSurvivesTheFile()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.Cell("A1").SetFormula("SEQUENCE(4)");
        sheet.Cell("C1").SetFormula("SUM(A1#)");
        book.Calculate();

        Workbook reloaded = await RoundTripAsync(book);
        reloaded.Calculate();

        Assert.Equal("SUM(A1#)", reloaded.Sheets[0].Cell("C1").Formula);
        Assert.Equal(10d, reloaded.Sheets[0]["C1"].GetNumber());
    }

    [Fact]
    public async Task ACseArrayFormulaStaysCse()
    {
        // No metadata part, no cm: an array formula without them is the legacy kind and must
        // not start spilling on reload.
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.Cell("C1").SetFormula("SEQUENCE(3)");
        sheet.ArrayFormulas[CellRef.Parse("C1")] = RangeRef.Parse("C1:C2");
        book.Calculate();

        Workbook reloaded = await RoundTripAsync(book);
        Worksheet loaded = reloaded.Sheets[0];
        Assert.Equal(RangeRef.Parse("C1:C2"), Assert.Single(loaded.ArrayFormulas).Value);

        reloaded.Calculate(new CalculateOptions { Force = true });
        Assert.Null(loaded.Cell("C1").SpillRange);
        Assert.Equal(2, loaded["C2"].GetNumber());
        Assert.True(loaded["C3"].IsBlank);
    }

    [Fact]
    public async Task AnUncalculatedWorkbookWritesPlainFormulasAndNoMetadata()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.Cell("A1").SetFormula("SEQUENCE(3)");

        string sheetXml = await PartOfAsync(book, "sheet1.xml");
        string metadata = await PartOfAsync(book, "metadata.xml");

        // Nothing spilled, so there is nothing to mark; Excel recalculates on open and spills
        // for itself, which the full-calc flag already asks it to.
        Assert.DoesNotContain("t=\"array\"", sheetXml, StringComparison.Ordinal);
        Assert.Equal(string.Empty, metadata);
    }

    [Fact]
    public async Task TheMetadataPartIsNamedFromTheWorkbook()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet.Cell("A1").SetFormula("SEQUENCE(2)");
        book.Calculate();

        string relationships = await PartOfAsync(book, "workbook.xml.rels");

        Assert.Contains("sheetMetadata", relationships, StringComparison.Ordinal);
        Assert.Contains("metadata.xml", relationships, StringComparison.Ordinal);
    }
}
