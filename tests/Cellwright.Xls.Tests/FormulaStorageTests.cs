using System.Text;
using Cellwright.Formulas;
using Xunit;
using static Cellwright.Xls.Tests.XlsFileBytes;

namespace Cellwright.Xls.Tests;

/// <summary>
/// What the old format can hold of a formula or a name and what it cannot: everything that is
/// left out is reported, and nothing that is left out does harm to what stands beside it.
/// </summary>
public sealed class FormulaStorageTests
{
    private const int Formula = 0x06, Continue = 0x3C, Row = 0x208, Array = 0x221;

    static FormulaStorageTests() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    private readonly List<WorkbookWarning> _warnings = [];
    private byte[] _file = [];

    private async Task<Workbook> RoundTripAsync(Workbook book)
    {
        using var written = new MemoryStream();
        await book.SaveXlsAsync(written, new XlsSaveOptions { OnWarning = _warnings.Add }, TestContext.Current.CancellationToken);
        _file = written.ToArray();
        return await ReadAsync(_file);
    }

    private static async Task<Workbook> ReadAsync(byte[] file)
    {
        using var stream = new MemoryStream(file);
        return await Spreadsheet.LoadAsync(stream, options: null, TestContext.Current.CancellationToken);
    }

    /// <summary>Enters a formula with Ctrl+Shift+Enter.</summary>
    private static void EnterArray(Worksheet sheet, string cells, string formula)
    {
        RangeRef range = RangeRef.Parse(cells);
        sheet.Cell(range.Start.Row, range.Start.Column).SetFormula(formula);
        sheet.ArrayFormulas[range.Start] = range;
    }

    // ---- Names -----------------------------------------------------------------------------

    /// <summary>
    /// Names of the same spelling are told apart by their sheet, and a formula that wants the one
    /// of another sheet says so. Excel shows <c>First!Rate</c> as <c>[0]!Rate</c> as well where the
    /// sheet has none of its own: both are the name of the workbook.
    /// </summary>
    [Fact]
    public async Task NamesOfTheSameSpellingStayApart()
    {
        Workbook book = Workbook.Create();
        Worksheet first = book.Sheets.Add("First");
        Worksheet second = book.Sheets.Add("Second");
        book.Names.Add("Rate", "=1");
        book.Names.Add("Rate", "=2", second);
        book.Names.Add("Own", "=3", first);
        first.Cell("A1").SetFormula("Rate*10");
        first.Cell("A2").SetFormula("Second!Rate*10");
        first.Cell("A3").SetFormula("Own*10");
        second.Cell("A1").SetFormula("Rate*10");
        second.Cell("A2").SetFormula("First!Rate*10");
        second.Cell("A3").SetFormula("First!Own*10");
        book.Calculate();

        Workbook read = await RoundTripAsync(book);

        Assert.Empty(_warnings);
        Assert.Equal(["Rate*10", "Second!Rate*10", "Own*10"], FormulasOf(read.Sheets["First"]));
        Assert.Equal(["Rate*10", "[0]!Rate*10", "First!Own*10"], FormulasOf(read.Sheets["Second"]));
        read.Calculate(new CalculateOptions { Force = true });
        Assert.Equal([10d, 20, 30], ValuesOf(read.Sheets["First"]));
        Assert.Equal([20d, 10, 30], ValuesOf(read.Sheets["Second"]));

        static string[] FormulasOf(Worksheet sheet) => [.. Enumerable.Range(1, 3).Select(row => sheet.Cell(row, 1).Formula!)];
        static double[] ValuesOf(Worksheet sheet) => [.. Enumerable.Range(1, 3).Select(row => sheet[row, 1].GetNumber())];
    }

    /// <summary>
    /// A formula points at a name by its number, so a name that is left out must not shift those
    /// behind it, and what was computed with it stays as a value.
    /// </summary>
    [Fact]
    public async Task ANameThatIsLeftOutDoesNotShiftTheOthers()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        book.Names.Add("Before", "=1");
        book.Names.Add("Below", "=S!$A$70000");
        book.Names.Add("OfBelow", "=Below*2");
        book.Names.Add("After", "=5");
        sheet.Cell("A1").SetFormula("Before+After");
        sheet.Cell("A2").SetFormula("OfBelow+4");
        sheet.Cell("A3").SetFormula("After+After");
        book.Calculate();

        Workbook read = await RoundTripAsync(book);

        Assert.Equal(["Before", "After"], read.Names.Select(static name => name.Name));
        Assert.Equal("Before+After", read.Sheets[0].Cell("A1").Formula);
        Assert.Null(read.Sheets[0].Cell("A2").Formula);
        Assert.Equal(4, read.Sheets[0]["A2"].GetNumber());
        Assert.Equal("After+After", read.Sheets[0].Cell("A3").Formula);
        Assert.Equal(2, _warnings.Count(static warning => warning.Code == "UnwritableName"));
        Assert.Equal(new CellRef(2, 1), Assert.Single(_warnings, static warning => warning.Code == "UnwritableFormula").Cell);
    }

    /// <summary>
    /// Excel puts an underscore in front of a name in an old file that is a cell since the grid
    /// has grown. Taken for the cell, a formula would silently compute with something else.
    /// </summary>
    [Fact]
    public async Task ANameThatHasBecomeACellIsRenamed()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        book.Names.Add("TAXX024", "=0.2");
        sheet.Cell("A1").SetFormula("100*TAXX024");
        sheet.Cell("A2").SetFormula("HA1+1");
        await RoundTripAsync(book);

        // No name of today is spelled like that, so the file has to be changed.
        byte[] today = Encoding.ASCII.GetBytes("TAXX024");
        List<(int Type, byte[] Data)> records = RecordsOf(_file);
        (int _, byte[] name) = Assert.Single(records, record => record.Data.AsSpan().IndexOf(today) >= 0);
        name[name.AsSpan().IndexOf(today) + 3] = (byte)'2';
        Workbook read = await ReadAsync(await FileOfAsync(records));

        Assert.Equal("_TAX2024", Assert.Single(read.Names).Name);
        Assert.Equal("100*_TAX2024", read.Sheets[0].Cell("A1").Formula);
        Assert.Equal("HA1+1", read.Sheets[0].Cell("A2").Formula);
    }

    /// <summary>What Excel keeps under names of its own goes to the file under the numbers it knows them by.</summary>
    [Fact]
    public async Task PrintAreaAndTitlesAreNamesExcelKnows()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = 1;
        book.Names.Add("_xlnm.Print_Area", "=S!$A$1:$C$9,S!$E$1:$F$9", sheet);
        book.Names.Add("_xlnm.Print_Titles", "=S!$A:$B,S!$1:$2", sheet);

        Workbook read = await RoundTripAsync(book);

        Assert.Empty(_warnings);
        Assert.Equal(["_xlnm.Print_Area", "_xlnm.Print_Titles"], read.Names.Select(static name => name.Name));
        Assert.Equal(["S!$A$1:$C$9,S!$E$1:$F$9", "S!$A:$B,S!$1:$2"], read.Names.Select(static name => name.RefersTo));
        Assert.All(read.Names, name => Assert.Same(read.Sheets[0], name.Scope));

        // Another reader finds the area too, which it does not when it is a name like any other.
        using var stream = new MemoryStream(_file);
        var other = new NPOI.HSSF.UserModel.HSSFWorkbook(stream);
        Assert.Contains("$A$1:$C$9", other.GetPrintArea(0), StringComparison.Ordinal);
        Assert.Equal("1:2", other.GetSheetAt(0).RepeatingRows.FormatAsString());
        Assert.Equal("A:B", other.GetSheetAt(0).RepeatingColumns.FormatAsString());
    }

    /// <summary>
    /// A name holds offsets with a sign, and a whole column of today is longer than they reach. It
    /// is written as fixed from the first row to the last, which it is wherever the name is read.
    /// </summary>
    [Fact]
    public async Task WholeColumnsAndRowsOfNamesStayWhole()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = 1;
        sheet["A9"] = 2;
        sheet["C1"] = 4;
        book.Names.Add("Fixed", "=S!$A:$A");
        book.Names.Add("Here", "=S!A:A");
        book.Names.Add("Top", "=S!1:1");
        sheet.Cell("B5").SetFormula("SUM(Fixed)");
        book.Calculate();

        Workbook read = await RoundTripAsync(book);

        Assert.Empty(_warnings);
        Assert.Equal(["S!$A:$A", "S!A:A", "S!1:1"], read.Names.Select(static name => name.RefersTo));
        read.Calculate(new CalculateOptions { Force = true });
        Assert.Equal(3, read.Sheets[0]["B5"].GetNumber());
    }

    // ---- References ------------------------------------------------------------------------

    [Fact]
    public async Task ReferencesOverSeveralSheetsKeepAllOfThem()
    {
        Workbook book = Workbook.Create();
        foreach (string name in new[] { "Jan", "Feb", "Mar", "Sum" })
            book.Sheets.Add(name)["A1"] = 10;
        Worksheet sum = book.Sheets["Sum"];
        sum.Cell("B1").SetFormula("SUM(Jan:Mar!A1)");
        sum.Cell("B2").SetFormula("SUM(Feb:Mar!A1:B2)+Jan!A1");
        book.Calculate();

        Workbook read = await RoundTripAsync(book);

        Assert.Equal("SUM(Jan:Mar!A1)", read.Sheets["Sum"].Cell("B1").Formula);
        Assert.Equal("SUM(Feb:Mar!A1:B2)+Jan!A1", read.Sheets["Sum"].Cell("B2").Formula);
        read.Calculate(new CalculateOptions { Force = true });
        Assert.Equal(30, read.Sheets["Sum"]["B1"].GetNumber());
        Assert.Equal(30, read.Sheets["Sum"]["B2"].GetNumber());
    }

    /// <summary>
    /// A reference past row 65536 or column IV cannot be written. Cut to size it would point at
    /// another cell, so the value goes to the file in its place. Whole columns and rows are the
    /// whole ones of either grid.
    /// </summary>
    [Fact]
    public async Task ReferencesPastTheOldGridBecomeTheirValue()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = 7;
        string[] kept = ["A65536+7", "IV1+7", "SUM(A:A)", "SUM(1:1)", "SUM($A:$C)"];
        string[] lost = ["A65537+7", "IW1+7", "SUM(A1:A70000)", "SUM(A1:IW1)", "S!A65537+7"];
        for (int i = 0; i < kept.Length; i++)
            sheet.Cell(i + 2, 3).SetFormula(kept[i]);
        for (int i = 0; i < lost.Length; i++)
            sheet.Cell(i + 2, 5).SetFormula(lost[i]);
        book.Calculate();

        Worksheet read = (await RoundTripAsync(book)).Sheets[0];

        Assert.Equal(kept, Enumerable.Range(2, kept.Length).Select(row => read.Cell(row, 3).Formula!));
        Assert.All(Enumerable.Range(2, lost.Length), row => Assert.Null(read.Cell(row, 5).Formula));
        Assert.All(Enumerable.Range(2, lost.Length), row => Assert.Equal(7, read[row, 5].GetNumber()));
        Assert.Equal(lost.Length, _warnings.Count);
        Assert.All(_warnings, static warning => Assert.Equal("UnwritableFormula", warning.Code));
    }

    // ---- Lengths ---------------------------------------------------------------------------

    /// <summary>
    /// Excel takes a formula longer than one record for the end of the sheet's order: everything
    /// behind it is read wrongly. The value is written instead.
    /// </summary>
    [Fact]
    public async Task AFormulaLongerThanARecordBecomesItsValue()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = 1;
        sheet.Cell("B1").SetFormula(string.Join('+', Enumerable.Repeat("A1", 1_300)));
        sheet.Cell("B2").SetFormula(string.Join('+', Enumerable.Repeat("A1", 1_400)));
        sheet.Cell("B3").SetFormula("A1+1");
        book.Calculate();

        Worksheet read = (await RoundTripAsync(book)).Sheets[0];

        Assert.NotNull(read.Cell("B1").Formula);
        Assert.Null(read.Cell("B2").Formula);
        Assert.Equal(1_400, read["B2"].GetNumber());
        Assert.Equal("A1+1", read.Cell("B3").Formula);
        Assert.Equal(new CellRef(2, 2), Assert.Single(_warnings).Cell);
    }

    /// <summary>
    /// The values of a constant may go on in further records, but no value may be torn in two:
    /// that brings Excel down.
    /// </summary>
    [Fact]
    public async Task ALongConstantIsDividedBetweenItsValues()
    {
        // Every text takes its type, its length and its flags in front of its forty characters.
        string constant = "{" + string.Join(',', Enumerable.Range(100, 250).Select(static i => $"\"{i}{new string('x', 37)}\"")) + "}";
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("A1").SetFormula($"COUNTA({constant})");
        sheet.Cell("A2").SetFormula("A1+1");
        book.Calculate();

        Worksheet read = (await RoundTripAsync(book)).Sheets[0];

        Assert.Equal($"COUNTA({constant})", read.Cell("A1").Formula);
        Assert.Equal("A1+1", read.Cell("A2").Formula);

        List<(int Type, byte[] Data)> records = RecordsOf(_file);
        int first = records.FindIndex(static record => record.Type == Formula);
        int tokens = 22 + U16(records[first].Data, 20) + 3;
        Assert.Equal(0, (records[first].Data.Length - tokens) % 44);
        Assert.Equal(Continue, records[first + 1].Type);
        Assert.Equal(0, records[first + 1].Data.Length % 44);
    }

    /// <summary>Excel refuses a file in which an array formula or a name goes on in a second record.</summary>
    [Fact]
    public async Task LongConstantsOfArrayFormulasAndNamesAreLeftOut()
    {
        string constant = "{" + string.Join(',', Enumerable.Range(100, 250).Select(static i => $"\"{i}{new string('x', 37)}\"")) + "}";
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        book.Names.Add("Long", "=" + constant);
        EnterArray(sheet, "A1", $"COUNTA({constant})");
        sheet.Cell("A2").SetFormula("COUNTA(Long)");
        book.Calculate();

        Workbook read = await RoundTripAsync(book);

        Assert.Empty(read.Names);
        Assert.Null(read.Sheets[0].Cell("A1").Formula);
        Assert.Equal(250, read.Sheets[0]["A1"].GetNumber());
        Assert.Equal(250, read.Sheets[0]["A2"].GetNumber());
        Assert.Equal(["UnwritableFormula", "UnwritableFormula", "UnwritableName"], _warnings.Select(static warning => warning.Code).Order());
    }

    /// <summary>A text that a formula gives may be longer than a record.</summary>
    [Theory]
    [InlineData(8_000)]
    [InlineData(20_000)]
    [InlineData(32_767)]
    public async Task ALongResultIsKept(int length)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("A1").SetFormula($"REPT(\"x\",{length})");
        sheet.Cell("A2").SetFormula($"REPT(\"я\",{length})");
        sheet["A3"] = 3;
        book.Calculate();

        Worksheet read = (await RoundTripAsync(book)).Sheets[0];

        Assert.Equal(new string('x', length), read["A1"].GetText());
        Assert.Equal(new string('я', length), read["A2"].GetText());
        Assert.Equal(3, read["A3"].GetNumber());
        Assert.Equal([new string('x', length), new string('я', length), "3"], await StreamedAsync(_file));
    }

    /// <summary>
    /// Every record of a long text says anew how wide its characters are, and Excel makes each as
    /// narrow as it can: a text begins with one byte for a character and goes on with two.
    /// </summary>
    [Fact]
    public async Task ALongResultMayChangeItsWidthOnTheWay()
    {
        const int Text = 0x207, Narrow = 8_217;
        string expected = new string('x', 9_000) + "я";
        Workbook book = Workbook.Create();
        book.Sheets.Add("S").Cell("A1").SetFormula("REPT(\"x\",9000)&\"я\"");
        book.Calculate();
        await RoundTripAsync(book);

        List<(int Type, byte[] Data)> records = RecordsOf(_file);
        int first = records.FindIndex(static record => record.Type == Text);
        int count = 1;
        while (records[first + count].Type == Continue)
            count++;
        records.RemoveRange(first, count);
        records.Insert(first, (Text, [0x29, 0x23, 0x00, .. Encoding.Latin1.GetBytes(expected[..Narrow])]));
        records.Insert(first + 1, (Continue, [0x01, .. Encoding.Unicode.GetBytes(expected[Narrow..])]));
        byte[] file = await FileOfAsync(records);

        Assert.Equal(expected, (await ReadAsync(file)).Sheets[0]["A1"].GetText());
        Assert.Equal([expected], await StreamedAsync(file));
    }

    /// <summary>The first column as the reader that goes row by row sees it.</summary>
    private static async Task<List<string>> StreamedAsync(byte[] file)
    {
        var values = new List<string>();
        using var stream = new MemoryStream(file);
        await using XlsReader reader = await XlsReader.OpenAsync(stream, options: null, TestContext.Current.CancellationToken);
        await foreach (RowData row in reader.ReadRowsAsync(0, TestContext.Current.CancellationToken))
            values.Add(row.GetValueOrBlank(0).ToString());
        return values;
    }

    // ---- Array formulas --------------------------------------------------------------------

    [Fact]
    public async Task ArrayFormulasKeepTheirCells()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        for (int row = 1; row <= 3; row++)
            sheet[row, 1] = row;
        EnterArray(sheet, "B1:B3", "A1:A3*2");
        EnterArray(sheet, "C1", "SUM(A1:A3*A1:A3)");
        book.Calculate();

        Worksheet read = (await RoundTripAsync(book)).Sheets[0];

        Assert.Equal(RangeRef.Parse("B1:B3"), read.ArrayFormulas[new CellRef(1, 2)]);
        Assert.Equal(RangeRef.Parse("C1"), read.ArrayFormulas[new CellRef(1, 3)]);
        Assert.Equal("A1:A3*2", read.Cell("B1").Formula);
        Assert.Equal([2d, 4, 6], Enumerable.Range(1, 3).Select(row => read[row, 2].GetNumber()));
        read.Workbook.Calculate(new CalculateOptions { Force = true });
        Assert.Equal([2d, 4, 6], Enumerable.Range(1, 3).Select(row => read[row, 2].GetNumber()));
        Assert.Equal(14, read["C1"].GetNumber());
    }

    /// <summary>
    /// The format knows no formula that fills cells by itself. Excel saves one as an array formula
    /// over the cells it filled, and one that only computes an array inside as an array formula too.
    /// </summary>
    [Fact]
    public async Task FormulasThatFillCellsBecomeArrayFormulasOverThem()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        for (int row = 1; row <= 3; row++)
            sheet[row, 1] = row;
        sheet.Cell("B1").SetFormula("A1:A3*2");
        sheet.Cell("C1").SetFormula("SUM(IF(A1:A3>1,A1:A3))");
        sheet.Cell("D1").SetFormula("SUM(A1:A3)");
        book.Calculate();

        Worksheet read = (await RoundTripAsync(book)).Sheets[0];

        Assert.Equal(RangeRef.Parse("B1:B3"), read.ArrayFormulas[new CellRef(1, 2)]);
        Assert.Equal(RangeRef.Parse("C1"), read.ArrayFormulas[new CellRef(1, 3)]);
        Assert.False(read.ArrayFormulas.TryGetValue(new CellRef(1, 4), out _));
        read.Workbook.Calculate(new CalculateOptions { Force = true });
        Assert.Equal(6, read["B3"].GetNumber());
        Assert.Equal(5, read["C1"].GetNumber());
    }

    // ---- Functions -------------------------------------------------------------------------

    /// <summary>
    /// Functions younger than the format, those of the Analysis ToolPak among them, are called by
    /// name; a function with more arguments than Excel stores by itself is read by it all the same.
    /// </summary>
    [Theory]
    [InlineData("EDATE(A1,1)")]
    [InlineData("NETWORKDAYS(A1,A1+7)")]
    [InlineData("IFERROR(1/A1,0)")]
    [InlineData("STDEV.S(A1,2)")]
    [InlineData("XLOOKUP(1,A1:A3,B1:B3)")]
    [InlineData("AVERAGEIFS(A1:A3,A1:A3,\">0\")")]
    [InlineData("SUBTOTAL(109,A1:A3)")]
    public async Task FunctionsYoungerThanTheFormatAreKept(string formula)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = 40_000;
        sheet.Cell("C1").SetFormula(formula);

        Workbook read = await RoundTripAsync(book);

        Assert.Empty(_warnings);
        Assert.Empty(read.Names);
        Assert.Equal(formula, read.Sheets[0].Cell("C1").Formula);
    }

    [Fact]
    public async Task ACallTakesAsManyArgumentsAsTodayAndNoMore()
    {
        string arguments = string.Join(',', Enumerable.Repeat("A1", 255));
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = 2;
        sheet.Cell("B1").SetFormula($"SUM({arguments})");
        book.Calculate();

        Worksheet read = (await RoundTripAsync(book)).Sheets[0];

        Assert.Empty(_warnings);
        Assert.Equal($"SUM({arguments})", read.Cell("B1").Formula);
        Assert.Equal(510, read["B1"].GetNumber());
    }

    // ---- The sheet around them -------------------------------------------------------------

    /// <summary>
    /// A row states the first and the last of its columns. Rows that all claim to reach the edge
    /// make Excel walk through every one of their cells in a formula over whole columns.
    /// </summary>
    [Fact]
    public async Task RowsStateTheColumnsTheyUse()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["B1"] = 1;
        sheet["D1"] = 1;
        sheet["C3"] = 1;
        await RoundTripAsync(book);

        Assert.Equal(
            [(0, 1, 4), (2, 2, 3)],
            RecordsOf(_file).Where(static record => record.Type == Row)
                .Select(static record => (U16(record.Data, 0), U16(record.Data, 2), U16(record.Data, 4))));
    }

    /// <summary>The first cell of an array formula points at itself; the formula follows it.</summary>
    [Fact]
    public async Task AnArrayFormulaStandsBehindItsFirstCell()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        EnterArray(sheet, "B2:B3", "{1;2}*2");
        book.Calculate();
        await RoundTripAsync(book);

        List<(int Type, byte[] Data)> records = RecordsOf(_file);
        int array = records.FindIndex(static record => record.Type == Array);
        Assert.Equal(Formula, records[array - 1].Type);
        Assert.Equal([0x01, 0x01, 0x00, 0x01, 0x00], records[array - 1].Data[22..]);
        Assert.Equal([1, 0, 2, 0, 1, 1], records[array].Data[..6]);
        Assert.Equal(Formula, records[array + 1].Type);
        Assert.Equal([0x01, 0x01, 0x00, 0x01, 0x00], records[array + 1].Data[22..]);
    }
}
