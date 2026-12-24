using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// The database functions, on the orchard table Excel's own documentation uses for them, so
/// every expected value here is one Microsoft publishes for the same arguments.
/// </summary>
public sealed class DatabaseFunctionTests
{
    /// <summary>
    /// Conditions in rows 1 to 3, the records themselves in rows 4 to 10. The two tables sit on
    /// one sheet because that is how these functions are always written.
    /// </summary>
    private static Worksheet Orchard()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");

        sheet["A1"] = "Tree";
        sheet["B1"] = "Height";
        sheet["C1"] = "Age";
        sheet["D1"] = "Yield";
        sheet["E1"] = "Profit";
        sheet["F1"] = "Height";
        sheet["A2"] = "Apple";
        sheet["B2"] = ">10";
        sheet["F2"] = "<16";
        sheet["A3"] = "Pear";

        sheet["A4"] = "Tree";
        sheet["B4"] = "Height";
        sheet["C4"] = "Age";
        sheet["D4"] = "Yield";
        sheet["E4"] = "Profit";

        Record(sheet, 5, "Apple", 18, 20, 14, 105);
        Record(sheet, 6, "Pear", 12, 12, 10, 96);
        Record(sheet, 7, "Cherry", 13, 14, 9, 105);
        Record(sheet, 8, "Apple", 14, 15, 10, 75);
        Record(sheet, 9, "Pear", 9, 8, 8, 76.80);
        Record(sheet, 10, "Apple", 8, 9, 6, 45);
        return sheet;
    }

    private static void Record(Worksheet sheet, int row, string tree, double height, double age, double yield, double profit)
    {
        sheet[row, 1] = CellValue.Text(tree);
        sheet[row, 2] = CellValue.Number(height);
        sheet[row, 3] = CellValue.Number(age);
        sheet[row, 4] = CellValue.Number(yield);
        sheet[row, 5] = CellValue.Number(profit);
    }

    private static CellValue Eval(string formula) => Orchard().Evaluate(formula, "H1");

    [Theory]
    [InlineData("DCOUNT(A4:E10,\"Age\",A1:F2)", 1.0)]
    [InlineData("DCOUNTA(A4:E10,\"Profit\",A1:F2)", 1.0)]
    [InlineData("DMAX(A4:E10,\"Profit\",A1:B2)", 105.0)]
    [InlineData("DMIN(A4:E10,\"Profit\",A1:B2)", 75.0)]
    [InlineData("DSUM(A4:E10,\"Profit\",A1:A2)", 225.0)]
    [InlineData("DSUM(A4:E10,\"Profit\",A1:F2)", 75.0)]
    [InlineData("DPRODUCT(A4:E10,\"Yield\",A1:B2)", 140.0)]
    [InlineData("DAVERAGE(A4:E10,\"Yield\",A1:B2)", 12.0)]
    [InlineData("DSTDEV(A4:E10,\"Yield\",A1:A3)", 2.96647939)]
    [InlineData("DSTDEVP(A4:E10,\"Yield\",A1:A3)", 2.65329983)]
    [InlineData("DVAR(A4:E10,\"Yield\",A1:A3)", 8.8)]
    [InlineData("DVARP(A4:E10,\"Yield\",A1:A3)", 7.04)]
    public void TheOrchardAnswersAsExcelDocumentsIt(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 8);
    }

    /// <summary>
    /// Conditions on one row must all hold; conditions on separate rows are alternatives. Naming
    /// the same column twice is how a range is stated, since one row cannot hold two conditions
    /// under one heading.
    /// </summary>
    [Fact]
    public void ConditionsCombineAcrossColumnsAndAlternateDownRows()
    {
        // Apple, over ten feet and under sixteen: one tree of the three.
        Assert.Equal(1.0, Eval("DCOUNT(A4:E10,\"Age\",A1:F2)").GetNumber());

        // Apple or pear, whatever the height: five of the six.
        Assert.Equal(5.0, Eval("DCOUNT(A4:E10,\"Age\",A1:A3)").GetNumber());

        // A row of conditions left empty asks for nothing, so every record is in. A heading with
        // no row under it is no table of conditions at all.
        Assert.Equal(6.0, Eval("DCOUNT(A4:E10,\"Age\",B1:B3)").GetNumber());
        Assert.Equal(ExcelError.Value, Eval("DCOUNT(A4:E10,\"Age\",A1:A1)").GetError());
    }

    /// <summary>A field is named or numbered, and the position counts from one.</summary>
    [Fact]
    public void TheFieldIsNamedOrNumbered()
    {
        Assert.Equal(
            Eval("DAVERAGE(A4:E10,\"Age\",A1:A2)").GetNumber(),
            Eval("DAVERAGE(A4:E10,3,A1:A2)").GetNumber());

        // Using the records as their own conditions admits all of them, which is the roundabout
        // way Excel's own documentation states "no filter at all".
        Assert.Equal(13.0, Eval("DAVERAGE(A4:E10,3,A4:E10)").GetNumber());

        Assert.Equal(ExcelError.Value, Eval("DSUM(A4:E10,\"Colour\",A1:A2)").GetError());
        Assert.Equal(ExcelError.Value, Eval("DSUM(A4:E10,9,A1:A2)").GetError());
    }

    /// <summary>
    /// <c>DGET</c> asks for the one record that fits, and tells apart the two ways that can fail.
    /// </summary>
    [Fact]
    public void GettingOneRecordDistinguishesNoneFromSeveral()
    {
        Assert.Equal(10.0, Eval("DGET(A4:E10,\"Yield\",A1:F2)").GetNumber());
        Assert.Equal(ExcelError.Number, Eval("DGET(A4:E10,\"Yield\",A1:A3)").GetError());
    }

    /// <summary>Counting records rather than values is the one case that needs no field.</summary>
    [Fact]
    public void AnOmittedFieldCountsTheRecordsThemselves()
    {
        Assert.Equal(5.0, Eval("DCOUNTA(A4:E10,,A1:A3)").GetNumber());
        Assert.Equal(1.0, Eval("DCOUNT(A4:E10,,A1:F2)").GetNumber());

        // A field of zero is not the same as leaving it out: there is no such column.
        Assert.Equal(ExcelError.Value, Eval("DCOUNT(A4:E10,0,A1:A3)").GetError());
        Assert.Equal(ExcelError.Value, Eval("DCOUNTA(A4:E10,0,A1:A3)").GetError());
    }

    /// <summary>
    /// A condition under a heading the records do not have cannot be about a column. A constant
    /// there decides for every record alike. Excel works a formula out anew for each record, and
    /// this engine says that it does not.
    /// </summary>
    [Fact]
    public void AConditionUnderAnUnknownHeadingDecidesForEveryRecord()
    {
        Worksheet sheet = Orchard();
        sheet["H5"] = "Weather";

        sheet["H6"] = true;
        Assert.Equal(6.0, sheet.Evaluate("DCOUNT(A4:E10,\"Age\",H5:H6)", "J1").GetNumber());
        sheet["H6"] = 0;
        Assert.Equal(0.0, sheet.Evaluate("DCOUNT(A4:E10,\"Age\",H5:H6)", "J1").GetNumber());
        sheet["H6"] = "sunny";
        Assert.Equal(0.0, sheet.Evaluate("DCOUNT(A4:E10,\"Age\",H5:H6)", "J1").GetNumber());

        sheet.Cell("H6").SetFormula("B5>10");
        sheet.Workbook.Calculate();
        Assert.Equal(ExcelError.Value, sheet.Evaluate("DCOUNT(A4:E10,\"Age\",H5:H6)", "J1").GetError());
    }

    /// <summary>The one record that fits has nothing in the field asked for.</summary>
    [Fact]
    public void GettingAnEmptyFieldIsAnError()
    {
        Worksheet sheet = Orchard();
        sheet["D8"] = CellValue.Blank;
        Assert.Equal(ExcelError.Value, sheet.Evaluate("DGET(A4:E10,\"Yield\",A1:F2)", "J1").GetError());
    }

    /// <summary>
    /// Excel's answers where records that fit have an empty field: <c>DGET</c> passes over them
    /// and takes the one value there is. Text of no length is a value.
    /// </summary>
    [Theory]
    [InlineData("one number", "3")]
    [InlineData("nothing", "#VALUE!")]
    [InlineData("two numbers", "#NUM!")]
    [InlineData("one text", "x")]
    [InlineData("no length", "")]
    [InlineData("text of no length and a number", "#NUM!")]
    [InlineData("an error first", "#DIV/0!")]
    [InlineData("an error last", "#DIV/0!")]
    [InlineData("no record", "#VALUE!")]
    public void EmptyFieldsAreNotFound(string item, string expected)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        (string Item, object? Field)[] records =
        [
            ("one number", null), ("one number", 3), ("one number", null), ("nothing", null), ("nothing", null),
            ("two numbers", 7), ("two numbers", 8), ("two numbers", null), ("one text", "x"), ("one text", null),
            ("no length", "=\"\""), ("no length", null),
            ("text of no length and a number", "=\"\""), ("text of no length and a number", 4),
            ("an error first", "=1/0"), ("an error first", null), ("an error last", null), ("an error last", "=1/0"),
        ];
        sheet["A1"] = "Item";
        sheet["B1"] = "Field";
        for (int i = 0; i < records.Length; i++)
        {
            sheet[i + 2, 1] = records[i].Item;
            if (records[i].Field is string text && text.StartsWith('='))
                sheet.Cell(i + 2, 2).SetFormula(text[1..]);
            else if (records[i].Field is { } field)
                sheet[i + 2, 2] = field is int number ? number : (string)field;
        }

        sheet["D1"] = "Item";
        sheet["D2"] = item;
        sheet.Workbook.Calculate();
        Assert.Equal(expected, sheet.Evaluate("DGET(A1:B19,\"Field\",D1:D2)", "F1").ToString());
    }

    /// <summary>
    /// The records end with the last row the sheet uses, however far the range goes on: Excel's
    /// answers with the formula itself in that row.
    /// </summary>
    [Theory]
    [InlineData("T2", 4, 2, 1, 2)]
    [InlineData("T9", 8, 6, 5, 4)]
    [InlineData("T30", 19, 17, 16, 4)]
    public void RecordsEndWithTheRowsInUse(string cell, int all, int otherThanA, int empty, int upToRowSeven)
    {
        Assert.Equal(all, Count("H1:I20", "E1:E2"));
        Assert.Equal(otherThanA, Count("H1:I20", "P1:P2"));
        Assert.Equal(empty, Count("H1:I20", "Q1:Q2"));
        Assert.Equal(upToRowSeven, Count("H1:I7", "P1:P2"));

        double Count(string database, string conditions)
        {
            Worksheet sheet = Workbook.Create().Sheets.Add("S");
            sheet["A5"] = 5;
            sheet["H1"] = "Item";
            sheet["I1"] = "Qty";
            sheet["H2"] = "a";
            sheet["H3"] = "b";
            sheet["H4"] = "a";
            sheet["P1"] = "Item";
            sheet["P2"] = "<>a";
            sheet["Q1"] = "Item";
            sheet["Q2"] = "=";
            sheet.Cell(cell).SetFormula($"DCOUNTA({database},,{conditions})");
            sheet.Workbook.Calculate();
            return sheet[cell].GetNumber();
        }
    }

    /// <summary>Conditions nothing fits leave the aggregates with nothing to add up.</summary>
    [Fact]
    public void ConditionsNothingFitsLeaveTheAggregatesEmpty()
    {
        Worksheet sheet = Orchard();
        sheet["H5"] = "Tree";
        sheet["H6"] = "Plum";

        Assert.Equal(0.0, sheet.Evaluate("DSUM(A4:E10,\"Profit\",H5:H6)", "J1").GetNumber());
        Assert.Equal(0.0, sheet.Evaluate("DCOUNT(A4:E10,\"Profit\",H5:H6)", "J1").GetNumber());
        Assert.Equal(ExcelError.DivisionByZero, sheet.Evaluate("DAVERAGE(A4:E10,\"Profit\",H5:H6)", "J1").GetError());
        Assert.Equal(ExcelError.Value, sheet.Evaluate("DGET(A4:E10,\"Profit\",H5:H6)", "J1").GetError());
    }
}
