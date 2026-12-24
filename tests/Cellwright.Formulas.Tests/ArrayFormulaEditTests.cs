using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Formulas of Ctrl+Shift+Enter while their sheet is edited: they move with their cells, and they
/// give way where somebody writes into those.
/// </summary>
/// <remarks>
/// Excel refuses to change a part of such an array. A library has nobody to refuse, so here the
/// array gets longer, gets shorter or ends, and what is left of it is always a whole formula.
/// </remarks>
public sealed class ArrayFormulaEditTests
{
    [Theory]
    [InlineData("rows", 1, "C3:C5", "A3:A5*10", "20 30 40")]
    [InlineData("rows", 3, "C2:C5", "A2:A5*10", "20 0 30 40")]
    [InlineData("rows", 5, "C2:C4", "A2:A4*10", "20 30 40")]
    [InlineData("columns", 1, "D2:D4", "B2:B4*10", "20 30 40")]
    [InlineData("columns", 4, "C2:C4", "A2:A4*10", "20 30 40")]
    public void InsertedLinesMoveAndStretchIt(string lines, int at, string cells, string formula, string values)
    {
        Worksheet sheet = SheetWithArray();
        if (lines == "rows")
            sheet.InsertRows(at);
        else
            sheet.InsertColumns(at);

        AssertArray(sheet, cells, formula, values);
    }

    [Theory]
    [InlineData("rows", 1, 1, "C1:C3", "A1:A3*10", "20 30 40")]
    [InlineData("rows", 2, 1, "C2:C3", "A2:A3*10", "30 40")]
    [InlineData("rows", 1, 2, "C1:C2", "A1:A2*10", "30 40")]
    [InlineData("rows", 3, 1, "C2:C3", "A2:A3*10", "20 40")]
    [InlineData("rows", 3, 4, "C2:C2", "A2:A2*10", "20")]
    [InlineData("columns", 2, 1, "B2:B4", "A2:A4*10", "20 30 40")]
    public void DeletedLinesMoveAndShortenIt(string lines, int at, int count, string cells, string formula, string values)
    {
        Worksheet sheet = SheetWithArray();
        if (lines == "rows")
            sheet.DeleteRows(at, count);
        else
            sheet.DeleteColumns(at, count);

        AssertArray(sheet, cells, formula, values);
    }

    [Fact]
    public void ItGoesWithTheLastOfItsCells()
    {
        Worksheet sheet = SheetWithArray();
        sheet.DeleteRows(2, 3);
        sheet.Workbook.Calculate();

        Assert.Empty(sheet.ArrayFormulas);
        Assert.Null(sheet.Cell("C2").Formula);
        Assert.True(sheet["C2"].IsBlank);
    }

    [Fact]
    public void WritingIntoItsFirstCellEndsIt()
    {
        Worksheet sheet = SheetWithArray();
        sheet["C2"] = 7;
        sheet.Workbook.Calculate();

        Assert.Empty(sheet.ArrayFormulas);
        Assert.Equal(7, sheet["C2"].GetNumber());
        Assert.True(sheet["C3"].IsBlank);
        Assert.True(sheet["C4"].IsBlank);
        Assert.Equal(7, sheet["E1"].GetNumber());
    }

    [Fact]
    public void WritingIntoAnotherOfItsCellsLeavesItTheFirst()
    {
        Worksheet sheet = SheetWithArray();
        sheet["C3"] = 7;
        sheet.Workbook.Calculate();

        AssertArray(sheet, "C2:C2", "A2:A4*10", "20");
        Assert.Equal(7, sheet["C3"].GetNumber());
        Assert.True(sheet["C4"].IsBlank);
        Assert.Equal(27, sheet["E1"].GetNumber());
    }

    [Fact]
    public void WritingBesideItChangesNothing()
    {
        Worksheet sheet = SheetWithArray();
        sheet["C1"] = 1;
        sheet["C5"] = 1;
        sheet["D3"] = 1;
        AssertArray(sheet, "C2:C4", "A2:A4*10", "20 30 40");
    }

    /// <summary>A formula entered in the first cell is entered like any other, and may spill.</summary>
    [Fact]
    public void AFormulaWrittenOverItIsAnOrdinaryOne()
    {
        Worksheet sheet = SheetWithArray();
        sheet.Cell("C2").SetFormula("SEQUENCE(2)");
        sheet.Workbook.Calculate();

        Assert.Empty(sheet.ArrayFormulas);
        Assert.Equal(RangeRef.Parse("C2:C3"), sheet.Cell("C2").SpillRange);
        Assert.True(sheet["C4"].IsBlank);
        Assert.Equal(3, sheet["E1"].GetNumber());
    }

    [Fact]
    public void ACopyOfTheSheetHasItsOwn()
    {
        Worksheet sheet = SheetWithArray();
        Worksheet copy = sheet.Workbook.Sheets.Copy(sheet, "Copy");
        copy["A2"] = 9;
        AssertArray(copy, "C2:C4", "A2:A4*10", "90 30 40");
        AssertArray(sheet, "C2:C4", "A2:A4*10", "20 30 40");

        copy["C2"] = CellValue.Blank;
        Assert.Empty(copy.ArrayFormulas);
        AssertArray(sheet, "C2:C4", "A2:A4*10", "20 30 40");
    }

    /// <summary>Every cell of the array has its formula, in the braces Excel shows it in.</summary>
    [Theory]
    [InlineData("FORMULATEXT(C2)", "{=A2:A4*10}")]
    [InlineData("FORMULATEXT(C4)", "{=A2:A4*10}")]
    [InlineData("ISFORMULA(C3)", "TRUE")]
    [InlineData("ISFORMULA(C5)", "FALSE")]
    [InlineData("ISERROR(FORMULATEXT(C5))", "TRUE")]
    [InlineData("FORMULATEXT(E1)", "=SUM(C2:C4)")]
    public void EachOfItsCellsHasTheFormula(string formula, string expected) =>
        Assert.Equal(expected, SheetWithArray().Evaluate(formula, "H1").ToString());

    /// <summary>A1:A5 are 1 to 5, C2:C4 ten times what is in A2:A4, and E1 is their sum.</summary>
    private static Worksheet SheetWithArray()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        for (int row = 1; row <= 5; row++)
            sheet[row, 1] = row;
        sheet.Cell("C2").SetFormula("A2:A4*10");
        sheet.ArrayFormulas[CellRef.Parse("C2")] = RangeRef.Parse("C2:C4");
        sheet.Cell("E1").SetFormula("SUM(C2:C4)");
        sheet.Workbook.Calculate();
        return sheet;
    }

    private static void AssertArray(Worksheet sheet, string cells, string formula, string values)
    {
        sheet.Workbook.Calculate();
        RangeRef range = RangeRef.Parse(cells);
        KeyValuePair<CellRef, RangeRef> only = Assert.Single(sheet.ArrayFormulas);
        Assert.Equal(range, only.Value);
        Assert.Equal(range.Start, only.Key);
        Assert.Equal(formula, sheet.Cell(range.Start.Row, range.Start.Column).Formula);

        var shown = new List<string>();
        for (int row = range.Start.Row; row <= range.End.Row; row++)
        {
            shown.Add(sheet[row, range.Start.Column].ToString());
            if (row > range.Start.Row)
                Assert.Null(sheet.Cell(row, range.Start.Column).Formula);
        }

        Assert.Equal(values, string.Join(' ', shown));
        Assert.True(sheet[range.End.Row + 1, range.Start.Column].ToString() is "" or "7" or "1",
            $"A value was left behind the array: {sheet[range.End.Row + 1, range.Start.Column]}");
    }
}
