using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Formulas over whole columns and rows. Only the used cells are read, and the rest of the sheet
/// counts all the same: it is blank, it has row numbers, and it can be written to later.
/// </summary>
public sealed class WholeColumnTests
{
    private const double Rows = 1_048_576;

    [Theory]
    [InlineData("ROWS(A:A)", Rows)]
    [InlineData("COUNTBLANK(A:A)", Rows - 4)]
    [InlineData("SUMPRODUCT(--(A:A=\"\"))", Rows - 4)]
    [InlineData("SUMPRODUCT(--(A:A=0))", Rows - 4)]
    [InlineData("SUM(ROW(A:A))", Rows * (Rows + 1) / 2)]
    [InlineData("MAX(ROW(A:A))", Rows)]
    [InlineData("SUM(1*(ROW(A:A)>10))", Rows - 10)]
    [InlineData("AVERAGE(IF(A:A=\"\",ROW(A:A)))", (Rows * (Rows + 1) / 2 - 11) / (Rows - 4))]
    [InlineData("SUM(A:A+1)", Rows + 17)]
    [InlineData("INDEX(A:A+1,1000000)", 1)]
    [InlineData("INDEX(ROW(A:A),1000000)", 1_000_000)]
    [InlineData("ROWS(FILTER(ROW(A:A),A:A=\"\"))", Rows - 4)]
    [InlineData("MATCH(TRUE,A:A=\"\",0)", 4)]
    [InlineData("XMATCH(TRUE,A:A<>\"\",0,-1)", 5)]
    [InlineData("LOOKUP(2,1/(A:A<>\"\"),A:A)", 9)]
    [InlineData("SUMPRODUCT((A:A>1)*(ROW(A:A)<=3))", 2)]
    [InlineData("COLUMNS(1:1)", 16_384)]
    [InlineData("SUM(COLUMN(1:1))", 16_384.0 * 16_385 / 2)]
    [InlineData("COUNTBLANK(1:1)", 16_382)]
    public void WhatIsNotUsedCountsToo(string formula, double expected)
    {
        Worksheet sheet = Sample();
        sheet.Cell("D9").SetFormula(formula);
        sheet.Workbook.Calculate();
        Assert.Equal(expected, sheet["D9"].GetNumber(), tolerance: 1e-6);
    }

    /// <summary>A cell far below what was used when the formula was calculated belongs to the column as well.</summary>
    [Theory]
    [InlineData("SUM(A:A)", 17, 117)]
    [InlineData("SUM(A:A*2)", 34, 234)]
    [InlineData("COUNTBLANK(A:A)", Rows - 4, Rows - 5)]
    [InlineData("SUMPRODUCT(--(A:A<>\"\"))", 4, 5)]
    [InlineData("LOOKUP(2,1/(A:A<>\"\"),A:A)", 9, 100)]
    [InlineData("MAX(ROW(A:A)*(A:A<>\"\"))", 5, 5_000)]
    [InlineData("COUNTIF(A:A,\">50\")", 0, 1)]
    [InlineData("INDEX(A:A,5000)", 0, 100)]
    public void WhatIsWrittenLaterCountsToo(string formula, double before, double after)
    {
        Worksheet sheet = Sample();
        sheet.Cell("D9").SetFormula(formula);
        sheet.Workbook.Calculate();
        Assert.Equal(before, sheet["D9"].GetNumber());

        sheet["A5000"] = 100;
        sheet.Workbook.Calculate();
        Assert.Equal(after, sheet["D9"].GetNumber());

        sheet["A5000"] = CellValue.Blank;
        sheet.Workbook.Calculate();
        Assert.Equal(before, sheet["D9"].GetNumber());
    }

    /// <summary>
    /// A whole column fits below the first row only. There it is shown as far as anything is
    /// used, which is all of it that has something to show.
    /// </summary>
    [Fact]
    public void AWholeColumnSpillsFromTheFirstRowOnly()
    {
        Worksheet sheet = Sample();
        sheet.Cell("D1").SetFormula("A:A*2");
        sheet.Cell("F2").SetFormula("A:A*2");
        sheet.Workbook.Calculate();

        Assert.Equal(2, sheet["D1"].GetNumber());
        Assert.Equal(18, sheet["D5"].GetNumber());
        Assert.Equal(ExcelError.Spill, sheet["F2"].GetError());

        sheet["A8"] = 50;
        sheet.Workbook.Calculate();
        Assert.Equal(100, sheet["D8"].GetNumber());
    }

    /// <summary>In a file from before dynamic arrays the same formula means the cell of its own row.</summary>
    [Fact]
    public void AWholeColumnIsOneCellWhereOneIsWanted()
    {
        Worksheet sheet = Sample();
        sheet.FormulaOriginOverrides = [];
        sheet.Formulas.Set(3, 4, "A:A*2");
        sheet.Formulas.Set(7, 4, "A:A*2");
        sheet.Workbook.Calculate(new CalculateOptions { Force = true });
        Assert.Equal(8, sheet["D3"].GetNumber());
        Assert.Equal(0, sheet["D7"].GetNumber());
        Assert.Null(sheet.Cell("D3").SpillRange);
    }

    /// <summary>A1:A3 and A5 hold 1, 3, 4 and 9, B1 a text.</summary>
    private static Worksheet Sample()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet["A1"] = 1;
        sheet["A2"] = 3;
        sheet["A3"] = 4;
        sheet["A5"] = 9;
        sheet["B1"] = "x";
        return sheet;
    }
}
