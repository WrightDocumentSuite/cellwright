using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// The functions that take arrays apart and put them together, and those that call a lambda, in
/// the corners where they are easily taken for simpler than they are.
/// </summary>
/// <remarks>
/// The Excel the other surveys were made with does not know these functions yet. The expected
/// values are what later builds stored in their workbooks, and what Microsoft documents.
/// </remarks>
public sealed class ShapeFunctionTests
{
    [Theory]
    // TAKE and DROP hand on the cells themselves and not only their values.
    [InlineData("ISREF(TAKE(A1:A3,1))", "TRUE")]
    [InlineData("ROW(DROP(A1:A3,1))", "2")]
    [InlineData("ROW(TAKE(A:A,-1))", "1048576")]
    [InlineData("SUM(TAKE(A1:C3,-2,1):C3)", "555")]
    [InlineData("ROWS(TAKE(A1:A3,99))", "3")]
    [InlineData("TAKE(TAKE(A1:B3,2),{1})", "#VALUE!")]
    // Several areas are joined area by area, and refused where only one can be meant.
    [InlineData("TEXTJOIN(\" \",,TOCOL((A1:B2,C1:C2),,TRUE))", "1 2 10 20 100 200")]
    [InlineData("SUM(VSTACK((A1:A3,C1)))", "106")]
    [InlineData("CHOOSECOLS((A1,B1),1)", "#REF!")]
    [InlineData("FILTER((A1,B1),TRUE)", "#REF!")]
    // One value at a time, also where the arguments themselves make several.
    [InlineData("SUM(VSTACK(INDIRECT({\"A1\";\"A2\"})))", "3")]
    // A blank cell stays blank on its way through, but COUNTA counts whatever an array holds.
    [InlineData("ISBLANK(INDEX(VSTACK(E1,A1),1))", "TRUE")]
    [InlineData("COUNTA(HSTACK(E1:E2,A1:A2))", "4")]
    // What is missing is #N/A unless something is given to fill in.
    [InlineData("INDEX(VSTACK(A1:B1,A2),2,2)", "#N/A")]
    [InlineData("INDEX(EXPAND(A1:A2,3,,\"x\"),3)", "x")]
    [InlineData("ISBLANK(INDEX(EXPAND(A1:A2,3,,),3))", "TRUE")]
    [InlineData("EXPAND(A1:A2,3,,A1:A2)", "#VALUE!")]
    [InlineData("EXPAND(A1:A2,1)", "#VALUE!")]
    [InlineData("EXPAND(A1,1048577)", "#NUM!")]
    // A row as long as the vector is not filled up.
    [InlineData("COLUMNS(WRAPROWS(A1:A3,5))", "3")]
    [InlineData("INDEX(WRAPROWS(A1:A3,2),2,2)", "#N/A")]
    [InlineData("INDEX(WRAPCOLS(A1:A3,2,0),2,2)", "0")]
    [InlineData("WRAPROWS(A1:A3,0)", "#NUM!")]
    [InlineData("WRAPROWS(A1:B3,2)", "#VALUE!")]
    // Columns by number, from either end.
    [InlineData("SUM(CHOOSECOLS(A1:C3,-1,1))", "606")]
    [InlineData("CHOOSECOLS(A1:C3,4)", "#VALUE!")]
    [InlineData("CHOOSECOLS(A1:C3,0)", "#VALUE!")]
    // A function whose result is an array says so also where that has one element.
    [InlineData("TYPE(CHOOSECOLS(7,1))", "64")]
    [InlineData("TYPE(TRANSPOSE(1))", "1")]
    [InlineData("INDEX(SORTBY(A1:A3,5),1)", "1")]
    [InlineData("SORTBY({10,20,30},1,1,{3,2,1},1)", "#VALUE!")]
    [InlineData("UNIQUE({1;1},,TRUE)", "#CALC!")]
    [InlineData("DROP(A1:A3,3)", "#CALC!")]
    public void ArraysAreTakenApartAndPutTogether(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula));

    [Theory]
    [InlineData("SUM(MAP(A1:A3,LAMBDA(x,x*2)))", "12")]
    // The lambda gets the cell, so a range can begin in it.
    [InlineData("TEXTJOIN(\" \",,MAP(A1:A3,LAMBDA(x,SUM(x:C3))))", "666 555 333")]
    [InlineData("SUM(MAP(A:A,LAMBDA(x,x+1)))", "1048582")]
    // The longest argument counts, and what a shorter one lacks is #N/A.
    [InlineData("INDEX(MAP({1,2},{3},LAMBDA(a,b,a+b)),2)", "#N/A")]
    [InlineData("MAP(1,{2},LAMBDA(a,b,a+b))", "3")]
    [InlineData("MAP(1,2,LAMBDA(a,b,a+b))", "#VALUE!")]
    [InlineData("MAP((A1,B1),LAMBDA(a,a))", "#VALUE!")]
    [InlineData("MAP(NA(),LAMBDA(v,1))", "#N/A")]
    [InlineData("MAP(A1:A3,LAMBDA(a,b,a))", "#VALUE!")]
    // One value for a row or a column.
    [InlineData("TEXTJOIN(\" \",,BYROW(A1:C3,LAMBDA(r,SUM(r))))", "111 222 333")]
    [InlineData("TEXTJOIN(\" \",,BYCOL(A1:C3,LAMBDA(c,MAX(c))))", "3 30 300")]
    [InlineData("BYROW(A1:C3,LAMBDA(r,r))", "#CALC!")]
    [InlineData("BYROW(NA(),1)", "#N/A")]
    [InlineData("BYROW(1,NA())", "#VALUE!")]
    [InlineData("SUM(MAKEARRAY(2,3,LAMBDA(r,c,r*c)))", "18")]
    [InlineData("MAKEARRAY(,1,LAMBDA(r,c,r))", "1")]
    [InlineData("MAKEARRAY(0,1,LAMBDA(r,c,r))", "#VALUE!")]
    // REDUCE hands on whatever the lambda made of it, SCAN one value for each step.
    [InlineData("REDUCE(0,A1:A3,LAMBDA(a,b,a+b))", "6")]
    [InlineData("REDUCE(,{5,2},LAMBDA(a,x,a+1))", "6")]
    [InlineData("REDUCE(1/0,{1,2},LAMBDA(a,b,b))", "2")]
    [InlineData("ISREF(REDUCE(,A1:A2,LAMBDA(a,x,a)))", "TRUE")]
    [InlineData("SUM(REDUCE({1,2},{1,2},LAMBDA(a,b,a+b)))", "9")]
    [InlineData("ROWS(REDUCE(0,SEQUENCE(5),LAMBDA(a,b,VSTACK(a,b))))", "6")]
    [InlineData("TEXTJOIN(\" \",,SCAN(0,A1:A3,LAMBDA(a,b,a+b)))", "1 3 6")]
    [InlineData("INDEX(SCAN(,{5,2;3,4},LAMBDA(a,x,a+1)),2,2)", "8")]
    [InlineData("SCAN(0,{1,2},LAMBDA(a,b,{1,2}))", "#CALC!")]
    [InlineData("LET(add,LAMBDA(a,b,a+b),add(1,2))", "3")]
    [InlineData("LAMBDA(x,x+1)", "#CALC!")]
    public void LambdasAreCalledWithWhatStandsThere(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula));

    /// <summary>
    /// What a cell with the formula shows, in its first cell where it fills several. A1:C3 hold
    /// 1, 2, 3 and ten and a hundred times that; column E is empty.
    /// </summary>
    private static string Evaluate(string formula)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        for (int row = 1; row <= 3; row++)
        {
            sheet[row, 1] = row;
            sheet[row, 2] = row * 10;
            sheet[row, 3] = row * 100;
        }

        sheet.Cell("H1").SetFormula(formula);
        sheet.Workbook.Calculate();
        return sheet["H1"].ToString();
    }
}
