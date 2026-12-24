using Cellwright.Formulas.Functions;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Arguments no function was made for. Whatever they are, a function answers with a value or an
/// error: one bad formula must not stop the calculation of the workbook around it.
/// </summary>
public sealed class ExtremeArgumentTests
{
    [Theory]
    [InlineData("DATE(9999,12,32)", "#NUM!")]
    [InlineData("EDATE(2958465,1)", "#NUM!")]
    [InlineData("EOMONTH(2958465,1)", "#NUM!")]
    [InlineData("WORKDAY(2958465,1)", "#NUM!")]
    [InlineData("YEAR(1E+300)", "#NUM!")]
    [InlineData("WEEKDAY(-1)", "#NUM!")]
    [InlineData("REPT(\"ab\",1E9)", "#VALUE!")]
    [InlineData("COMBIN(1E9,5E8)", "#NUM!")]
    [InlineData("PERMUT(1E9,5E8)", "#NUM!")]
    [InlineData("FACTDOUBLE(1E9)", "#NUM!")]
    [InlineData("REPLACE(\"abc\",1E300,1,\"\")", "#VALUE!")]
    [InlineData("MID(\"abc\",2147483647,2147483647)", "")]
    [InlineData("LEFT(\"abc\",2147483647)", "abc")]
    [InlineData("SEQUENCE(1E9)", "#VALUE!")]
    [InlineData("OFFSET(A1,1E9,0)", "#REF!")]
    [InlineData("INDEX(A1:A3,1E9)", "#REF!")]
    [InlineData("DEC2BIN(1E9)", "#NUM!")]
    // No more than 127 decimals and 255 characters.
    [InlineData("LEN(FIXED(1,127))", "129")]
    [InlineData("FIXED(1,128)", "#VALUE!")]
    [InlineData("DOLLAR(1,1E+300)", "#VALUE!")]
    [InlineData("LEN(FIXED(1E+188))", "254")]
    [InlineData("FIXED(1E+189)", "#VALUE!")]
    [InlineData("LEN(FIXED(1E+251,,TRUE))", "255")]
    [InlineData("FIXED(1E+252,,TRUE)", "#VALUE!")]
    [InlineData("FIXED(1,-400)", "0")]
    [InlineData("FIXED(1E+300,-1E+300)", "0")]
    [InlineData("LEN(TEXT(1E+254,\"0\"))", "255")]
    [InlineData("TEXT(1E+255,\"0\")", "#VALUE!")]
    [InlineData("LEN(TEXT(REPT(\"a\",255),\"@\"))", "255")]
    [InlineData("TEXT(REPT(\"a\",256),\"@\")", "#VALUE!")]
    [InlineData("TEXT(1,REPT(\"0\",256))", "#VALUE!")]
    // Digits before the first and beyond the last a number can have.
    [InlineData("ROUND(1,-1E+300)", "0")]
    [InlineData("ROUNDUP(1.5,309)", "1.5")]
    [InlineData("ROUNDUP(1.5,-309)", "#NUM!")]
    [InlineData("ROUNDUP(1E+300,-308)", "1E+308")]
    [InlineData("ROUNDUP(0,-400)", "0")]
    [InlineData("ROUNDUP(1E-300,299)", "1E-299")]
    [InlineData("ROUNDDOWN(1,-400)", "0")]
    [InlineData("ROUNDDOWN(1.5,400)", "1.5")]
    [InlineData("TRUNC(1.5,1E+300)", "1.5")]
    public void WhatIsTooMuchIsAnError(string formula, string expected)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.Cell("B1").SetFormula(formula);
        sheet.Workbook.Calculate();
        Assert.Equal(expected, sheet["B1"].ToString());
    }

    /// <summary>
    /// Every function with the same impossible argument in all its places, as few and as many of
    /// them as it takes, and an ordinary formula at the end of the sheet that is computed after all.
    /// </summary>
    [Theory]
    [InlineData("1E+300")]
    [InlineData("-1E+300")]
    [InlineData("1E-300")]
    [InlineData("2958466")]
    [InlineData("2957004", ExcelDateSystem.Date1904)]
    [InlineData("0", ExcelDateSystem.Date1904)]
    [InlineData("4294967297")]
    [InlineData("-1")]
    [InlineData("\"\"")]
    [InlineData("A1:B2")]
    [InlineData("{1,\"x\";#N/A,1E+300}")]
    public void EveryFunctionAnswers(string argument, ExcelDateSystem dateSystem = ExcelDateSystem.Date1900)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.Workbook.DateSystem = dateSystem;
        sheet["A1"] = 1E+300;
        sheet["B2"] = "x";
        int row = 0;
        foreach (string name in FunctionRegistry.Names.Order(StringComparer.Ordinal))
        {
            FunctionDefinition function = FunctionRegistry.Resolve(name)!;
            int most = Math.Min(function.MaxArgs, Math.Max(function.MinArgs, 7));
            foreach (int count in new[] { function.MinArgs, most }.Distinct())
                sheet.Cell(++row, 5).SetFormula($"IFERROR(TYPE({name}({string.Join(',', Enumerable.Repeat(argument, count))})),16)");
        }

        sheet.Cell(++row, 5).SetFormula("1+1");
        sheet.Workbook.Calculate();

        Assert.Equal(2, sheet[row, 5].GetNumber());
        for (int i = 1; i < row; i++)
            Assert.True(sheet[i, 5].IsNumber, $"{sheet.Cell(i, 5).Formula} gives {sheet[i, 5]}");
    }
}
