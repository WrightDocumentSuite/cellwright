using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// The Excel behaviours that separate a working engine from an almost-working one: blank
/// handling, the ordering of types in comparisons, rounding direction and error propagation.
/// </summary>
public sealed class SemanticsTests
{
    private static CellValue Eval(string formula)
    {
        var book = Workbook.Create();
        book.Sheets.Add("S");
        return book.Evaluate(formula);
    }

    private static CellValue EvalOnSheet(Action<Worksheet> arrange, string formula, string origin = "Z1")
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        arrange(sheet);
        return sheet.Evaluate(formula, origin);
    }

    [Theory]
    [InlineData("1+1", 2.0)]
    [InlineData("2*3", 6.0)]
    [InlineData("7/2", 3.5)]
    [InlineData("2^10", 1024.0)]
    [InlineData("-2^2", 4.0)]
    [InlineData("10%", 0.1)]
    [InlineData("1+2*3", 7.0)]
    [InlineData("(1+2)*3", 9.0)]
    [InlineData("2^3^2", 64.0)]
    public void Arithmetic_FollowsExcelPrecedence(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 10);
    }

    [Theory]
    [InlineData("\"1\"+1", 2.0)]
    [InlineData("TRUE+1", 2.0)]
    [InlineData("\"1.5\"*2", 3.0)]
    [InlineData("\"50%\"+0", 0.5)]
    public void TextAndLogicals_CoerceInArithmetic(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 10);
    }

    [Theory]
    [InlineData("\"a\"&\"b\"", "ab")]
    [InlineData("1&2", "12")]
    [InlineData("TRUE&\"\"", "TRUE")]
    [InlineData("1.5&\"\"", "1.5")]
    public void Concatenation_UsesGeneralFormatting(string formula, string expected)
    {
        Assert.Equal(expected, Eval(formula).GetText());
    }

    [Fact]
    public void BlankCells_ActAsZeroOrEmptyText()
    {
        Assert.Equal(1.0, EvalOnSheet(static _ => { }, "A1+1").GetNumber());
        Assert.True(EvalOnSheet(static _ => { }, "A1=0").GetBoolean());
        Assert.True(EvalOnSheet(static _ => { }, "A1=\"\"").GetBoolean());
        Assert.True(EvalOnSheet(static _ => { }, "ISBLANK(A1)").GetBoolean());
        Assert.False(EvalOnSheet(static s => s["A1"] = "", "ISBLANK(A1)").GetBoolean());
    }

    [Theory]
    [InlineData("COS(\"\")")]
    [InlineData("ASINH(\"\")")]
    [InlineData("\"\"*\"1\"")]
    [InlineData("1+\"  \"")]
    [InlineData("VALUE(\"\")")]
    [InlineData("ROUND(1,\"\")")]
    public void EmptyText_IsNotNumeric(string formula)
    {
        Assert.Equal(ExcelError.Value, Eval(formula).GetError());
    }

    [Fact]
    public void NumericArguments_DistinguishFormulaTextFromMissingCells()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("A1").SetFormula("\"\"");
        sheet.Cell("B1").SetFormula("COS(A1)");
        sheet.Cell("B2").SetFormula("COS(A2)");
        sheet.Cell("B3").SetFormula("-A1");
        sheet.Cell("B4").SetFormula("SUM(A1:A2)");
        sheet.Cell("B5").SetFormula("A1&\"x\"");
        sheet.Cell("B6").SetFormula("\" 12.5% \"+1");
        sheet.Cell("B7").SetFormula("VALUE(A2)");
        sheet.Cell("B8").SetFormula("COUNT(2,\"A\",\"\",#REF!,#DIV/0!)");

        book.Calculate();

        Assert.Equal(ExcelError.Value, sheet["B1"].GetError());
        Assert.Equal(1, sheet["B2"].GetNumber());
        Assert.Equal(ExcelError.Value, sheet["B3"].GetError());
        Assert.Equal(0, sheet["B4"].GetNumber());
        Assert.Equal("x", sheet["B5"].GetText());
        Assert.Equal(1.125, sheet["B6"].GetNumber());
        Assert.Equal(0, sheet["B7"].GetNumber());
        Assert.Equal(1, sheet["B8"].GetNumber());
    }

    [Theory]
    [InlineData("1<\"a\"", true)]        // Numbers sort before text.
    [InlineData("\"a\"<TRUE", true)]     // Text sorts before logicals.
    [InlineData("\"a\"=\"A\"", true)]    // Text comparison ignores case.
    [InlineData("EXACT(\"a\",\"A\")", false)]
    [InlineData("FALSE<TRUE", true)]
    public void Comparisons_UseExcelTypeOrdering(string formula, bool expected)
    {
        Assert.Equal(expected, Eval(formula).GetBoolean());
    }

    [Theory]
    [InlineData("ROUND(2.5,0)", 3.0)]      // Away from zero, not banker's rounding.
    [InlineData("ROUND(-2.5,0)", -3.0)]
    [InlineData("ROUND(1.005,2)", 1.01)]
    [InlineData("ROUNDUP(1.001,2)", 1.01)]
    [InlineData("ROUNDUP(1.1,2)", 1.1)]
    [InlineData("ROUNDDOWN(0.29,2)", 0.29)]
    [InlineData("TRUNC(-0.29,2)", -0.29)]
    [InlineData("ROUNDDOWN(1.999,2)", 1.99)]
    [InlineData("TRUNC(-1.9)", -1.0)]
    [InlineData("INT(-1.9)", -2.0)]
    [InlineData("MOD(-3,2)", 1.0)]        // MOD takes the divisor's sign.
    [InlineData("MOD(3,-2)", -1.0)]
    public void Rounding_MatchesExcel(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 10);
    }

    [Theory]
    [InlineData("FLOOR(3.8,0.2)", 3.8)]
    [InlineData("CEILING(-3.8,0.2)", -3.8)]
    [InlineData("FLOOR.MATH(0.3,0.1)", 0.3)]
    [InlineData("CEILING.MATH(-1.1,-0.0999999999999996,1)", -1.1)]
    [InlineData("FLOOR.MATH(-3.8,0.2,1)", -3.8)]
    [InlineData("CEILING.PRECISE(3.1,3.09999999999999)", 3.1)]
    [InlineData("FLOOR.PRECISE(0.3,0.1)", 0.3)]
    [InlineData("CEILING.MATH(1+1E-14,1)", 2)]
    [InlineData("FLOOR.MATH(1-1E-15,1)", 0)]
    [InlineData("CEILING.MATH(1E-15,1)", 1)]
    [InlineData("FLOOR.MATH(-1E-15,1)", -1)]
    [InlineData("FLOOR(0,0)", 0)]
    [InlineData("CEILING(1,0)", 0)]
    [InlineData("FLOOR.MATH(-1,0)", 0)]
    [InlineData("FLOOR.PRECISE(1,0)", 0)]
    public void RoundingToMultiples_RespectsSignAndSignificantDigits(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 12);
    }

    [Theory]
    [InlineData("ROUND(8.4454801128564974,12)", 8.445480112856)]
    [InlineData("SUM({8.4454801128564974,0})", 8.44548011285649)]
    [InlineData("0.00000000012345678901234569", 1.23456789012345E-10)]
    [InlineData("-1.234567890123456E+19", -1.23456789012345E+19)]
    [InlineData("1.234567890123456E-27", 1.23456789012345E-27)]
    [InlineData("1234567890123456789.121", 1.23456789012345E18)]
    [InlineData("9.9999999999999999", 9.99999999999999)]
    [InlineData("0000123456789012345690", 1.23456789012345E17)]
    public void NumericLiterals_KeepTheFirstFifteenSignificantDigits(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber());
    }

    [Theory]
    [InlineData(939.0138241923374, 939.013824192337)]
    [InlineData(853.6489310839429, 853.648931083943)]
    [InlineData(8.445480112856497, 8.445480112857)]
    public void Round_UsesTheFifteenSignificantDigitsOfTheStoredDouble(double number, double expected)
    {
        Assert.Equal(expected, EvalOnSheet(s => s["A1"] = number, "ROUND(A1,12)").GetNumber());
    }

    [Fact]
    public void RightTailQuantile_RetainsTheDigitsUsedByRound()
    {
        Assert.Equal(8.445480112857, Eval("ROUND(CHISQ.INV.RT(2/15,5),12)").GetNumber());
    }

    [Theory]
    [InlineData(10, 939.013824192337)]
    [InlineData(11, 853.648931083943)]
    public void AggregateVariance_PreservesTheExcelRoundingBoundary(int code, double expected)
    {
        double[] values = [15, 77, 30, 28, 31, 96, 77, 53, 34, 138d / 11, 91];
        CellValue result = EvalOnSheet(sheet =>
        {
            for (int i = 0; i < values.Length; i++)
                sheet[i + 1, 1] = values[i];
        }, $"ROUND(AGGREGATE({code},4,A1:A11),12)");
        Assert.Equal(expected, result.GetNumber());
    }

    [Fact]
    public void Variance_ProtectsSmallDifferencesOnALargeOffset()
    {
        static void Arrange(Worksheet sheet)
        {
            sheet["A1"] = 10000000001d;
            sheet["A2"] = 10000000002d;
            sheet["A3"] = 10000000003d;
        }

        Assert.Equal(1d, EvalOnSheet(Arrange, "VAR.S(A1:A3)").GetNumber());
        Assert.Equal(2d / 3, EvalOnSheet(Arrange, "VAR.P(A1:A3)").GetNumber());
    }

    [Theory]
    [InlineData("FLOOR(1,0)", ExcelError.DivisionByZero)]
    [InlineData("FLOOR(-1,0)", ExcelError.DivisionByZero)]
    [InlineData("1/0", ExcelError.DivisionByZero)]
    [InlineData("MOD(1,0)", ExcelError.DivisionByZero)]
    [InlineData("\"x\"+1", ExcelError.Value)]
    [InlineData("SQRT(-1)", ExcelError.Number)]
    [InlineData("LOG(0)", ExcelError.Number)]
    [InlineData("NOSUCHFUNC(1)", ExcelError.Name)]
    [InlineData("UnknownName", ExcelError.Name)]
    [InlineData("NA()", ExcelError.NotAvailable)]
    public void Errors_UseTheRightCode(string formula, ExcelError expected)
    {
        Assert.Equal(expected, Eval(formula).GetError());
    }

    [Fact]
    public void Errors_PropagateThroughOperatorsButNotThroughIfError()
    {
        Assert.Equal(ExcelError.DivisionByZero, Eval("1/0+1").GetError());
        Assert.Equal("caught", Eval("IFERROR(1/0,\"caught\")").GetText());
        Assert.Equal(5.0, Eval("IFERROR(5,\"caught\")").GetNumber());
        Assert.True(Eval("ISERROR(1/0)").GetBoolean());
        Assert.False(Eval("ISERR(NA())").GetBoolean());
        Assert.True(Eval("ISNA(NA())").GetBoolean());
    }

    [Fact]
    public void IfChoosesOneBranch_AndDiscardsErrorsFromTheOther()
    {
        Assert.Equal(0.0, EvalOnSheet(static s => s["A1"] = 0, "IF(A1=0,0,1/A1)").GetNumber());
    }

    [Fact]
    public void TextResultsBeyondTheCellLimit_BecomeValueError()
    {
        Assert.Equal(ExcelError.Value, Eval("REPT(\"ab\",20000)").GetError());
    }

    [Fact]
    public void WholeColumnReferences_ClampToTheUsedRange()
    {
        CellValue sum = EvalOnSheet(
            static sheet =>
            {
                sheet["A1"] = 1;
                sheet["A2"] = 2;
                sheet["A3"] = 3;
            },
            "SUM(A:A)");

        Assert.Equal(6.0, sum.GetNumber());
    }

    /// <summary>
    /// Excel's answers to a range for the type of <c>MATCH</c>: one key goes by the cell in line
    /// with the formula, and without a number there it is <c>#REF!</c>. Several go by the first cell.
    /// </summary>
    [Theory]
    [InlineData("MATCH(2.5,A1:A5,B1:B5)", "#N/A", "2", "#REF!", "#REF!", "#REF!")]
    [InlineData("MATCH(2.5,A1:A5,B1:B2)", "#N/A", "2", "#REF!", "#REF!", "#REF!")]
    [InlineData("MATCH(2.5,A1:A5,B2:C2)", "#REF!", "#REF!", "#REF!", "#REF!", "#REF!")]
    [InlineData("MATCH(2.5,A1:A5,B3)", "#REF!", "#REF!", "#REF!", "#REF!", "#REF!")]
    [InlineData("MATCH(2.5,A1:A5,NA())", "#N/A", "#N/A", "#N/A", "#N/A", "#N/A")]
    [InlineData("SUM(IFNA(MATCH({2.5,3},A1:A5,B1:B5),9))", "18", "18", "18", "18", "18")]
    [InlineData("SUM(AGGREGATE({14,15},6,A1:A5,A2:A3))", "6", "6", "6", "6", "6")]
    public void ARangeForTheTypeOfMatchIsOneCellOfIt(string formula, params string[] expected)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        for (int row = 1; row <= 5; row++)
            sheet[row, 1] = row;
        sheet["B1"] = -1000;
        sheet["B2"] = 300;
        sheet["B3"] = "x";
        sheet.Cell("B4").SetFormula("1/0");
        sheet.Workbook.Calculate();
        Assert.Equal(expected, new[] { "T1", "T2", "T3", "T4", "T14" }.Select(cell => sheet.Evaluate(formula, cell).ToString()));
    }

    [Fact]
    public void ImplicitIntersection_PicksTheFormulaRowOrColumn()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = 10;
        sheet["A2"] = 20;
        sheet["A3"] = 30;

        // Asked for one value, a formula sitting in row 2 sees A2 of the whole column range.
        Assert.Equal(20.0, sheet.Evaluate("@A1:A3", "B2").GetNumber());
        Assert.Equal(ExcelError.Value, sheet.Evaluate("@A1:A3", "B9").GetError());

        // Without the sign it would fill three cells, and the answer is what its own would show.
        Assert.Equal(10.0, sheet.Evaluate("A1:A3", "B2").GetNumber());
        Assert.Equal(10.0, sheet.Evaluate("A1:A3", "B9").GetNumber());
    }

    [Fact]
    public void AggregatesSkipTextInRangesButConvertLiterals()
    {
        Assert.Equal(1.0, Eval("SUM(TRUE)").GetNumber());
        Assert.Equal(3.0, Eval("SUM(\"1\",2)").GetNumber());

        CellValue fromRange = EvalOnSheet(
            static sheet =>
            {
                sheet["A1"] = 1;
                sheet["A2"] = "text";
                sheet["A3"] = true;
            },
            "SUM(A1:A3)");
        Assert.Equal(1.0, fromRange.GetNumber());
    }

    [Fact]
    public void CountFamily_DistinguishesBlanksFromEmptyText()
    {
        static void Arrange(Worksheet sheet)
        {
            sheet["A1"] = 1;
            sheet["A2"] = "";
            sheet["A4"] = "text";
        }

        Assert.Equal(1.0, EvalOnSheet(Arrange, "COUNT(A1:A4)").GetNumber());
        Assert.Equal(3.0, EvalOnSheet(Arrange, "COUNTA(A1:A4)").GetNumber());
        Assert.Equal(2.0, EvalOnSheet(Arrange, "COUNTBLANK(A1:A4)").GetNumber());
    }

    [Fact]
    public void DatesRoundTripThroughSerialArithmetic()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = new DateTime(2026, 7, 24);

        Assert.Equal(2026.0, sheet.Evaluate("YEAR(A1)").GetNumber());
        Assert.Equal(7.0, sheet.Evaluate("MONTH(A1)").GetNumber());
        Assert.Equal(24.0, sheet.Evaluate("DAY(A1)").GetNumber());
        Assert.Equal(new DateTime(2026, 7, 31), sheet.Evaluate("EOMONTH(A1,0)").GetDateTime());
        Assert.Equal(1.0, sheet.Evaluate("A1+1-A1").GetNumber());
    }

    [Fact]
    public void Date1904System_ShiftsSerialsConsistently()
    {
        var book = Workbook.Create();
        book.DateSystem = ExcelDateSystem.Date1904;
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = new DateTime(2020, 1, 1);

        Assert.Equal(2020.0, sheet.Evaluate("YEAR(A1)").GetNumber());
        Assert.Equal(42_369.0, sheet.Evaluate("A1*1").GetNumber());
    }
}
