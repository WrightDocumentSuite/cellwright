using System.Globalization;
using System.Text.Json;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// The annuity family and the discounted cash flow pair, against values Excel's own
/// documentation states for the same arguments.
/// </summary>
public sealed class FinancialFunctionTests
{
    private static CellValue Eval(string formula)
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = -70000;
        sheet["A2"] = 12000;
        sheet["A3"] = 15000;
        sheet["A4"] = 18000;
        sheet["A5"] = 21000;
        sheet["A6"] = 26000;
        return sheet.Evaluate(formula, "Z1");
    }

    [Theory]
    [InlineData("PMT(0.08/12,60,30000)", -608.29)]
    [InlineData("PMT(0.1/12,2*12,2000)", -92.29)]
    [InlineData("PV(0.08/12,12*20,500)", -59777.15)]
    [InlineData("FV(0.06/12,10,-200,-500,1)", 2581.40)]
    [InlineData("IPMT(0.1/12,1,3*12,8000)", -66.67)]
    [InlineData("PPMT(0.1/12,1,2*12,2000)", -75.62)]
    public void TheAnnuityFamilyAgreesWithExcel(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 2);
    }

    [Theory]
    [InlineData("NPER(0.12/12,-100,-1000,10000,1)", 59.6738657)]
    [InlineData("RATE(4*12,-200,8000)", 0.00770147)]
    [InlineData("NPV(0.1,-10000,3000,4200,6800)", 1188.443412)]
    [InlineData("IRR(A1:A6)", 0.0866309)]
    [InlineData("IRR(A1:A5)", -0.0212448)]
    public void TheSearchedRatesAgreeWithExcel(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 6);
    }

    /// <summary>
    /// A guess only says where to start looking. A venture that turns around late has a steeply
    /// negative rate over its first years, and the search has to reach it from the default start
    /// as readily as from a guess nearby.
    /// </summary>
    [Theory]
    [InlineData("IRR(A1:A6,-0.9)", 0.0866309)]
    [InlineData("IRR(A1:A6,10)", 0.0866309)]
    [InlineData("IRR(A1:A3,-0.1)", -0.4435069)]
    [InlineData("IRR(A1:A3)", -0.4435069)]
    public void TheGuessOnlyChoosesWhereToStartLooking(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 6);
    }

    /// <summary>
    /// A rate of zero is not a special case anybody writes on purpose, but it falls out of a
    /// spreadsheet often enough — an interest-free plan, a blank cell — and the compounding
    /// formulas divide by it, so each function needs its own straight-line answer.
    /// </summary>
    [Theory]
    [InlineData("PMT(0,10,1000)", -100.0)]
    [InlineData("PV(0,10,-100)", 1000.0)]
    [InlineData("FV(0,10,-100)", 1000.0)]
    [InlineData("NPER(0,-100,1000)", 10.0)]
    public void ARateOfZeroLeavesTheMoneyPilingUp(string formula, double expected)
    {
        Assert.Equal(expected, Eval(formula).GetNumber(), precision: 8);
    }

    /// <summary>
    /// Paying at the start of a period rather than the end earns a period less interest, and
    /// the very first payment earns none at all.
    /// </summary>
    [Fact]
    public void APaymentAtTheStartOfThePeriodCostsLess()
    {
        double atEnd = Eval("PMT(0.08/12,60,30000,0,0)").GetNumber();
        double atStart = Eval("PMT(0.08/12,60,30000,0,1)").GetNumber();
        Assert.True(Math.Abs(atStart) < Math.Abs(atEnd));

        Assert.Equal(0.0, Eval("IPMT(0.1/12,1,3*12,8000,0,1)").GetNumber(), precision: 10);
        Assert.Equal(Eval("PMT(0.1/12,3*12,8000,0,1)").GetNumber(), Eval("PPMT(0.1/12,1,3*12,8000,0,1)").GetNumber(), precision: 8);
    }

    /// <summary>Interest and principal are the two halves of one payment, period by period.</summary>
    [Fact]
    public void InterestAndPrincipalAddUpToThePayment()
    {
        double payment = Eval("PMT(0.09/12,36,15000)").GetNumber();
        for (int period = 1; period <= 36; period++)
        {
            double interest = Eval($"IPMT(0.09/12,{period},36,15000)").GetNumber();
            double principal = Eval($"PPMT(0.09/12,{period},36,15000)").GetNumber();
            Assert.Equal(payment, interest + principal, precision: 8);
        }
    }

    /// <summary>
    /// <c>NPV</c> discounts from the first period and <c>IRR</c> from the zeroth, so an outlay
    /// belongs inside the range of one and in front of the other. Stated that way the two agree.
    /// </summary>
    [Fact]
    public void NpvAtTheInternalRateComesToNothing()
    {
        double rate = Eval("IRR(A1:A6)").GetNumber();
        double present = Eval($"-70000+NPV({rate.ToString(System.Globalization.CultureInfo.InvariantCulture)},A2:A6)").GetNumber();
        Assert.Equal(0.0, present, precision: 6);
    }

    /// <summary>Values a range cannot offer a number for are passed over, not counted as zero.</summary>
    [Fact]
    public void NpvPassesOverWhatARangeCannotOffer()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = 100;
        sheet["A2"] = "note";
        sheet["A4"] = 200;

        Assert.Equal(
            sheet.Evaluate("NPV(0.1,100,200)", "Z1").GetNumber(),
            sheet.Evaluate("NPV(0.1,A1:A4)", "Z1").GetNumber(),
            precision: 8);
    }

    /// <summary>
    /// A rate next to nothing, as a difference of two percentages leaves it, and a term over which
    /// the growth is no number any more. Excel 16.0 (build 20326) answers both.
    /// </summary>
    [Theory]
    [InlineData("PMT(0.1-0.0999999999999999,10,1000)", -100.00000000000006)]
    [InlineData("PMT(1E-300,10,1000)", -100.00000000000001)]
    [InlineData("PMT(1E-12,10,1000)", -100.00000000055002)]
    [InlineData("PMT(1E-9,10,1000,500,1)", -150.00000017500003)]
    [InlineData("PMT(-1E-9,10,1000)", -99.99999944999999)]
    [InlineData("PMT(0.5,2000,1)", -0.5)]
    [InlineData("PMT(0.5,2000,1,1)", -0.5)]
    [InlineData("PMT(0.5,2000,1,0,1)", -0.3333333333333333)]
    [InlineData("PMT(0.05,-10,1000)", 79.50457496545668)]
    [InlineData("IPMT(1E-12,2,10,1000)", -9.000000000004502e-10)]
    [InlineData("IPMT(0.5,2000,2000,1)", -0.16666666666666666)]
    [InlineData("IPMT(0.0000001,2147483640,3000000000,1000)", -9.999999999999999e-05)]
    [InlineData("PPMT(1E-15,1,10,1000)", -99.99999999999956)]
    [InlineData("PPMT(0.0000001,2147483640,3000000000,1000)", -9.455548351485318e-42)]
    [InlineData("CUMIPMT(0.5,1E+300,1,1,10,0)", -5.0)]
    [InlineData("CUMPRINC(0.5,1700,1,1690,1700,0)", -0.9884389800561116)]
    [InlineData("CUMPRINC(1E-15,10,1000,1,2,0)", -199.99999999999923)]
    [InlineData("CUMIPMT(0.0000001,3000000000,1000,2147483640,2147483647,0)", -0.0007999999999999999)]
    [InlineData("CUMIPMT(0.1,3E+9,1000,2.5E+9,2.6E+9,0)", -10000000100.0)]
    [InlineData("PMT(-0.6,28.5,88,3,0)", -1.8000000002488297)]
    [InlineData("PMT(-0.99,10,1000,100,0)", -99.0)]
    [InlineData("PPMT(-0.99,1,10,88,3,0)", -90.09)]
    [InlineData("PPMT(-0.99,2,10,88,3,1)", -90.08999999999986)]
    [InlineData("PPMT(-0.99,28.5,28.5,88,3,0)", -9.009000000000036e-54)]
    [InlineData("PPMT(-0.6,28,28,11,4,0)", -1.621295865865065e-10)]
    [InlineData("IPMT(-0.6,1.5,28.5,88,3,1)", 81.83018012236806)]
    [InlineData("IPMT(-0.6,14.25,28.5,88,3,1)", -4.499271504009863)]
    [InlineData("IPMT(-0.99,2,28.5,88,3,1)", -206.90999999999954)]
    [InlineData("IPMT(-0.3,1,20000,88,3,1)", 0.0)]
    public void AnAnnuityKeepsItsDigitsAtTheEnds(string formula, double expected)
    {
        AssertClose(expected, formula);
    }

    /// <summary>Any type but zero is the start of the period, to all but the two that add periods up.</summary>
    [Theory]
    [InlineData("PMT(0.1,5,1000,200,2)", -269.5972517760859)]
    [InlineData("PMT(0.1,5,1000,200,-1)", -269.5972517760859)]
    [InlineData("PMT(0.1,5,1000,200,0.5)", -269.5972517760859)]
    [InlineData("FV(0.1,5,-100,1000,2)", -938.9489999999997)]
    [InlineData("PV(0.1,5,-100,1000,2)", -203.93477842422536)]
    [InlineData("NPER(0.1,-100,300,0,2)", 3.3412352360716455)]
    [InlineData("RATE(5,-100,300,0,2)", 0.3490344565614782)]
    public void AnyTypeButZeroIsTheStartOfThePeriod(string formula, double expected)
    {
        AssertClose(expected, formula);
    }

    /// <summary>Only the whole periods inside a span are added up.</summary>
    [Theory]
    [InlineData("CUMPRINC(0.1,10,1000,1.5,10,0)", -937.2546051174884)]
    [InlineData("CUMPRINC(0.1,10,1000,2,10,0)", -937.2546051174884)]
    [InlineData("CUMPRINC(0.1,10,1000,1.2,1.8,0)", 0.0)]
    [InlineData("CUMIPMT(0.1,10,1000,1.5,1.9,1)", 0.0)]
    [InlineData("CUMPRINC(0.09/12,360,125000,1,24,1)", -2705.313644133321)]
    [InlineData("CUMIPMT(0.09/12,360,125000,1,24,1)", -21253.67246836641)]
    [InlineData("CUMIPMT(0.1,10.5,1000,1,10,0)", -654.8691272684392)]
    public void ASpanCountsItsWholePeriods(string formula, double expected)
    {
        AssertClose(expected, formula);
    }

    /// <summary>
    /// The French depreciations over all their periods and by every basis, as Excel 16.0 (build
    /// 20326) answered. <c>{0}</c> in a formula counts the answers of its line from zero.
    /// </summary>
    [Fact]
    public void TheFrenchDepreciationsAgreeWithExcelPeriodByPeriod()
    {
        var differences = new List<string>();
        int asked = 0;
        foreach (JsonElement line in ArraySurvey.Lines("excel-depreciation.jsonl"))
        {
            Workbook book = Workbook.Create();
            if (line.TryGetProperty("date1904", out _))
                book.DateSystem = ExcelDateSystem.Date1904;
            Worksheet sheet = book.Sheets.Add("S");

            int number = 0;
            foreach (JsonElement expected in line.GetProperty("excel").EnumerateArray())
            {
                string formula = line.GetProperty("formula").GetString()!
                    .Replace("{0}", number++.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal);
                CellValue actual = sheet.Evaluate(formula, "A1");
                asked++;
                if (!ArraySurvey.IsSame(expected, actual))
                    differences.Add($"{formula}: expected {expected.GetRawText()}, got {actual}");
            }
        }

        Assert.True(differences.Count == 0, string.Join(Environment.NewLine, differences.Take(40)));
        Assert.Equal(1896, asked);
    }

    [Theory]
    [InlineData("AMORLINC(1000,39679,39813,100,8.99,0.1,1)", 100.0)]
    [InlineData("AMORLINC(1000,39679,39813,100,9.01,0.1,1)", 63.38797814207646)]
    [InlineData("AMORLINC(1000,39679,39813,100,0.5,0.1,1)", 100.0)]
    [InlineData("AMORLINC(1000,39679,39813,1000,1,0.1,1)", 0.0)]
    [InlineData("AMORLINC(1000,39679,39813,0,2147483648,0.1,1)", 0.0)]
    [InlineData("AMORLINC(1000,39679,39813,0,999999,0.000001,1)", 0.001)]
    [InlineData("AMORLINC(1000,39679,39813,0,1000001,0.000001,1)", 0.0)]
    [InlineData("AMORLINC(1000,39679,39813,0,2147483646,1E-300,1)", 1e-297)]
    [InlineData("AMORDEGRC(1000,39679,39813,900,0,0.2,1)", 100.0)]
    [InlineData("AMORDEGRC(1000,39679,39813,900,1,0.2,1)", 360.0)]
    [InlineData("AMORDEGRC(1000,39813,39813,601,1,0.2,1)", 240.0)]
    [InlineData("AMORDEGRC(100000,39813,39813,0,1,0.35,1)", 24938.0)]
    [InlineData("AMORDEGRC(1,39679,39813,0,2147483646,0.1,1)", 0.0)]
    [InlineData("AMORDEGRC(10000000000,39814,40100,500,9999997,0.0000001,1)", 205.0)]
    [InlineData("AMORDEGRC(10000000000,39814,40100,500,9999998,0.0000001,1)", 410425092.0)]
    [InlineData("AMORDEGRC(10000000000,39814,40100,0,9999999,0.0000001,1)", 410425092.0)]
    public void ADepreciationEndsWithTheLifeOfTheAsset(string formula, double expected)
    {
        AssertClose(expected, formula);
    }

    /// <summary>As close as the digits of a double allow after a few operations.</summary>
    private static void AssertClose(double expected, string formula)
    {
        double actual = Eval(formula).GetNumber();
        Assert.True(Math.Abs(actual - expected) <= 1e-9 * Math.Abs(expected), $"{formula}: expected {expected:R}, got {actual:R}");
    }

    [Theory]
    [InlineData("PMT(-1,10,1000)")]
    [InlineData("PMT(-0.5,2000,1)")]
    [InlineData("PMT(0,0,1000)")]
    [InlineData("CUMIPMT(0.1,10.5,1000,1,11,0)")]
    [InlineData("CUMPRINC(0.1,10.5,1000,1,10.9,0)")]
    [InlineData("CUMIPMT(0.1,10,1000,5.5,5.2,0)")]
    [InlineData("CUMIPMT(0.1,10,1000,1,10,0.999999)")]
    [InlineData("CUMIPMT(0.1,10,1000,1,10,1.5)")]
    [InlineData("AMORLINC(1000,39813,39679,100,0,0.1,1)")]
    [InlineData("AMORLINC(1000,39679,39813,2000,1,0.1,1)")]
    [InlineData("AMORLINC(0,39679,39813,0,1,0.1,1)")]
    [InlineData("AMORLINC(1000,39679,39813,100,-0.5,0.1,1)")]
    [InlineData("AMORDEGRC(1000,39679,39813,0,1,0.5,1)")]
    [InlineData("AMORDEGRC(1000,39813,39679,100,1,0.2,1)")]
    [InlineData("IPMT(0.1/12,0,12,1000)")]
    [InlineData("IPMT(0.1/12,13,12,1000)")]
    [InlineData("PPMT(0.1/12,13,12,1000)")]
    [InlineData("PPMT(-0.3,1,20000,88,3)")]
    [InlineData("IPMT(-0.3,1,20000,88,3)")]
    [InlineData("PPMT(-0.99,2,200,88,3)")]
    [InlineData("PMT(0.05,20,9E+307,9E+307)")]
    [InlineData("IPMT(0.017,2,2491.5,9E+307,9E+307)")]
    [InlineData("NPER(0,0,1000)")]
    [InlineData("NPER(0.1,-100,1000,-100000)")]
    [InlineData("IRR(A2:A6)")]
    [InlineData("RATE(0,-200,8000)")]
    public void ImpossibleArgumentsAreRefused(string formula)
    {
        Assert.Equal(ExcelError.Number, Eval(formula).GetError());
    }

    [Fact]
    public void ARateOfMinusOneHasNothingToDiscountBy()
    {
        Assert.Equal(ExcelError.DivisionByZero, Eval("NPV(-1,100,200)").GetError());
    }
}
