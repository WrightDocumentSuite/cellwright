using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Dates where Excel does not count the way a calendar does: before March 1900, in the calendar
/// that begins in 1904, around the end of February and between two days.
/// </summary>
/// <remarks>
/// The expected values are what Excel 16.0 stored in its own workbooks. More of them stand in
/// <c>excel-array-formulas.jsonl</c>.
/// </remarks>
public sealed class CalendarRuleTests
{
    [Theory]
    // The 29th of February 1900 that never was: day 60, a Wednesday like the day before.
    [InlineData("TEXT(60,\"yyyy-mm-dd\")", "1900-02-29")]
    [InlineData("DATE(1900,2,29)", "60")]
    [InlineData("DATE(1900,3,1)", "61")]
    [InlineData("DAY(60)", "29")]
    [InlineData("MONTH(60)", "2")]
    [InlineData("DAY(0)", "0")]
    [InlineData("MONTH(0)", "1")]
    [InlineData("YEAR(0)", "1900")]
    [InlineData("WEEKDAY(1)", "1")]
    [InlineData("WEEKDAY(60)", "4")]
    [InlineData("WEEKDAY(61)", "5")]
    // Whole months do not know that day.
    [InlineData("EDATE(31,1)", "59")]
    [InlineData("EDATE(60,0)", "59")]
    [InlineData("EDATE(60,1)", "89")]
    [InlineData("EOMONTH(1,1)", "59")]
    [InlineData("EOMONTH(61,-1)", "59")]
    [InlineData("EDATE(32,-1)", "1")]
    [InlineData("EDATE(31,-1)", "#NUM!")]
    [InlineData("EDATE(0,-1)", "#NUM!")]
    // Days are counted in sixteen bits.
    [InlineData("DATE(1900,1,45000)", "32767")]
    [InlineData("DATE(1899,1,1)", "693598")]
    [InlineData("DATE(-1,1,1)", "#NUM!")]
    [InlineData("DATE(10000,1,1)", "#NUM!")]
    // DATEDIF over the end of a month and over a leap day.
    [InlineData("DATEDIF(DATE(2023,1,31),DATE(2023,3,1),\"MD\")", "-2")]
    [InlineData("DATEDIF(DATE(2020,2,29),DATE(2021,3,1),\"YD\")", "0")]
    [InlineData("DATEDIF(DATE(2020,12,31),DATE(2024,3,1),\"YD\")", "61")]
    [InlineData("DATEDIF(DATE(2020,1,31),DATE(2028,1,30),\"YD\")", "365")]
    [InlineData("DATEDIF(DATE(2020,2,29),DATE(2021,2,28),\"Y\")", "0")]
    [InlineData("DATEDIF(DATE(2020,2,1),DATE(2020,1,1),\"D\")", "#NUM!")]
    // Two ways to make every month thirty days long.
    [InlineData("DAYS360(DATE(2020,2,29),DATE(2020,8,31))", "180")]
    [InlineData("DAYS360(DATE(2020,2,29),DATE(2020,8,31),TRUE)", "181")]
    [InlineData("ROUND(YEARFRAC(DATE(2019,2,28),DATE(2019,8,31),0)*360,9)", "181")]
    [InlineData("ROUND(YEARFRAC(DATE(2024,2,29),DATE(2024,3,31),0)*360,9)", "31")]
    [InlineData("YEARFRAC(59,60,0)*360", "-1")]
    public void DatesCountAsExcelCountsThem(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula, ExcelDateSystem.Date1900));

    [Theory]
    [InlineData("DATE(1904,1,1)", "0")]
    [InlineData("DATE(1903,13,1)", "0")]
    [InlineData("DATE(1904,0,32)", "#NUM!")]
    [InlineData("EDATE(0,-1)", "-31")]
    [InlineData("EDATE(0,-12)", "-365")]
    [InlineData("EOMONTH(0,-1)", "-1")]
    [InlineData("WEEKDAY(0)", "6")]
    [InlineData("ROUND(YEARFRAC(DATE(2024,2,29),DATE(2024,3,31),0)*360,9)", "30")]
    public void TheCalendarOf1904HasRulesOfItsOwn(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula, ExcelDateSystem.Date1904));

    /// <summary>What reads a date or a time off a number rounds to the second; what counts days drops the time.</summary>
    [Theory]
    [InlineData("DAY(1.999999)", "2")]
    [InlineData("HOUR(0.999999)", "0")]
    [InlineData("MINUTE(0.4999999)", "0")]
    [InlineData("HOUR(0.4999999)", "12")]
    [InlineData("SECOND(0.9999999)", "0")]
    [InlineData("WEEKDAY(1.999999)", "2")]
    [InlineData("WEEKNUM(7.999999)", "1")]
    [InlineData("EDATE(1.999999,0)", "1")]
    [InlineData("DAYS(2.999999,1)", "1")]
    [InlineData("DATEDIF(31.999999,60,\"d\")", "29")]
    [InlineData("VALUE(\"1:30\")", "0.0625")]
    [InlineData("TIMEVALUE(\"1:30\")", "0.0625")]
    public void TimesRoundToTheSecond(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula, ExcelDateSystem.Date1900));

    /// <summary>Not among the recorded answers of Excel, which would be wrong with the next year.</summary>
    [Theory]
    [InlineData("4/3", 4, 3, 0)]
    [InlineData("1/13", 1, 13, 0)]
    [InlineData("12/31", 12, 31, 0)]
    [InlineData("01/2", 1, 2, 0)]
    [InlineData("6-29", 6, 29, 0)]
    [InlineData("15 - Jul", 7, 15, 0)]
    [InlineData("01 / Nov", 11, 1, 0)]
    [InlineData("28Dec", 12, 28, 0)]
    [InlineData("30  January", 1, 30, 0)]
    [InlineData("28/February", 2, 28, 0)]
    [InlineData("5/5 1 PM", 5, 5, 13)]
    [InlineData("5/5  1:30", 5, 5, 1.5)]
    [InlineData("1:30 PM 5/5", 5, 5, 13.5)]
    [InlineData("1:60 5/5", 5, 5, 2)]
    [InlineData("5/5 100:00", 5, 5, 100)]
    [InlineData("9999:00 5/5", 5, 5, 9999)]
    public void ADateWithoutAYearIsOfThisYear(string text, int month, int day, double hours)
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        double expected = new DateTime(DateTime.Today.Year, month, day).ToOADate() + hours / 24;
        sheet["A1"] = expected;
        sheet["B1"] = text;
        sheet.Cell("C1").SetFormula("B1*1");
        sheet.Cell("C2").SetFormula("VALUE(B1)=A1");
        sheet.Cell("C3").SetFormula("COUNTIF(A1:A1,B1)");
        book.Calculate();

        Assert.Equal(expected, sheet["C1"].GetNumber(), 1e-9);
        Assert.True(sheet["C2"].GetBoolean());
        Assert.Equal(1, sheet["C3"].GetNumber());
    }

    /// <summary>Which text is a time, and that its seconds have three decimals and no more.</summary>
    [Theory]
    [InlineData("ROUND(VALUE(\"0:0:3.4994\")*86400000,6)", "3499")]
    [InlineData("ROUND(VALUE(\"0:0:3.4995\")*86400000,6)", "3500")]
    [InlineData("SECOND(\"1:2:3.4999\")", "4")]
    [InlineData("VALUE(\"23:59:59.9995\")", "1")]
    [InlineData("TIMEVALUE(\"23:59:59.9995\")", "0")]
    [InlineData("DATEVALUE(\"2024-01-01 23:59:59.9995\")=DATE(2024,1,2)", "TRUE")]
    [InlineData("ROUND(VALUE(\"1:2.\")*86400,6)", "3720")]
    [InlineData("ROUND(VALUE(\"1:2.5\")*86400,6)", "62.5")]
    [InlineData("ROUND(VALUE(\"1:2.5:\")*86400,6)", "62.5")]
    [InlineData("ROUND(VALUE(\"1:2.5 AM\")*86400,6)", "62.5")]
    [InlineData("HOUR(\"1:15 PM.\")", "13")]
    [InlineData("HOUR(\"1:15 P.\")", "13")]
    [InlineData("HOUR(\"12 AM.\")", "0")]
    [InlineData("HOUR(\"1:15 P.M.\")", "#VALUE!")]
    [InlineData("HOUR(\"1:2: AM\")", "#VALUE!")]
    [InlineData("HOUR(\"1:2. AM\")", "#VALUE!")]
    [InlineData("HOUR(\"1:2:3. AM\")", "#VALUE!")]
    [InlineData("VALUE(\"2024\u5E741\u67082\u65E5\")=DATE(2024,1,2)", "TRUE")]
    [InlineData("VALUE(\"2024\u5E741\u67082\u65E5 12:30\")", "#VALUE!")]
    public void TimesAreReadFromTextAsExcelReadsThem(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula, ExcelDateSystem.Date1900));

    /// <summary>Half way between two seconds the last digits decide, and Excel 16.0 (build 20326) goes either way.</summary>
    [Theory]
    [InlineData("SECOND(0.5/86400)", "1")]
    [InlineData("SECOND(1777.5/86400)", "37")]
    [InlineData("SECOND(3659.5/86400)", "59")]
    [InlineData("MINUTE(3659.5/86400)", "0")]
    [InlineData("SECOND(8885.5/86400)", "5")]
    [InlineData("SECOND(39094.5/86400)", "35")]
    [InlineData("SECOND(72857.5/86400)", "17")]
    [InlineData("SECOND(45000.0000405091)", "3")]
    [InlineData("SECOND(45000.0205730324)", "38")]
    [InlineData("SECOND(2958465.8432581)", "17")]
    [InlineData("SECOND(2958465.00004051)", "4")]
    public void HalfASecondIsRoundedAsExcelRoundsIt(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula, ExcelDateSystem.Date1900));

    [Theory]
    [InlineData("TIME(25,0,0)=1/24", "TRUE")]
    [InlineData("TIME(1,-60,0)", "0")]
    [InlineData("TIME(1,-5,0)=55/1440", "TRUE")]
    [InlineData("TIME(0,5,-0.5)=299/86400", "TRUE")]
    [InlineData("TIME(0,5,59.9)=359/86400", "TRUE")]
    [InlineData("TIME(0,0,32767)=32767/86400", "TRUE")]
    [InlineData("TIME(32767,0,-32769)=57967/86400", "TRUE")]
    [InlineData("TIME(0,0,32768)", "#NUM!")]
    [InlineData("TIME(0,0,-1)", "#NUM!")]
    [InlineData("TIME(1,-60,-0.1)", "#NUM!")]
    [InlineData("TIME(40000,\"x\",0)", "#VALUE!")]
    public void TimeTakesPartsThatDoNotFit(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula, ExcelDateSystem.Date1900));

    /// <summary>A time in a cell is the number that a formula gets for it, down to the last digit.</summary>
    [Theory]
    [InlineData(ExcelDateSystem.Date1900)]
    [InlineData(ExcelDateSystem.Date1904)]
    public void ATimeInACellEqualsTheSameTimeInAFormula(ExcelDateSystem system)
    {
        Workbook book = Workbook.Create();
        book.DateSystem = system;
        Worksheet sheet = book.Sheets.Add("S");
        DateTime dayZero = system == ExcelDateSystem.Date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 31);
        for (int minute = 0; minute < 1440; minute++)
            sheet[minute + 1, 1] = dayZero.AddMinutes(minute);

        Assert.Equal(1440, sheet.Evaluate("SUM(--(A1:A1440=TIME(0,ROW(A1:A1440)-1,0)))", "C1").GetNumber());
        Assert.Equal(1440, sheet.Evaluate("SUM(--(A1:A1440=(ROW(A1:A1440)-1)/1440))", "C1").GetNumber());
        Assert.True(sheet.Evaluate("VALUE(\"8:30\")=TIME(8,30,0)", "C1").GetBoolean());
        Assert.Equal(511, sheet.Evaluate("MATCH(TIME(8,30,0),A1:A1440,0)", "C1").GetNumber());
        Assert.Equal(8.5, sheet.Evaluate("(A1021-A511)*24", "C1").GetNumber());
    }

    private static string Evaluate(string formula, ExcelDateSystem system)
    {
        Workbook book = Workbook.Create();
        book.DateSystem = system;
        CellValue value = book.Sheets.Add("S").Evaluate(formula, "A1");
        return value.Kind is CellValueKind.DateTime or CellValueKind.TimeSpan
            ? value.ToSerialNumber(system).ToString(System.Globalization.CultureInfo.InvariantCulture)
            : value.ToString();
    }
}
