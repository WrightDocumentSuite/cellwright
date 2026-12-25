namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>YEARFRAC</c> and the day-count conventions behind it. The five bases are the shared
/// vocabulary of every securities function, which is why they live apart from the date
/// catalog: COUPDAYS and PRICE count days with exactly these rules.
/// </summary>
internal static class DayCountFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("YEARFRAC", 2, 3, YearFrac);
    }

    private static FormulaValue YearFrac(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!DateTimeFunctions.TryDay(context, args[0], out int start, out CellValue error) ||
            !DateTimeFunctions.TryDay(context, args[1], out int end, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return TryBasis(context, args, 2, out int basis, out error)
            ? FormulaValue.Number(YearFraction(Math.Min(start, end), Math.Max(start, end), basis, context.DateSystem))
            : FormulaValue.Scalar(error);
    }

    /// <summary>Reads the day count basis, 0 when it is left out. Only 0 to 4 will do, and not -0.5 either.</summary>
    internal static bool TryBasis(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int index, out int basis, out CellValue error)
    {
        basis = 0;
        double number = 0;
        error = CellValue.Blank;
        if (args.Length > index && !args[index].IsBlank && !Args.TryNumber(context, args[index], out number, out error))
            return false;

        if (number is < 0 or >= 5)
        {
            error = CellValue.Error(ExcelError.Number);
            return false;
        }

        basis = (int)number;
        return true;
    }

    /// <summary>
    /// Reads an argument as a day the way the functions of the Analysis ToolPak see it. In a workbook
    /// whose dates start in 1904 Excel hands them the day after the one given, so 30 August
    /// ends a month there and 31 August does not. The number of days between two dates stays the same.
    /// </summary>
    internal static bool TryDay(EvalContext context, in FormulaValue value, out DateTime day, out CellValue error)
    {
        if (!DateTimeFunctions.TryDate(context, value, out day, out error))
            return false;

        day = day.Date;
        if (context.DateSystem == ExcelDateSystem.Date1904 && day < DateTime.MaxValue.Date)
            day = day.AddDays(1);
        return true;
    }

    /// <summary>The day a number stands for, by the same rule as <see cref="TryDay"/>.</summary>
    private static CalendarDay DayOf(int serial, ExcelDateSystem system) => CalendarDay.Of(
        system == ExcelDateSystem.Date1904 ? Math.Min(serial + 1, CalendarDay.LastSerial(system)) : serial, system);

    /// <summary>
    /// The number of the same day a year later, 1 March for a 29 February, or <see langword="null"/>
    /// when there is no next year.
    /// </summary>
    public static int? YearLater(int serial, ExcelDateSystem system)
    {
        CalendarDay day = DayOf(serial, system);
        if (day.Year == DateTime.MaxValue.Year)
            return null;

        int late = system == ExcelDateSystem.Date1904 ? 1 : 0;
        return CalendarDay.StartOfMonth(day.Year + 1, day.Month, system) + day.Day - 1 - late;
    }

    /// <summary>
    /// The fraction of a year between two days under the given basis (0 — US 30/360,
    /// 1 — actual/actual, 2 — actual/360, 3 — actual/365, 4 — European 30/360).
    /// </summary>
    /// <param name="start">The number of the first day.</param>
    /// <param name="end">The number of the last day, not before the first.</param>
    /// <param name="basis">The day count basis.</param>
    /// <param name="system">The date system the numbers belong to.</param>
    public static double YearFraction(int start, int end, int basis, ExcelDateSystem system) =>
        YearFraction(DayOf(start, system), DayOf(end, system), end - start, basis);

    private static double YearFraction(CalendarDay start, CalendarDay end, int days, int basis) => basis switch
    {
        1 => days / ActualYearLength(start, end),
        2 => days / 360.0,
        3 => days / 365.0,
        4 => Days360European(start, end) / 360.0,
        _ => Days360Nasd(start, end) / 360.0,
    };

    /// <summary>
    /// The part of a year between two days as <c>AMORLINC</c> and <c>AMORDEGRC</c> count it, zero
    /// when no day lies between them. Counting real days they take a 29 February for the 28th,
    /// and the year is as long as the one of the first day.
    /// </summary>
    /// <param name="start">The number of the first day.</param>
    /// <param name="end">The number of the last day, not before the first.</param>
    /// <param name="basis">Any basis but 2, which these functions refuse.</param>
    /// <param name="system">The date system the numbers belong to.</param>
    public static double AmortizedYear(int start, int end, int basis, ExcelDateSystem system)
    {
        CalendarDay first = DayOf(start, system), last = DayOf(end, system);
        if (basis is 0 or 4)
            return YearFraction(first, last, end - start, basis);

        int days = end - start + (IsLeapDay(first) ? 1 : 0) - (IsLeapDay(last) ? 1 : 0);
        return days / (basis == 1 && DateTime.IsLeapYear(first.Year) ? 366.0 : 365.0);

        // Not the one 1900 has in Excel's calendar only.
        static bool IsLeapDay(CalendarDay day) => day is { Month: 2, Day: 29 } && DateTime.IsLeapYear(day.Year);
    }

    /// <summary>
    /// The days between two dates as a basis counts them: 30 to every month under 0 and 4, those of
    /// the calendar under the others. Below zero when the second date is the earlier one.
    /// </summary>
    public static int CountDays(DateTime start, DateTime end, int basis) => basis switch
    {
        0 => Days360Nasd(CalendarDay.Of(start), CalendarDay.Of(end)),
        4 => Days360European(CalendarDay.Of(start), CalendarDay.Of(end)),
        _ => (end - start).Days,
    };

    /// <summary>
    /// The length of a coupon period that interest runs through only in part, in the months of 30
    /// days of the US rule. The end of February counts as the 30th on either side here, which
    /// makes 28 February to 28 August 178 days.
    /// </summary>
    public static int CouponPeriod360(DateTime start, DateTime end)
    {
        return ((end.Year - start.Year) * 360) + ((end.Month - start.Month) * 30) + DayOf30(end) - DayOf30(start);

        static int DayOf30(DateTime date) =>
            date.Day == 31 || IsEndOfFebruary(CalendarDay.Of(date)) ? 30 : date.Day;
    }

    /// <summary>
    /// The US (NASD) 30/360 day count: a 31st becomes the 30th, as the last day only when the first
    /// is a 30th or 31st, and the end of February counts as the 30th. From 28 February to 31 March
    /// is therefore 31 days.
    /// </summary>
    private static int Days360Nasd(CalendarDay start, CalendarDay end)
    {
        int startDay = start.Day;
        int endDay = end.Day;

        bool startAtFebruaryEnd = IsEndOfFebruary(start);
        if (startAtFebruaryEnd && IsEndOfFebruary(end))
            endDay = 30;
        if (endDay == 31 && startDay >= 30)
            endDay = 30;
        if (startDay == 31 || startAtFebruaryEnd)
            startDay = 30;

        return ((end.Year - start.Year) * 360) + ((end.Month - start.Month) * 30) + (endDay - startDay);
    }

    /// <summary>The European 30/360 day count: every 31st becomes the 30th, at either end.</summary>
    private static int Days360European(CalendarDay start, CalendarDay end)
    {
        int startDay = Math.Min(start.Day, 30);
        int endDay = Math.Min(end.Day, 30);
        return ((end.Year - start.Year) * 360) + ((end.Month - start.Month) * 30) + (endDay - startDay);
    }

    /// <summary>
    /// The denominator of an actual/actual fraction. Within one calendar year it is that
    /// year's length; across one year boundary but under a year apart, 366 exactly when a
    /// 29 February falls inside the range; further apart, the average length of the years
    /// crossed.
    /// </summary>
    public static double ActualYearLength(int start, int end, ExcelDateSystem system) =>
        ActualYearLength(DayOf(start, system), DayOf(end, system));

    private static double ActualYearLength(CalendarDay start, CalendarDay end)
    {
        if (start.Year == end.Year)
            return DateTime.IsLeapYear(start.Year) ? 366 : 365;

        bool withinOneYear = end.Year - start.Year == 1 &&
            (start.Month > end.Month || (start.Month == end.Month && start.Day >= end.Day));
        if (withinOneYear)
        {
            bool coversLeapDay =
                (DateTime.IsLeapYear(start.Year) && start.Month <= 2) ||
                (DateTime.IsLeapYear(end.Year) && (end.Month > 2 || end is { Month: 2, Day: 29 }));
            return coversLeapDay ? 366 : 365;
        }

        int years = end.Year - start.Year + 1;
        double days = (new DateTime(end.Year, 12, 31) - new DateTime(start.Year, 1, 1)).Days + 1;
        return days / years;
    }

    /// <summary>Whether a day ends February. That of 1900 ends with the 28th here, unlike in Excel's calendar.</summary>
    private static bool IsEndOfFebruary(CalendarDay date) =>
        date.Month == 2 && date.Day == DateTime.DaysInMonth(date.Year, 2);
}
