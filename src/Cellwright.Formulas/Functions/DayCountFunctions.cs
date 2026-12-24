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

        double basis = 0;
        if (args.Length > 2 && !args[2].IsBlank && !Args.TryNumber(context, args[2], out basis, out error))
            return FormulaValue.Scalar(error);

        if (basis is < 0 or >= 5)
            return FormulaValue.Error(ExcelError.Number);

        if (start > end)
            (start, end) = (end, start);
        ExcelDateSystem system = context.DateSystem;
        return FormulaValue.Number(
            YearFraction(CalendarDay.Of(start, system), CalendarDay.Of(end, system), end - start, (int)basis, system));
    }

    /// <summary>
    /// The fraction of a year between two dates under the given basis (0 — US 30/360,
    /// 1 — actual/actual, 2 — actual/360, 3 — actual/365, 4 — European 30/360). The order of
    /// the dates does not matter; the answer is never negative.
    /// </summary>
    public static double YearFraction(DateTime start, DateTime end, int basis, ExcelDateSystem system)
    {
        if (start > end)
            (start, end) = (end, start);

        return YearFraction(CalendarDay.Of(start), CalendarDay.Of(end), (end - start).Days, basis, system);
    }

    private static double YearFraction(
        CalendarDay start, CalendarDay end, int days, int basis, ExcelDateSystem system) => basis switch
    {
        1 => days / ActualYearLength(start, end),
        2 => days / 360.0,
        3 => days / 365.0,
        4 => Days360European(start, end) / 360.0,
        _ => Days360Nasd(start, end, fromFebruary: system == ExcelDateSystem.Date1904) / 360.0,
    };

    /// <summary>
    /// The part of a year between two days as <c>AMORLINC</c> and <c>AMORDEGRC</c> count it, zero
    /// when no day lies between them. Counting real days they take a 29 February for the 28th,
    /// and the year is as long as the one of the first day. Under the date system that starts in
    /// 1904 Excel looks up the day after each of the two, and so does this.
    /// </summary>
    /// <param name="start">The number of the first day.</param>
    /// <param name="end">The number of the last day, not before the first.</param>
    /// <param name="basis">Any basis but 2, which these functions refuse.</param>
    /// <param name="system">The date system the numbers belong to.</param>
    public static double AmortizedYear(int start, int end, int basis, ExcelDateSystem system)
    {
        CalendarDay first = DayOf(start), last = DayOf(end);
        if (basis is 0 or 4)
            return YearFraction(first, last, end - start, basis, system);

        int days = end - start + (IsLeapDay(first) ? 1 : 0) - (IsLeapDay(last) ? 1 : 0);
        return days / (basis == 1 && DateTime.IsLeapYear(first.Year) ? 366.0 : 365.0);

        CalendarDay DayOf(int day) => CalendarDay.Of(
            system == ExcelDateSystem.Date1904 ? Math.Min(day + 1, CalendarDay.LastSerial(system)) : day, system);

        // Not the one 1900 has in Excel's calendar only.
        static bool IsLeapDay(CalendarDay day) => day is { Month: 2, Day: 29 } && DateTime.IsLeapYear(day.Year);
    }

    /// <summary>The US (NASD) 30/360 day count between two dates.</summary>
    public static int Days360Nasd(DateTime start, DateTime end) =>
        Days360Nasd(CalendarDay.Of(start), CalendarDay.Of(end), fromFebruary: true);

    /// <summary>The European 30/360 day count between two dates.</summary>
    public static int Days360European(DateTime start, DateTime end) =>
        Days360European(CalendarDay.Of(start), CalendarDay.Of(end));

    /// <summary>
    /// The US (NASD) 30/360 day count: a 31st becomes the 30th — the end date only when the
    /// start already sits at a month's edge — and the end of February counts as the 30th.
    /// </summary>
    /// <param name="start">The first day.</param>
    /// <param name="end">The last day.</param>
    /// <param name="fromFebruary">
    /// Whether the end of February is such an edge. To <c>YEARFRAC</c> and what is computed from
    /// it that depends on the date system: from 29 February to 31 March is 31 days in Excel, and
    /// 30 in a workbook whose dates start in 1904.
    /// </param>
    private static int Days360Nasd(CalendarDay start, CalendarDay end, bool fromFebruary)
    {
        int startDay = start.Day;
        int endDay = end.Day;

        bool startAtFebruaryEnd = IsEndOfFebruary(start);
        if (startAtFebruaryEnd && IsEndOfFebruary(end))
            endDay = 30;
        if (endDay == 31 && (startDay >= 30 || (startAtFebruaryEnd && fromFebruary)))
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
