namespace Cellwright.Formulas.Functions;

/// <summary>
/// The coupon calendar of a periodic security: dates step back from maturity by whole
/// periods, sticking to month ends when maturity sits on one. Everything the securities
/// functions know about days comes from here.
/// </summary>
internal readonly struct CouponSchedule
{
    private CouponSchedule(DateTime settlement, DateTime maturity, int frequency, int basis, DateTime previous, DateTime next, int count)
    {
        Settlement = settlement;
        Maturity = maturity;
        Frequency = frequency;
        Basis = basis;
        PreviousCoupon = previous;
        NextCoupon = next;
        Count = count;
    }

    public DateTime Settlement { get; }

    public DateTime Maturity { get; }

    public int Frequency { get; }

    public int Basis { get; }

    /// <summary>The last coupon date at or before settlement.</summary>
    public DateTime PreviousCoupon { get; }

    /// <summary>The first coupon date after settlement.</summary>
    public DateTime NextCoupon { get; }

    /// <summary>How many coupons remain from settlement to maturity — COUPNUM.</summary>
    public int Count { get; }

    /// <summary>Builds the calendar, refusing the argument shapes Excel refuses.</summary>
    public static bool TryCreate(DateTime settlement, DateTime maturity, int frequency, int basis, out CouponSchedule schedule)
    {
        schedule = default;
        if (settlement >= maturity || frequency is not (1 or 2 or 4) || basis is < 0 or > 4)
            return false;

        int step = 12 / frequency;
        DateTime next = maturity;
        int count = 0;
        while (true)
        {
            DateTime candidate = AddMonthsPinned(maturity, -(count + 1) * step);
            count++;
            if (candidate <= settlement)
            {
                schedule = new CouponSchedule(settlement, maturity, frequency, basis, candidate, next, count);
                return true;
            }

            next = candidate;
        }
    }

    /// <summary>
    /// Steps a date by months, keeping it on the month's last day when the anchor was on one —
    /// a coupon schedule set to 31 August pays at the end of February, not the 28th-and-broken.
    /// A step past the end of the calendar arrives on its last day.
    /// </summary>
    public static DateTime AddMonthsPinned(DateTime anchor, int months)
    {
        if (IsPastCalendar(anchor, months))
            return DateTime.MaxValue.Date;

        DateTime moved = anchor.AddMonths(months);
        return IsMonthEnd(anchor)
            ? new DateTime(moved.Year, moved.Month, DateTime.DaysInMonth(moved.Year, moved.Month))
            : moved;
    }

    /// <summary>
    /// Goes from one coupon date to another the way <c>ACCRINT</c> and the odd last period do, each
    /// from the one before: a 30th becomes the 28th in February and stays it from then on.
    /// </summary>
    /// <param name="date">The coupon date to start from.</param>
    /// <param name="months">How many months to go, back when below zero.</param>
    /// <param name="onMonthEnds">Whether all of the dates are last days of their months.</param>
    public static DateTime Step(DateTime date, int months, bool onMonthEnds = false)
    {
        if (onMonthEnds)
            return AddMonthsPinned(date, months);

        return IsPastCalendar(date, months) ? DateTime.MaxValue.Date : date.AddMonths(months);
    }

    /// <summary>Whether going on by so many months leaves the year 9999 behind.</summary>
    public static bool IsPastCalendar(DateTime date, int months) =>
        (date.Year * 12) + date.Month + months > (9999 * 12) + 12;

    /// <summary>
    /// Whether a date is before the first one a workbook can have. Excel has no such coupon dates
    /// when dates start in 1900 and refuses most of what needs one. A blank cell where a date belongs
    /// ends up here.
    /// </summary>
    public static bool IsBeforeCalendar(DateTime date, ExcelDateSystem system) =>
        system == ExcelDateSystem.Date1900 && date.Year < 1900;

    /// <summary>Whether a date is the last day of its month.</summary>
    public static bool IsMonthEnd(DateTime date) => date.Day == DateTime.DaysInMonth(date.Year, date.Month);

    /// <summary>
    /// The days of a whole coupon period: those between its ends under basis 1, an even part of the
    /// year under the others.
    /// </summary>
    public static double LengthOf(DateTime start, DateTime end, int frequency, int basis) => basis switch
    {
        1 => (end - start).Days,
        3 => 365.0 / frequency,
        _ => 360.0 / frequency,
    };

    /// <summary>Days in the coupon period holding settlement — COUPDAYS.</summary>
    public double PeriodLength => LengthOf(PreviousCoupon, NextCoupon, Frequency, Basis);

    /// <summary>Days from the period's start to settlement — COUPDAYBS.</summary>
    public double DaysAccrued => DayCountFunctions.CountDays(PreviousCoupon, Settlement, Basis);

    /// <summary>
    /// Days from settlement to the next coupon — COUPDAYSNC. Under basis 0 Excel counts them back
    /// from the coupon, unless the coupons fall on the ends of months.
    /// </summary>
    public double DaysToNext => Basis switch
    {
        0 => IsMonthEnd(Maturity)
            ? PeriodLength - DaysAccrued
            : -DayCountFunctions.CountDays(NextCoupon, Settlement, Basis),
        _ => DayCountFunctions.CountDays(Settlement, NextCoupon, Basis),
    };

    /// <summary>
    /// The part of the period still to come. It is what is missing from the whole and not
    /// <see cref="DaysToNext"/>: under basis 2 half a year has 180 days here and 181 to 184 there.
    /// </summary>
    public double PartToNext => 1 - (DaysAccrued / PeriodLength);

    /// <summary>The time from the settlement to the maturity in coupon periods.</summary>
    public double PeriodsToMaturity => Count - 1 + PartToNext;
}

/// <summary>The six COUP functions, all views of one <see cref="CouponSchedule"/>.</summary>
internal static class CouponFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("COUPPCD", 3, 4, (c, a) => CouponDate(c, a, static s => s.PreviousCoupon));
        builder.Add("COUPNCD", 3, 4, (c, a) => CouponDate(c, a, static s => s.NextCoupon));
        builder.Add("COUPNUM", 3, 4, (c, a) => Coupon(c, a, s =>
            CouponSchedule.IsBeforeCalendar(s.PreviousCoupon, c.DateSystem)
                ? CellValue.Error(ExcelError.Number)
                : CellValue.Number(s.Count)));
        builder.Add("COUPDAYS", 3, 4, (c, a) => Coupon(c, a, static s => CellValue.Number(s.PeriodLength)));
        builder.Add("COUPDAYBS", 3, 4, (c, a) => Coupon(c, a, static s => CellValue.Number(s.DaysAccrued)));
        builder.Add("COUPDAYSNC", 3, 4, (c, a) => Coupon(c, a, static s => CellValue.Number(s.DaysToNext)));
    }

    private static FormulaValue Coupon(
        EvalContext context, ReadOnlySpan<FormulaValue> args, Func<CouponSchedule, CellValue> read)
    {
        if (!TryReadSchedule(context, args, out CouponSchedule schedule, out CellValue error))
            return FormulaValue.Scalar(error);

        return FormulaValue.Scalar(read(schedule));
    }

    /// <summary>
    /// A coupon date. The schedule runs a day late in a workbook whose dates start in 1904, see
    /// <see cref="DayCountFunctions.TryDay"/>, which is taken back here. A coupon before the first
    /// day of the date system that starts in 1900 is that day, as in Excel.
    /// </summary>
    private static FormulaValue CouponDate(
        EvalContext context, ReadOnlySpan<FormulaValue> args, Func<CouponSchedule, DateTime> read)
    {
        if (!TryReadSchedule(context, args, out CouponSchedule schedule, out CellValue error))
            return FormulaValue.Scalar(error);

        DateTime date = read(schedule);
        int serial = context.DateSystem == ExcelDateSystem.Date1904
            ? CalendarDay.StartOfMonth(date.Year, date.Month, context.DateSystem) + date.Day - 2
            : date.Year < 1900 ? 0 : (int)ExcelSerialDate.FromDateTime(date, context.DateSystem);
        return CalendarDay.ValueOf(serial, context.DateSystem);
    }

    /// <summary>Reads the shared argument shape: settlement, maturity, frequency, [basis].</summary>
    internal static bool TryReadSchedule(
        EvalContext context, ReadOnlySpan<FormulaValue> args, out CouponSchedule schedule, out CellValue error)
    {
        schedule = default;
        if (!DayCountFunctions.TryDay(context, args[0], out DateTime settlement, out error) ||
            !DayCountFunctions.TryDay(context, args[1], out DateTime maturity, out error) ||
            !Args.TryInteger(context, args[2], out int frequency, out error))
        {
            return false;
        }

        if (!DayCountFunctions.TryBasis(context, args, 3, out int basis, out error))
            return false;

        if (!CouponSchedule.TryCreate(settlement, maturity, frequency, basis, out schedule))
        {
            error = CellValue.Error(ExcelError.Number);
            return false;
        }

        error = CellValue.Blank;
        return true;
    }
}
