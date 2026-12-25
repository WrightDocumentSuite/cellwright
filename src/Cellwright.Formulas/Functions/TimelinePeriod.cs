namespace Cellwright.Formulas.Functions;

/// <summary>
/// A step of whole months or years, which has no fixed number of days. Excel knows steps of one,
/// three and six months and of any number of years; any other is an even one to it.
/// </summary>
internal readonly record struct TimelinePeriod(int Months, ExcelDateSystem System)
{
    private const double DaysOfYear = 365.25;

    /// <summary>
    /// Tells months from days by the gaps between the dates, or answers <see langword="null"/> for
    /// an even step.
    /// </summary>
    /// <param name="gaps">The time between each date and the next one.</param>
    /// <param name="step">The step found in them.</param>
    /// <param name="system">The date system the dates belong to.</param>
    public static TimelinePeriod? Of(List<double> gaps, double step, ExcelDateSystem system)
    {
        var lengths = new Lengths(gaps);
        int months = step switch
        {
            >= 29 and <= 31 => IsMonth(lengths, step) ? 1 : 0,
            >= 88 and <= 92 => IsQuarter(lengths, step) ? 3 : 0,
            >= 178 and <= 184 => IsHalfYear(lengths, step) ? 6 : 0,
            _ => 12 * YearsOf(step),
        };
        return months > 0 ? new TimelinePeriod(months, system) : null;
    }

    private static bool IsMonth(in Lengths lengths, double step)
    {
        if (lengths.AreAlike)
            return step >= 30 && lengths.Total <= 3;

        (int short29, int short30, int long31) = (lengths.Of(29), lengths.Of(30), lengths.Of(31));
        bool fewFebruaries = lengths.Of(28) <= 2;
        return (short29 > 0, short30 > 0, long31 > 0) switch
        {
            (false, false, false) => false,
            (false, true, false) => fewFebruaries || short30 >= 10,
            (false, false, true) => fewFebruaries && long31 <= 4,
            (true, false, false) => fewFebruaries && short29 <= 2 && lengths.Longest > 31,
            _ => true,
        };
    }

    private static bool IsQuarter(in Lengths lengths, double step)
    {
        if (lengths.AreAlike)
            return lengths.Total <= (step < 90 ? 0 : step > 90 ? 3 : 2);

        return (lengths.Of(90) > 0, lengths.Of(91) > 0, lengths.Of(92) > 0) switch
        {
            (false, false, false) => false,
            (true, false, false) => lengths.Total <= 2 || lengths.Of(89) == 0 || lengths.Kinds > 2,
            (false, false, true) => lengths.Of(92) <= 3 || lengths.Of(89) > 0,
            _ => true,
        };
    }

    private static bool IsHalfYear(in Lengths lengths, double step) =>
        lengths.AreAlike ? step >= 182 && lengths.Total <= 2 : step > 180 || lengths.Longest > 181;

    /// <summary>How many years a step is about as long as, zero for none.</summary>
    private static int YearsOf(double step)
    {
        double years = Math.Round(step / DaysOfYear);
        return years is >= 1 and < 10_000 &&
            Math.Abs(step - Math.Floor(DaysOfYear * years)) <= Math.Floor(2 + Math.Log2(years))
                ? (int)years
                : 0;
    }

    /// <summary>
    /// How many periods there are from a date of the calendar to another. What is left over is
    /// counted by the days of the period it falls into.
    /// </summary>
    public double StepsBetween(double from, double to)
    {
        double whole = Math.Floor(from);
        double steps = Math.Floor((to - from) / (DaysOfYear / 12 * Months));
        if (Math.Abs(steps) > int.MaxValue)
            return steps;

        CalendarDay day = CalendarDay.Of((int)whole, System);
        TimelinePeriod period = this;
        long step = (long)steps;
        double start = Start(step);
        while (start > to)
            start = Start(--step);

        double next = Start(step + 1);
        while (next <= to)
        {
            start = next;
            next = Start(++step + 1);
        }

        return step + ((to - start) / (next - start));

        // Same day of another month. One the month does not have goes on into the next, as with DATE.
        double Start(long steps) =>
            period.StartOfMonth((day.Year * 12L) + day.Month - 1 + (steps * period.Months)) + day.Day - 1 + from - whole;
    }

    /// <summary>
    /// The number of the first day of a month counted from the year zero, by the Gregorian
    /// calendar however far it is from today.
    /// </summary>
    private double StartOfMonth(long month)
    {
        (long year, long left) = Math.DivRem(month - 2, 12);
        if (left < 0)
            (year, left) = (year - 1, left + 12);

        // The year begins with March here, which puts the day that comes and goes at its end.
        long day = (year * 365) + Floor(year, 4) - Floor(year, 100) + Floor(year, 400) + (((left * 153) + 2) / 5);
        const long March1900 = (1900 * 365L) + (1900 / 4) - (1900 / 100) + (1900 / 400);
        day -= March1900;
        return System == ExcelDateSystem.Date1904
            ? day - 1401
            : day + (month < (1900 * 12) + 2 ? 60 : 61);

        static long Floor(long number, long by) => (long)Math.Floor((double)number / by);
    }

    /// <summary>How often each number of whole days occurs among the gaps.</summary>
    private readonly struct Lengths
    {
        private readonly Dictionary<double, int> _counts = [];

        public Lengths(List<double> gaps)
        {
            foreach (double gap in gaps)
            {
                double length = Math.Round(gap, 6);
                _counts[length] = Of(length) + 1;
                Longest = Math.Max(Longest, length);
            }

            Total = gaps.Count;
        }

        public int Total { get; }

        public double Longest { get; }

        public int Kinds => _counts.Count;

        public bool AreAlike => Kinds == 1;

        public int Of(double length) => _counts.GetValueOrDefault(length);
    }
}
