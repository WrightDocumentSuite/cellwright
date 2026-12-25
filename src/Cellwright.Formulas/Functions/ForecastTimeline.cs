namespace Cellwright.Formulas.Functions;

/// <summary>
/// The even series behind <c>FORECAST.ETS</c>: observations put on a grid that ends with the last
/// date, with one value for each step of it.
/// </summary>
internal sealed class ForecastTimeline
{
    /// <summary>What may be missing of a grid, thirty percent of it.</summary>
    private const double MostMissing = 0.3 + 1e-9;

    private readonly double _last;
    private readonly double _step;
    private readonly TimelinePeriod? _period;

    private ForecastTimeline(double[] values, double last, double step, TimelinePeriod? period)
    {
        Values = values;
        _last = last;
        _step = step;
        _period = period;
    }

    /// <summary>The value of each step, the earliest first.</summary>
    public double[] Values { get; }

    /// <summary>The length of a step in days, as <c>FORECAST.ETS.STAT</c> reports it.</summary>
    public double Step => _step;

    /// <summary>Whether all steps are equally long, unlike those of months.</summary>
    public bool IsEven => _period is null;

    /// <summary>How many steps a date is after the last one, below zero before it.</summary>
    public double PositionOf(double date) => _period?.StepsBetween(_last, date) ?? (date - _last) / _step;

    /// <summary>Puts observations on their grid.</summary>
    /// <param name="values">The observations.</param>
    /// <param name="dates">Their dates, in any order.</param>
    /// <param name="interpolates">Whether a missing value lies between its neighbours rather than being zero.</param>
    /// <param name="aggregate">What stands for several values of one step.</param>
    /// <param name="system">The date system the dates belong to.</param>
    /// <returns>The timeline, or <see langword="null"/> when the dates have no common step.</returns>
    public static ForecastTimeline? Of(
        List<double> values, List<double> dates, bool interpolates, Func<ReadOnlySpan<double>, double> aggregate,
        ExcelDateSystem system)
    {
        int[] order = [.. Enumerable.Range(0, dates.Count).OrderBy(i => dates[i])];
        double[] times = [.. order.Select(i => dates[i])];
        double[] observed = [.. order.Select(i => values[i])];

        List<double> gaps = [];
        for (int i = 1; i < times.Length; i++)
        {
            if (times[i] != times[i - 1])
                gaps.Add(times[i] - times[i - 1]);
        }

        if (gaps.Count == 0 || TimelineStep.Of(gaps) is not { } step)
            return null;

        // Outside the calendar there are no months.
        TimelinePeriod? period = times[0] >= 0 && times[^1] < CalendarDay.LastSerial(system) + 1
            ? TimelinePeriod.Of(gaps, step, system)
            : null;
        List<Cell> cells = Place(times, step, period);
        long length = 1 - cells[0].Place;
        if (length - cells.Count > MostMissing * length)
            return null;

        var series = new double[length];
        for (int i = 0; i < cells.Count; i++)
        {
            Cell cell = cells[i];
            series[(int)(cell.Place - cells[0].Place)] = aggregate(observed.AsSpan(cell.First, cell.Count));
            if (interpolates && i > 0)
                Bridge(series, cells[0].Place, cells[i - 1], cell, period is null ? step : null);
        }

        return new ForecastTimeline(series, times[^1], step, period);
    }

    /// <summary>
    /// Finds the step each date belongs to. They are counted backwards from the last date, each
    /// from the one before, so that what is left over does not add up along the way.
    /// </summary>
    private static List<Cell> Place(double[] times, double step, TimelinePeriod? period)
    {
        List<Cell> cells = [];
        long place = 0;
        double anchor = times[^1];
        int end = times.Length;
        for (int i = times.Length - 1; i >= 0; i--)
        {
            double steps = period is null ? (anchor - times[i]) / step : -period.Value.StepsBetween(anchor, times[i]);
            long whole = (long)Math.Min(Math.Floor(steps + 0.5 + 1e-9), int.MaxValue);
            if (whole == 0)
                continue;

            cells.Add(new Cell(place, times[i + 1], i + 1, end - i - 1));
            place -= whole;
            anchor = times[i];
            end = i + 1;
        }

        cells.Add(new Cell(place, times[0], 0, end));
        cells.Reverse();
        return cells;
    }

    /// <summary>
    /// Fills the steps between two known ones along a straight line. The steps of an even timeline
    /// are placed by their dates, counted from the later side, unless its dates are too far from
    /// the grid for that.
    /// </summary>
    private static void Bridge(double[] series, long start, in Cell from, in Cell to, double? step)
    {
        long steps = to.Place - from.Place;
        int first = (int)(from.Place - start);
        double low = series[first];
        double rise = series[first + (int)steps] - low;
        double length = to.Time - from.Time;
        double? shift = step is { } even && Math.Abs((length / even) - steps) <= 0.1 + 1e-9 ? even / length : null;
        for (int i = 1; i < steps; i++)
            series[first + i] = low + (rise * (shift is { } share ? 1 - ((steps - i) * share) : (double)i / steps));
    }

    /// <summary>The dates that belong to one step.</summary>
    /// <param name="Place">The step, zero for the last one and below zero for the others.</param>
    /// <param name="Time">The earliest of the dates.</param>
    /// <param name="First">Where the observations of the step begin.</param>
    /// <param name="Count">How many there are.</param>
    private readonly record struct Cell(long Place, double Time, int First, int Count);
}
