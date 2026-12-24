namespace Cellwright;

/// <summary>
/// The date system a workbook uses to map serial numbers to calendar dates.
/// </summary>
public enum ExcelDateSystem
{
    /// <summary>Serial 1 is 1900-01-01. Default for xlsx. Inherits the fictitious 1900-02-29 from Lotus 1-2-3.</summary>
    Date1900 = 0,

    /// <summary>Serial 0 is 1904-01-01. Legacy Mac option, no leap-year bug.</summary>
    Date1904 = 1,
}

/// <summary>
/// Precise conversions between <see cref="DateTime"/>/<see cref="TimeSpan"/> and Excel serial date numbers.
/// Handles the fictitious 1900-02-29 (serial 60 in the 1900 system) explicitly instead of
/// silently shifting January/February 1900 dates the way naive OADate round-trips do.
/// </summary>
public static class ExcelSerialDate
{
    private const double Date1904Offset = 1462.0;  // Days from the OADate epoch (1899-12-30) to 1904-01-01.

    // From here on a serial of the 1900 system is the OADate. Before, serials run one behind,
    // because Excel believes 1900-02-29 existed.
    private static readonly DateTime Cutover1900 = new(1900, 3, 1);

    // Serial 0 of the 1900 system is Excel's fictitious "1900-01-00", which lands on
    // 1899-12-31 in real time. Time-only cells use it, so the conversion must accept it or a
    // value like 13:30 formatted as a date-time would fail to convert back.
    private static readonly DateTime MinDate1900 = new(1899, 12, 31);
    private static readonly DateTime MinDate1904 = new(1904, 1, 1);

    // The day after 9999-12-31, the last one a DateTime can hold. A DateTime keeps milliseconds
    // here, so what rounds up to that day has none either.
    private const double EndOfOADates = 2_958_466.0 - (0.5 / TimeSpan.MillisecondsPerDay);

    /// <summary>
    /// Converts a date-time to its Excel serial number.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The date precedes the epoch of the chosen date system.</exception>
    public static double FromDateTime(DateTime value, ExcelDateSystem system = ExcelDateSystem.Date1900)
    {
        if (system == ExcelDateSystem.Date1904)
        {
            if (value < MinDate1904)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The 1904 date system cannot represent dates before 1904-01-01.");
            return DaysSince(MinDate1904, value);
        }

        if (value < MinDate1900)
            throw new ArgumentOutOfRangeException(nameof(value), value, "The 1900 date system cannot represent dates before 1899-12-31.");

        return value < Cutover1900 ? DaysSince(MinDate1900, value) : value.ToOADate();
    }

    // Days taken off an OADate would take the last digits of a time that stands alone with them,
    // and 08:30 in a cell would not equal TIME(8,30,0). Milliseconds are what an OADate counts in.
    private static double DaysSince(DateTime first, DateTime value) =>
        (value - first).Ticks / TimeSpan.TicksPerMillisecond / (double)TimeSpan.MillisecondsPerDay;

    /// <summary>
    /// Converts an Excel serial number to a <see cref="DateTime"/>.
    /// Serial 60 of the 1900 system (the fictitious 1900-02-29) maps to 1900-02-28.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The serial number is negative or too large.</exception>
    public static DateTime ToDateTime(double serial, ExcelDateSystem system = ExcelDateSystem.Date1900)
    {
        if (double.IsNaN(serial) || serial < 0.0)
            throw new ArgumentOutOfRangeException(nameof(serial), serial, "Excel date serial numbers must be non-negative.");

        return TryToDateTime(serial, system, out DateTime date)
            ? date
            : throw new ArgumentOutOfRangeException(nameof(serial), serial, "Excel date serial numbers end with 9999-12-31.");
    }

    /// <summary>Converts a serial number, unless the calendar has no date for it.</summary>
    internal static bool TryToDateTime(double serial, ExcelDateSystem system, out DateTime date)
    {
        double oa = system == ExcelDateSystem.Date1904
            ? serial + Date1904Offset
            : serial < 60.0 ? serial + 1.0 : serial;
        bool exists = serial >= 0.0 && oa < EndOfOADates;
        date = exists ? DateTime.FromOADate(oa) : default;
        return exists;
    }

    /// <summary>Converts a duration to the serial representation Excel uses for elapsed time (total days).</summary>
    public static double FromTimeSpan(TimeSpan value) => value.TotalDays;

    /// <summary>Converts a serial number interpreted as elapsed time back to a duration.</summary>
    public static TimeSpan ToTimeSpan(double serial) =>
        TryToTimeSpan(serial, out TimeSpan duration)
            ? duration
            : throw new ArgumentOutOfRangeException(nameof(serial), serial, "The duration does not fit a TimeSpan.");

    /// <summary>Converts a serial number to a duration, unless it is longer than a <see cref="TimeSpan"/> can be.</summary>
    internal static bool TryToTimeSpan(double serial, out TimeSpan duration)
    {
        // TimeSpan.FromDays truncates towards zero, which costs a tick on values that only
        // just miss a tick boundary — enough to make a duration fail to survive a round trip.
        double ticks = Math.Round(serial * TimeSpan.TicksPerDay, MidpointRounding.AwayFromZero);
        bool fits = ticks >= long.MinValue && ticks < long.MaxValue;
        duration = fits ? new TimeSpan((long)ticks) : default;
        return fits;
    }
}
