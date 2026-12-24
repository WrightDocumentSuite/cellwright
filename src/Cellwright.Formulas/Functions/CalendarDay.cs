namespace Cellwright.Formulas.Functions;

/// <summary>
/// A day by Excel's own calendar. Under the date system that starts in 1900 it has a 29 February
/// 1900, which was none, and a 0 January for the number zero, neither of which a
/// <see cref="DateTime"/> can be.
/// </summary>
internal readonly record struct CalendarDay(int Year, int Month, int Day)
{
    private const int LeapDay1900 = 60;

    /// <summary>The number of 9999-12-31, the last day there is.</summary>
    public static int LastSerial(ExcelDateSystem system) =>
        system == ExcelDateSystem.Date1904 ? 2_957_003 : 2_958_465;

    /// <summary>The day that has a number in a date system.</summary>
    public static CalendarDay Of(int serial, ExcelDateSystem system)
    {
        if (system == ExcelDateSystem.Date1900)
        {
            if (serial == 0)
                return new CalendarDay(1900, 1, 0);
            if (serial == LeapDay1900)
                return new CalendarDay(1900, 2, 29);
        }

        DateTime date = ExcelSerialDate.ToDateTime(serial, system);
        return new CalendarDay(date.Year, date.Month, date.Day);
    }

    /// <summary>The day of a date, whichever system its number belongs to.</summary>
    public static CalendarDay Of(DateTime date) => new(date.Year, date.Month, date.Day);

    /// <summary>
    /// The day of the week of a day given by its number, zero for a Sunday. Excel counts the weeks
    /// back past the day that never was, which puts the first two months of 1900 a day off.
    /// </summary>
    public static int DayOfWeek(int serial, ExcelDateSystem system) =>
        (serial + (system == ExcelDateSystem.Date1904 ? 5 : 6)) % 7;

    /// <summary>The number of the day a year begins with.</summary>
    public static int NewYear(int year, ExcelDateSystem system) => StartOfMonth(year, 1, system);

    /// <summary>
    /// The number of the first day of a month from 1900 on, below zero before the date system
    /// that starts in 1904.
    /// </summary>
    public static int StartOfMonth(int year, int month, ExcelDateSystem system)
    {
        var first = new DateTime(year, month, 1);
        return system == ExcelDateSystem.Date1904
            ? (first - new DateTime(1904, 1, 1)).Days
            : (int)ExcelSerialDate.FromDateTime(first, system);
    }

    /// <summary>
    /// The number of the same day some months later or earlier, or of the last one of a month too
    /// short to have it.
    /// </summary>
    /// <param name="months">How many months to go.</param>
    /// <param name="toItsEnd">Whether to go on to the last day of the month arrived at.</param>
    /// <param name="system">The date system the number belongs to.</param>
    /// <returns>
    /// The number, or <see langword="null"/> outside the calendar. It begins with 1900 under
    /// either date system, so the number may be below zero.
    /// </returns>
    public int? AddMonths(double months, bool toItsEnd, ExcelDateSystem system)
    {
        double month = (Year * 12.0) + Month - 1 + months;
        if (month is < 1900 * 12.0 or >= 10_000 * 12.0)
            return null;

        (int year, int left) = Math.DivRem((int)month, 12);
        int length = DateTime.DaysInMonth(year, left + 1);
        return StartOfMonth(year, left + 1, system) + (toItsEnd ? length : Math.Min(Day, length)) - 1;
    }

    /// <summary>
    /// What a formula answers with a day: a date, unless there never was such a one or it is
    /// before the first of its date system.
    /// </summary>
    public static FormulaValue ValueOf(int serial, ExcelDateSystem system) =>
        serial < 0 || (system == ExcelDateSystem.Date1900 && serial is 0 or LeapDay1900)
            ? FormulaValue.Number(serial)
            : FormulaValue.Scalar(CellValue.DateTime(ExcelSerialDate.ToDateTime(serial, system)));
}
