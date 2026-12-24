using System.Globalization;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// Date and time functions. Everything goes through the workbook's date system, so the 1904
/// option stays correct, and results are returned as real date-times rather than raw serials.
/// </summary>
internal static class DateTimeFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("TODAY", 0, 0, static (c, _) => FormulaValue.Scalar(CellValue.DateTime(c.Timestamp.Date)), isVolatile: true);
        builder.Add("NOW", 0, 0, static (c, _) => FormulaValue.Scalar(CellValue.DateTime(c.Timestamp)), isVolatile: true);
        builder.Add("DATE", 3, 3, Date);
        builder.Add("TIME", 3, 3, Time);
        builder.Add("YEAR", 1, 1, (c, a) => PartOfDate(c, a[0], static day => day.Year));
        builder.Add("MONTH", 1, 1, (c, a) => PartOfDate(c, a[0], static day => day.Month));
        builder.Add("DAY", 1, 1, (c, a) => PartOfDate(c, a[0], static day => day.Day));
        builder.Add("HOUR", 1, 1, (c, a) => PartOfTime(c, a[0], static seconds => seconds / 3600));
        builder.Add("MINUTE", 1, 1, (c, a) => PartOfTime(c, a[0], static seconds => seconds / 60 % 60));
        builder.Add("SECOND", 1, 1, (c, a) => PartOfTime(c, a[0], static seconds => seconds % 60));
        builder.Add("WEEKDAY", 1, 2, Weekday);
        builder.Add("WEEKNUM", 1, 2, WeekNumber);
        builder.Add("EDATE", 2, 2, (c, a) => Shift(c, a, endOfMonth: false));
        builder.Add("EOMONTH", 2, 2, (c, a) => Shift(c, a, endOfMonth: true));
        builder.Add("DAYS", 2, 2, Days);
        builder.Add("DATEDIF", 3, 3, DateDif);
        builder.Add("DATEVALUE", 1, 1, DateValue);
        builder.Add("TIMEVALUE", 1, 1, TimeValue);
        builder.Add(
            "WORKDAY", 2, 3, (c, a) => Workday(c, a, international: false), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("NETWORKDAYS", 2, 3, (c, a) => NetworkDays(c, a, international: false), wantsRawReferences: true);
        builder.Add(
            "WORKDAY.INTL", 2, 4, (c, a) => Workday(c, a, international: true), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("NETWORKDAYS.INTL", 2, 4, (c, a) => NetworkDays(c, a, international: true), wantsRawReferences: true);
        builder.Add("DAYS360", 2, 3, Days360);
    }

    /// <summary>
    /// Counts days on a 360-day year of twelve 30-day months, the convention accounting uses to
    /// keep monthly interest equal. The two methods differ only in what they do with a 31st.
    /// </summary>
    /// <remarks>
    /// The American method moves the last day of February to the 30th as well as the 31st of a
    /// longer month, which the standard describes for the 31st alone (MS-OI29500 2.1.923). The
    /// European method moves only the 31st, at either end.
    /// </remarks>
    private static FormulaValue Days360(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        ExcelDateSystem system = context.DateSystem;
        if (!TryMoment(context, args[0], out int first, out _, out CellValue error) ||
            !TryMoment(context, args[1], out int last, out _, out error))
        {
            return FormulaValue.Scalar(error);
        }

        bool european = false;
        if (args.Length > 2 && !Args.TryBoolean(context, args[2], out european, out error))
            return FormulaValue.Scalar(error);

        CalendarDay start = CalendarDay.Of(first, system);
        CalendarDay end = CalendarDay.Of(last, system);
        int startDay = start.Day;
        int endDay = end.Day;

        bool endsFebruary = start.Month == 2 && CalendarDay.Of(first + 1, system).Month == 3;
        if (startDay == 31 || (!european && endsFebruary))
            startDay = 30;
        if (endDay == 31 && (european || startDay == 30))
            endDay = 30;

        return FormulaValue.Number(
            ((end.Year - start.Year) * 360) + ((end.Month - start.Month) * 30) + (endDay - startDay));
    }

    /// <summary>Whether a date is the last day of February, whichever length that February has.</summary>
    /// <summary>
    /// Moves a date by a number of working days, passing over the weekend and any holidays
    /// given. The <c>.INTL</c> form takes the week itself as an argument, ahead of the holidays.
    /// </summary>
    private static FormulaValue Workday(EvalContext context, ReadOnlySpan<FormulaValue> args, bool international)
    {
        if (!TryDay(context, args[0], out int day, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double days, out error))
        {
            return FormulaValue.Scalar(error);
        }

        // Without a day to go the week and the holidays do not matter, not even as errors.
        days = Math.Floor(days);
        if (days == 0)
            return CalendarDay.ValueOf(day, context.DateSystem);

        if (!TryWeek(context, args, international, out Weekend weekend, out error) ||
            !TryHolidays(context, args, international ? 3 : 2, out HashSet<int> holidays, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (weekend.Everything)
            return FormulaValue.Error(ExcelError.Value);

        int step = Math.Sign(days);
        for (double left = Math.Abs(days); left > 0;)
        {
            day += step;
            if (day < 0 || day > CalendarDay.LastSerial(context.DateSystem))
                return FormulaValue.Error(ExcelError.Number);
            if (IsWorkday(day, weekend, holidays, context.DateSystem))
                left--;
        }

        return CalendarDay.ValueOf(day, context.DateSystem);
    }

    /// <summary>Counts working days between two dates, inclusive of both ends.</summary>
    private static FormulaValue NetworkDays(EvalContext context, ReadOnlySpan<FormulaValue> args, bool international)
    {
        // A week that does not exist comes before whatever is wrong with the days.
        if (!TryWeek(context, args, international, out Weekend weekend, out CellValue error) ||
            !TryDay(context, args[0], out int start, out error) ||
            !TryDay(context, args[1], out int end, out error) ||
            !TryHolidays(context, args, international ? 3 : 2, out HashSet<int> holidays, out error))
        {
            return FormulaValue.Scalar(error);
        }

        int sign = start <= end ? 1 : -1;
        if (sign < 0)
            (start, end) = (end, start);

        int count = 0;
        for (int day = start; day <= end; day++)
        {
            if (IsWorkday(day, weekend, holidays, context.DateSystem))
                count++;
        }

        return FormulaValue.Number(count * sign);
    }

    /// <summary>Reads the week the <c>.INTL</c> pair takes; the older pair works Monday to Friday.</summary>
    private static bool TryWeek(
        EvalContext context, ReadOnlySpan<FormulaValue> args, bool international, out Weekend weekend, out CellValue error)
    {
        if (international && args.Length > 2)
            return Weekend.TryParse(context, args[2], out weekend, out error);

        weekend = Weekend.SaturdaySunday;
        error = CellValue.Blank;
        return true;
    }

    private static bool IsWorkday(int day, Weekend weekend, HashSet<int> holidays, ExcelDateSystem dateSystem) =>
        !weekend.Includes((DayOfWeek)CalendarDay.DayOfWeek(day, dateSystem)) && !holidays.Contains(day);

    private static bool TryHolidays(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int index, out HashSet<int> holidays, out CellValue error)
    {
        holidays = [];
        error = CellValue.Blank;
        if (args.Length <= index)
            return true;

        foreach (CellValue value in new ArgumentValues(args[index], context))
        {
            if (value.IsBlank)
                continue;
            if (value.IsBoolean)
            {
                error = CellValue.Error(ExcelError.Value);
                return false;
            }

            if (!TryDay(context, value, out int day, out error))
                return false;
            holidays.Add(day);
        }

        return true;
    }

    private static FormulaValue Date(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double year, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double month, out error) ||
            !Args.TryNumber(context, args[2], out double day, out error))
        {
            return FormulaValue.Scalar(error);
        }

        // Years are counted from 1900 unless they are later than that anyway, and months and days
        // may go on past the end of the year and of the month.
        year = Math.Floor(year);
        if (year is >= 0 and < 1900)
            year += 1900;
        month = (year * 12) + Math.Floor(month) - 1;
        int firstYear = context.DateSystem == ExcelDateSystem.Date1904 ? 1904 : 1900;
        if (month < firstYear * 12 || month >= 10_000 * 12)
            return FormulaValue.Error(ExcelError.Number);

        // Excel has sixteen bits for the days, and takes what does not fit for the most of them.
        day = Math.Floor(day);
        if (day is < short.MinValue or > short.MaxValue)
            day = short.MaxValue;

        // The days are counted by their numbers, so that they go through 29 February 1900.
        (int wholeYears, int rest) = Math.DivRem((int)month, 12);
        double serial = CalendarDay.StartOfMonth(wholeYears, rest + 1, context.DateSystem) + day - 1;
        return serial < 0 || serial > CalendarDay.LastSerial(context.DateSystem)
            ? FormulaValue.Error(ExcelError.Number)
            : CalendarDay.ValueOf((int)serial, context.DateSystem);
    }

    /// <summary>
    /// <c>TIME(hour, minute, second)</c>. Whole days are left out of the time. The parts are
    /// rounded down and may be negative, as long as the whole is not.
    /// </summary>
    private static FormulaValue Time(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double hours, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double minutes, out error) ||
            !Args.TryNumber(context, args[2], out double seconds, out error))
        {
            return FormulaValue.Scalar(error);
        }

        int total = (Part(hours) * 3600) + (Part(minutes) * 60) + Part(seconds);
        return total < 0 || Math.Floor(Math.Max(hours, Math.Max(minutes, seconds))) > short.MaxValue
            ? FormulaValue.Error(ExcelError.Number)
            : FormulaValue.Scalar(CellValue.TimeSpan(new TimeSpan(total % 86_400 * TimeSpan.TicksPerSecond)));

        // Excel has sixteen bits for a part. It refuses a larger one and wraps a smaller one round.
        static int Part(double number) => unchecked((short)(int)Math.Floor(number));
    }

    private static FormulaValue PartOfDate(EvalContext context, in FormulaValue value, Func<CalendarDay, int> select) =>
        TryMoment(context, value, out int day, out _, out CellValue error)
            ? FormulaValue.Number(select(CalendarDay.Of(day, context.DateSystem)))
            : FormulaValue.Scalar(error);

    private static FormulaValue PartOfTime(EvalContext context, in FormulaValue value, Func<int, int> select) =>
        TryMoment(context, value, out _, out int second, out CellValue error)
            ? FormulaValue.Number(select(second))
            : FormulaValue.Scalar(error);

    /// <summary>
    /// Reads an argument as a day and a second of it. The time is rounded to a whole second, and
    /// that may be the first one of the next day, but not of a day after the last there is.
    /// </summary>
    private static bool TryMoment(EvalContext context, in FormulaValue value, out int day, out int second, out CellValue error)
    {
        // Half a second is added to the whole number, where most of the digits are taken up by
        // the day, and the hours, minutes and seconds are taken off one after another. In this
        // order a time half way between two seconds is rounded the way Excel rounds it.
        bool isMoment = TrySerial(context, value, out double serial, out error);
        serial += 0.5 / 86_400;
        day = (int)serial;
        double rest = (serial - day) * 24;
        int hour = (int)rest;
        rest = (rest - hour) * 60;
        int minute = (int)rest;
        second = (((hour * 60) + minute) * 60) + (int)((rest - minute) * 60);
        if (day <= CalendarDay.LastSerial(context.DateSystem))
            return isMoment;

        error = CellValue.Error(ExcelError.Number);
        return false;
    }

    /// <summary>
    /// <c>WEEKDAY(date, [type])</c>. The types say which day the week begins with, and one of
    /// them counts from zero.
    /// </summary>
    private static FormulaValue Weekday(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double type = 1;
        if (!TryMoment(context, args[0], out int day, out _, out CellValue error) ||
            (args.Length > 1 && !Args.TryNumber(context, args[1], out type, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        type = Math.Floor(type);
        int fromSunday = CalendarDay.DayOfWeek(day, context.DateSystem);
        if (type == 3)
            return FormulaValue.Number((fromSunday + 6) % 7);
        return FirstDayOfWeek(type) is { } first
            ? FormulaValue.Number(((fromSunday - first + 7) % 7) + 1)
            : FormulaValue.Error(ExcelError.Number);
    }

    /// <summary>
    /// <c>WEEKNUM(date, [type])</c>. The first week is the one with New Year's Day in it, however
    /// little of it is left, except that type 21 numbers weeks by ISO 8601.
    /// </summary>
    private static FormulaValue WeekNumber(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double type = 1;
        if (!TryDay(context, args[0], out int day, out CellValue error) ||
            (Args.IsGiven(args, 1) && !Args.TryNumber(context, args[1], out type, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        type = Math.Floor(type);
        if (type == 21)
            return FormulaValue.Number(IsoWeek(day, context.DateSystem));
        if (FirstDayOfWeek(type) is not { } first)
            return FormulaValue.Error(ExcelError.Number);

        int newYear = CalendarDay.NewYear(CalendarDay.Of(day, context.DateSystem).Year, context.DateSystem);
        int before = (CalendarDay.DayOfWeek(newYear, context.DateSystem) - first + 7) % 7;
        return FormulaValue.Number(Math.Floor((day - newYear + before) / 7.0) + 1);
    }

    /// <summary>The week of the year by ISO 8601: a week belongs to the year its Thursday is in.</summary>
    private static int IsoWeek(int day, ExcelDateSystem dateSystem)
    {
        int thursday = day - ((CalendarDay.DayOfWeek(day, dateSystem) + 6) % 7) + 3;
        if (thursday < (dateSystem == ExcelDateSystem.Date1904 ? 0 : 1))
            return dateSystem == ExcelDateSystem.Date1904 ? 53 : 52;

        int newYear = CalendarDay.NewYear(CalendarDay.Of(thursday, dateSystem).Year, dateSystem);
        return ((thursday - newYear) / 7) + 1;
    }

    /// <summary>The day a week begins with by the types <c>WEEKDAY</c> and <c>WEEKNUM</c> share, zero for Sunday.</summary>
    private static int? FirstDayOfWeek(double type) => type switch
    {
        1 or 17 => 0,
        2 or 11 => 1,
        >= 12 and <= 16 => (int)type - 10,
        _ => null,
    };

    /// <summary><c>EDATE</c> and <c>EOMONTH</c>.</summary>
    private static FormulaValue Shift(EvalContext context, ReadOnlySpan<FormulaValue> args, bool endOfMonth)
    {
        if (!TryDay(context, args[0], out int day, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double months, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return CalendarDay.Of(day, context.DateSystem).AddMonths(Math.Truncate(months), endOfMonth, context.DateSystem) is { } shifted
            ? CalendarDay.ValueOf(shifted, context.DateSystem)
            : FormulaValue.Error(ExcelError.Number);
    }

    private static FormulaValue Days(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        TryDay(context, args[0], out int end, out CellValue error) && TryDay(context, args[1], out int start, out error)
            ? FormulaValue.Number(end - start)
            : FormulaValue.Scalar(error);

    /// <summary>
    /// <c>DATEDIF(start, end, unit)</c>. The days beyond whole months or years are counted the way
    /// Excel does, from the day of the start in the month or the year of the end. A month too
    /// short to have it goes on into the next one, so 31 January to 1 March comes to -2.
    /// </summary>
    private static FormulaValue DateDif(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        ExcelDateSystem system = context.DateSystem;
        if (!TryDay(context, args[0], out int first, out CellValue error) ||
            !TryDay(context, args[1], out int last, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (first > last)
            return FormulaValue.Error(ExcelError.Number);

        CalendarDay start = CalendarDay.Of(first, system);
        CalendarDay end = CalendarDay.Of(last, system);
        int unfinished = end.Day < start.Day ? 1 : 0;
        int months = ((end.Year - start.Year) * 12) + end.Month - start.Month - unfinished;
        switch (Args.Text(context, args[2]).ToUpperInvariant())
        {
            case "D":
                return FormulaValue.Number(last - first);
            case "M":
                return FormulaValue.Number(months);
            case "Y":
                return FormulaValue.Number(months / 12);
            case "YM":
                return FormulaValue.Number(months % 12);

            case "MD":
                (int year, int month) = Math.DivRem((end.Year * 12) + end.Month - 1 - unfinished, 12);
                return FormulaValue.Number(last - (CalendarDay.StartOfMonth(year, month + 1, system) + start.Day - 1));

            // Before the day has come round again, it is what was left of the first year and what
            // has gone by of the last one.
            case "YD":
                return FormulaValue.Number(end.Month - unfinished >= start.Month
                    ? last - (CalendarDay.StartOfMonth(end.Year, start.Month, system) + start.Day - 1)
                    : CalendarDay.NewYear(start.Year + 1, system) - first + last - CalendarDay.NewYear(end.Year, system));

            default:
                return FormulaValue.Error(ExcelError.Number);
        }
    }

    private static FormulaValue DateValue(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        return TryParseDate(Args.Text(context, args[0]), context.DateSystem, out DateTime date)
            ? FormulaValue.Number(ExcelSerialDate.FromDateTime(date.Date, context.DateSystem))
            : FormulaValue.Error(ExcelError.Value);
    }

    private static FormulaValue TimeValue(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]);
        return DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.NoCurrentDateDefault, out DateTime date)
            ? FormulaValue.Number(date.TimeOfDay.TotalDays)
            : FormulaValue.Error(ExcelError.Value);
    }

    /// <summary>
    /// Reads text as a date or a time or both. A time alone is one of the day with the number
    /// zero, and there is no date before the first day of the date system.
    /// </summary>
    internal static bool TryParseDate(string text, ExcelDateSystem dateSystem, out DateTime date)
    {
        if (!DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.NoCurrentDateDefault, out date))
            return false;

        DateTime first = dateSystem == ExcelDateSystem.Date1904 ? new DateTime(1904, 1, 1) : new DateTime(1900, 1, 1);
        if (date.Date == DateTime.MinValue)
            date = (dateSystem == ExcelDateSystem.Date1904 ? first : first.AddDays(-1)) + date.TimeOfDay;
        else if (date < first)
            return false;
        return true;
    }

    /// <summary>Reads an argument as a whole day, by the number the day has in the workbook's date system.</summary>
    internal static bool TryDay(EvalContext context, in FormulaValue value, out int day, out CellValue error)
    {
        bool isDate = TrySerial(context, value, out double serial, out error);
        day = (int)serial;
        return isDate;
    }

    /// <summary>Reads an argument as the number of a day and a time, which has to be one the calendar has.</summary>
    private static bool TrySerial(EvalContext context, in FormulaValue value, out double serial, out CellValue error)
    {
        CellValue scalar = Operators.Dereference(value, context);
        if (scalar.IsText && TryParseDate(scalar.GetText(), context.DateSystem, out DateTime date))
        {
            serial = ExcelSerialDate.FromDateTime(date, context.DateSystem);
            error = CellValue.Blank;
            return true;
        }

        if (!Args.TryNumber(context, FormulaValue.Scalar(scalar), out serial, out error))
            return false;
        if (serial >= 0 && serial < CalendarDay.LastSerial(context.DateSystem) + 1.0)
            return true;

        serial = 0;
        error = CellValue.Error(ExcelError.Number);
        return false;
    }

    /// <summary>
    /// Reads an argument as a date, accepting serial numbers and date text. Shared with the
    /// day-count and securities functions, which all take dates.
    /// </summary>
    internal static bool TryDate(EvalContext context, in FormulaValue value, out DateTime date, out CellValue error)
    {
        date = default;
        CellValue scalar = Operators.Dereference(value, context);
        if (scalar.IsDateTime)
        {
            date = scalar.GetDateTime();
            error = CellValue.Blank;
            return true;
        }

        if (scalar.IsText && TryParseDate(scalar.GetText(), context.DateSystem, out date))
        {
            error = CellValue.Blank;
            return true;
        }

        if (!Args.TryNumber(context, value, out double serial, out error))
            return false;

        if (serial < 0)
        {
            error = CellValue.Error(ExcelError.Number);
            return false;
        }

        if (ExcelSerialDate.TryToDateTime(serial, context.DateSystem, out date))
            return true;

        error = CellValue.Error(ExcelError.Number);
        return false;
    }
}
