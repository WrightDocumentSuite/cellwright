using System.Globalization;
using System.Text;

namespace Cellwright.Styles;

/// <summary>
/// Renders a serial number through a date or time section. The one genuinely tricky part is
/// <c>m</c>, which is a month or minutes depending on the letters around it.
/// </summary>
internal static class DateTimeSectionRenderer
{
    /// <summary>
    /// Renders a serial number, or answers <see langword="null"/> where Excel fills the cell with
    /// number signs because the calendar has no such date.
    /// </summary>
    /// <param name="section">The section of the format code.</param>
    /// <param name="serial">The number, without its sign where the section writes the sign itself.</param>
    /// <param name="plan">What the section asks for.</param>
    /// <param name="culture">The culture of the separators, and of the names where the section names no language.</param>
    /// <param name="dateSystem">The date system of the workbook.</param>
    /// <param name="sectionSpellsOutSign">Whether the number is a negative one that came without its sign.</param>
    /// <param name="forText">Whether the result is the text of <c>TEXT</c>, where a reserved width is a space.</param>
    public static string? Render(
        string section, double serial, in FormatPlan plan, CultureInfo culture, ExcelDateSystem dateSystem,
        bool sectionSpellsOutSign, bool forText)
    {
        // Round once at the displayed precision. A carry from 59.9998 must also
        // update minutes, hours and the date, including bracketed elapsed totals.
        int places = Math.Min(3, plan.DecimalDigits);
        long unit = places switch { 1 => 100, 2 => 10, 3 => 1, _ => 1000 };
        double milliseconds = Math.Round(Math.Abs(serial) * TimeSpan.MillisecondsPerDay / unit,
            MidpointRounding.AwayFromZero) * unit;

        // Nothing comes before the first day of the calendar that starts in 1900, and neither goes
        // past the year 9999. The one that starts in 1904 shows a negative number as the date just
        // as far behind its first day, with a minus in front. An elapsed total needs no calendar:
        // it may be of any length and either sign.
        double days = milliseconds / TimeSpan.MillisecondsPerDay;
        bool isNegative = serial < 0 || sectionSpellsOutSign;
        bool hasDate = ExcelSerialDate.TryToDateTime(days, dateSystem, out DateTime moment) &&
            (!isNegative || dateSystem == ExcelDateSystem.Date1904);
        if (!hasDate)
        {
            if (!plan.IsElapsed || !double.IsFinite(milliseconds))
                return null;
            moment = DateTime.MinValue.AddMilliseconds(milliseconds % TimeSpan.MillisecondsPerDay);
        }

        int day = moment.Day;
        int weekday = (int)moment.DayOfWeek;
        if (hasDate && dateSystem == ExcelDateSystem.Date1900 && days < 61)
        {
            // The serial calendar includes January 0 and February 29, 1900.
            // Keep the correct month for name tokens and render the day separately.
            int serialDay = (int)days;
            if (serialDay == 0)
            {
                moment = moment.AddDays(1);
                day = 0;
            }
            else if (serialDay == 60)
                day = 29;
            weekday = (serialDay + 6) % 7;
        }

        var builder = new StringBuilder();
        if (serial < 0)
            builder.Append(culture.NumberFormat.NegativeSign);

        LanguageNames? names = LanguageNames.In(section);
        int hour = plan.HasMeridiem ? TwelveHour(moment.Hour) : moment.Hour;

        // Hours or seconds went before, and no m has used them up yet: the next one is minutes,
        // even with a day or a year in between.
        bool minutesAreNext = false;

        for (int i = 0; i < section.Length; i++)
        {
            char c = section[i];
            switch (c)
            {
                case '"':
                    int end = NumberFormatRenderer.SkipQuoted(section, i);
                    builder.Append(section, i + 1, end - i - 1);
                    i = end;
                    break;

                case '[' when ElapsedUnitAt(section, i) is var elapsed and not '\0':
                {
                    int closing = NumberFormatRenderer.SkipBracket(section, i);
                    AppendTotal(
                        builder, elapsed, closing - i - 1,
                        plan.IsElapsed ? milliseconds : milliseconds % TimeSpan.MillisecondsPerDay);
                    minutesAreNext = elapsed != 'm';
                    i = closing;
                    break;
                }

                case '[':
                    i = NumberFormatRenderer.AppendBracket(builder, section, i);
                    break;

                case '\\' when i + 1 < section.Length:
                    builder.Append(section[++i]);
                    break;

                case '_' or '*':
                    if (c == '_' && forText && i + 1 < section.Length)
                        builder.Append(' ');
                    i++;
                    break;

                case 'y' or 'Y' or 'd' or 'D' when !hasDate:
                    return null;

                case 'y' or 'Y':
                    i = AppendYear(builder, section, i, moment, culture);
                    break;

                case 'd' or 'D':
                    i = AppendDay(builder, section, i, day, weekday, names, culture);
                    break;

                case 'h' or 'H' or 'm' or 'M' or 's' or 'S' when char.ToLowerInvariant(c) == plan.ElapsedUnit:
                {
                    int count = Run(section, i);
                    AppendTotal(builder, plan.ElapsedUnit, count, milliseconds);
                    i += count - 1;
                    break;
                }

                case 'h' or 'H':
                    i = AppendPadded(builder, section, i, hour);
                    minutesAreNext = true;
                    break;

                case 's' or 'S':
                    i = AppendSeconds(builder, section, i, moment, culture);
                    minutesAreNext = true;
                    break;

                case 'm' or 'M' when plan.IsElapsed:
                    i = AppendPadded(builder, section, i, moment.Minute);
                    break;

                case NumberFormatRenderer.ExplicitMinute:
                    i = AppendPadded(builder, section, i, moment.Minute);
                    minutesAreNext = false;
                    break;

                case '.' when i + 1 < section.Length && section[i + 1] == '0':
                {
                    int count = Run(section, i + 1);
                    builder.Append(culture.NumberFormat.NumberDecimalSeparator);
                    string digits = moment.Millisecond.ToString("000", CultureInfo.InvariantCulture);
                    builder.Append(digits, 0, Math.Min(count, 3)).Append('0', Math.Max(0, count - 3));
                    i += count;
                    break;
                }

                case 'm' or 'M':
                    int width = Run(section, i);
                    if (width <= 2 && (minutesAreNext || SecondsFollow(section, i + width)))
                        AppendPadded(builder, section, i, moment.Minute);
                    else
                        AppendMonth(builder, width, moment, names, culture);
                    minutesAreNext = false;
                    i += width - 1;
                    break;

                case 'A' or 'a':
                    int consumed = AppendMeridiem(builder, section, i, moment, names);
                    if (consumed == 0)
                        builder.Append(c);
                    i += consumed;
                    break;

                case '/':
                    builder.Append(culture.DateTimeFormat.DateSeparator);
                    break;

                default:
                    builder.Append(c);
                    break;
            }
        }

        return builder.ToString();
    }

    /// <summary>The unit the part in brackets at a position counts, or none.</summary>
    private static char ElapsedUnitAt(string section, int position)
    {
        int end = NumberFormatRenderer.SkipBracket(section, position);
        return FormatPlan.ElapsedUnitIn(section.AsSpan(position + 1, Math.Max(0, end - position - 1)));
    }

    // An elapsed component is a total rather than a clock reading. The milliseconds are whole, so
    // a quotient short of a whole number is short of it by more than a double rounds.
    private static void AppendTotal(StringBuilder builder, char component, int width, double milliseconds)
    {
        long unit = component switch
        {
            'h' => TimeSpan.MillisecondsPerHour,
            'm' => TimeSpan.MillisecondsPerMinute,
            's' => TimeSpan.MillisecondsPerSecond,
            _ => 0,
        };

        if (unit != 0)
            builder.Append(Math.Floor(milliseconds / unit).ToString("0", CultureInfo.InvariantCulture).PadLeft(width, '0'));
    }

    private static int AppendYear(StringBuilder builder, string section, int position, DateTime moment, CultureInfo culture)
    {
        int count = Run(section, position);
        builder.Append(count <= 2
            ? (moment.Year % 100).ToString("00", culture)
            : moment.Year.ToString("0000", culture));
        return position + count - 1;
    }

    private static int AppendDay(
        StringBuilder builder, string section, int position, int day, int weekday, LanguageNames? names, CultureInfo culture)
    {
        int count = Run(section, position);
        builder.Append(count switch
        {
            1 => day.ToString(culture),
            2 => day.ToString("00", culture),
            3 => (names?.ShortDays ?? culture.DateTimeFormat.AbbreviatedDayNames)[weekday],
            _ => (names?.Days ?? culture.DateTimeFormat.DayNames)[weekday],
        });
        return position + count - 1;
    }

    private static int AppendSeconds(StringBuilder builder, string section, int position, DateTime moment, CultureInfo culture)
    {
        int count = Run(section, position);
        builder.Append(count >= 2 ? moment.Second.ToString("00", culture) : moment.Second.ToString(culture));
        return position + count - 1;
    }

    private static void AppendMonth(
        StringBuilder builder, int width, DateTime moment, LanguageNames? names, CultureInfo culture) =>
        builder.Append(width switch
        {
            1 => moment.Month.ToString(culture),
            2 => moment.Month.ToString("00", culture),
            3 => (names?.ShortMonths ?? culture.DateTimeFormat.AbbreviatedMonthNames)[moment.Month - 1],
            4 => (names?.Months ?? culture.DateTimeFormat.MonthNames)[moment.Month - 1],
            _ => (names?.Months ?? culture.DateTimeFormat.MonthNames)[moment.Month - 1][..1],
        });

    /// <summary>
    /// Whether the next date or time letter is a second, or a decimal of one, which makes minutes
    /// of the <c>m</c> before it. Literals, brackets and the AM/PM marker may stand in between.
    /// </summary>
    private static bool SecondsFollow(string section, int position)
    {
        for (int i = position; i < section.Length; i++)
        {
            switch (section[i])
            {
                case '"':
                    i = NumberFormatRenderer.SkipQuoted(section, i);
                    break;

                case '[' when ElapsedUnitAt(section, i) != '\0':
                    return false;

                case '[':
                    i = NumberFormatRenderer.SkipBracket(section, i);
                    break;

                case '\\' or '_' or '*':
                    i++;
                    break;

                case 'A' or 'a':
                    i += MeridiemLength(section, i);
                    break;

                case 's' or 'S':
                    return true;

                case '.' when i + 1 < section.Length && section[i + 1] == '0':
                    return true;

                case 'y' or 'Y' or 'd' or 'D' or 'h' or 'H' or 'm' or 'M' or NumberFormatRenderer.ExplicitMinute:
                    return false;

                default:
                    break;
            }
        }

        return false;
    }

    private static int AppendPadded(StringBuilder builder, string section, int position, int value)
    {
        int count = Run(section, position);
        builder.Append(count >= 2
            ? value.ToString("00", CultureInfo.InvariantCulture)
            : value.ToString(CultureInfo.InvariantCulture));
        return position + count - 1;
    }

    /// <summary>Writes the meridiem marker and returns how many extra characters it consumed.</summary>
    private static int AppendMeridiem(StringBuilder builder, string section, int position, DateTime moment, LanguageNames? names)
    {
        int extra = MeridiemLength(section, position);
        if (extra > 0 && names is not null)
            builder.Append(names.Meridiem[moment.Hour < 12 ? 0 : 1]);
        else if (extra == "AM/PM".Length - 1)
            builder.Append(moment.Hour < 12 ? "AM" : "PM");
        else if (extra > 0)
            builder.Append(moment.Hour < 12 ? section[position] : section[position + 2]);
        return extra;
    }

    /// <summary>How many characters follow the first one of a meridiem marker; 0 where there is none.</summary>
    private static int MeridiemLength(string section, int position)
    {
        ReadOnlySpan<char> rest = section.AsSpan(position);
        return rest.StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase) ? "AM/PM".Length - 1
            : rest.StartsWith("A/P", StringComparison.OrdinalIgnoreCase) ? "A/P".Length - 1
            : 0;
    }

    private static int TwelveHour(int hour) => hour % 12 == 0 ? 12 : hour % 12;

    /// <summary>Length of the run of the same letter starting at <paramref name="position"/>.</summary>
    private static int Run(string section, int position)
    {
        char first = char.ToLowerInvariant(section[position]);
        int count = 1;
        while (position + count < section.Length && char.ToLowerInvariant(section[position + count]) == first)
            count++;
        return count;
    }
}
