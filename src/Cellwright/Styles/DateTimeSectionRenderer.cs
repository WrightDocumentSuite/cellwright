using System.Globalization;
using System.Text;

namespace Cellwright.Styles;

/// <summary>
/// Renders a serial number through a date or time section. The one genuinely tricky part is
/// <c>m</c>: it means a month next to a year or a day, and minutes next to an hour or a second.
/// </summary>
internal static class DateTimeSectionRenderer
{
    public static string Render(
        string section, double serial, in FormatPlan plan, CultureInfo culture, ExcelDateSystem dateSystem)
    {
        var builder = new StringBuilder();
        if (serial < 0 && plan.IsElapsed)
            builder.Append(culture.NumberFormat.NegativeSign);

        // Round once at the displayed precision. A carry from 59.9998 must also
        // update minutes, hours and the date, including bracketed elapsed totals.
        int places = Math.Min(3, plan.DecimalDigits);
        long unit = places switch { 1 => 100, 2 => 10, 3 => 1, _ => 1000 };
        double milliseconds = Math.Round(Math.Abs(serial) * TimeSpan.MillisecondsPerDay / unit,
            MidpointRounding.AwayFromZero) * unit;
        TimeSpan elapsed = TimeSpan.FromMilliseconds(milliseconds);

        // An elapsed format has no calendar behind it, and a negative serial has no date at all;
        // the time of day still comes from the fractional part in both cases.
        bool calendar = serial >= 0 && !plan.IsElapsed;
        DateTime moment = calendar
            ? ExcelSerialDate.ToDateTime(elapsed.TotalDays, dateSystem)
            : DateTime.MinValue + TimeSpan.FromTicks(elapsed.Ticks % TimeSpan.TicksPerDay);
        int day = moment.Day;
        int weekday = (int)moment.DayOfWeek;
        if (calendar && dateSystem == ExcelDateSystem.Date1900 && elapsed.Days <= 60)
        {
            // The serial calendar includes January 0 and February 29, 1900.
            // Keep the correct month for name tokens and render the day separately.
            if (elapsed.Days == 0)
            {
                moment = moment.AddDays(1);
                day = 0;
            }
            else if (elapsed.Days == 60)
                day = 29;
            weekday = (elapsed.Days + 6) % 7;
        }

        int hour = plan.HasMeridiem ? TwelveHour(moment.Hour) : moment.Hour;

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

                case '[':
                    i = AppendElapsed(builder, section, i, elapsed);
                    break;

                case '\\' when i + 1 < section.Length:
                    builder.Append(section[++i]);
                    break;

                case '_' or '*':
                    i++;
                    break;

                case 'y' or 'Y':
                    i = AppendYear(builder, section, i, moment, culture);
                    break;

                case 'd' or 'D':
                    i = AppendDay(builder, section, i, day, weekday, culture);
                    break;

                case 'h' or 'H' or 'm' or 'M' or 's' or 'S' when char.ToLowerInvariant(c) == plan.ElapsedUnit:
                {
                    int count = Run(section, i);
                    AppendTotal(builder, plan.ElapsedUnit, count, elapsed);
                    i += count - 1;
                    break;
                }

                case 'h' or 'H':
                    i = AppendPadded(builder, section, i, hour);
                    break;

                case 's' or 'S':
                    i = AppendSeconds(builder, section, i, moment, culture);
                    break;

                case 'm' or 'M' when plan.IsElapsed:
                    i = AppendPadded(builder, section, i, moment.Minute);
                    break;

                case NumberFormatRenderer.ExplicitMinute:
                    i = AppendPadded(builder, section, i, moment.Minute);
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
                    i = AppendMonthOrMinute(builder, section, i, moment, culture);
                    break;

                case 'A' or 'a':
                    int consumed = AppendMeridiem(builder, section, i, moment);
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

    /// <summary>Writes an elapsed component, which is a total rather than a clock reading.</summary>
    private static int AppendElapsed(StringBuilder builder, string section, int position, TimeSpan elapsed)
    {
        int end = NumberFormatRenderer.SkipBracket(section, position);
        ReadOnlySpan<char> body = section.AsSpan(position + 1, Math.Max(0, end - position - 1));
        if (body.IsEmpty)
            return end;

        AppendTotal(builder, char.ToLowerInvariant(body[0]), body.Length, elapsed);
        return end;
    }

    private static void AppendTotal(StringBuilder builder, char component, int width, TimeSpan elapsed)
    {
        long total = component switch
        {
            'h' => elapsed.Ticks / TimeSpan.TicksPerHour,
            'm' => elapsed.Ticks / TimeSpan.TicksPerMinute,
            's' => elapsed.Ticks / TimeSpan.TicksPerSecond,
            _ => long.MinValue,
        };

        if (total != long.MinValue)
            builder.Append(total.ToString(CultureInfo.InvariantCulture).PadLeft(width, '0'));
    }

    private static int AppendYear(StringBuilder builder, string section, int position, DateTime moment, CultureInfo culture)
    {
        int count = Run(section, position);
        builder.Append(count <= 2
            ? (moment.Year % 100).ToString("00", culture)
            : moment.Year.ToString("0000", culture));
        return position + count - 1;
    }

    private static int AppendDay(StringBuilder builder, string section, int position, int day, int weekday, CultureInfo culture)
    {
        int count = Run(section, position);
        builder.Append(count switch
        {
            1 => day.ToString(culture),
            2 => day.ToString("00", culture),
            3 => culture.DateTimeFormat.AbbreviatedDayNames[weekday],
            _ => culture.DateTimeFormat.DayNames[weekday],
        });
        return position + count - 1;
    }

    private static int AppendSeconds(StringBuilder builder, string section, int position, DateTime moment, CultureInfo culture)
    {
        int count = Run(section, position);
        builder.Append(count >= 2 ? moment.Second.ToString("00", culture) : moment.Second.ToString(culture));
        return position + count - 1;
    }

    /// <summary>
    /// Decides between month and minute. Excel reads the neighbours: an <c>m</c> that follows an
    /// hour or precedes seconds is minutes, and anything else is a month.
    /// </summary>
    private static int AppendMonthOrMinute(
        StringBuilder builder, string section, int position, DateTime moment, CultureInfo culture)
    {
        int count = Run(section, position);
        int end = position + count - 1;
        if (IsMinute(section, position, end))
        {
            builder.Append(count >= 2 ? moment.Minute.ToString("00", culture) : moment.Minute.ToString(culture));
            return end;
        }

        builder.Append(count switch
        {
            1 => moment.Month.ToString(culture),
            2 => moment.Month.ToString("00", culture),
            3 => culture.DateTimeFormat.AbbreviatedMonthNames[moment.Month - 1],
            4 => culture.DateTimeFormat.MonthNames[moment.Month - 1],
            _ => culture.DateTimeFormat.MonthNames[moment.Month - 1][..1],
        });
        return end;
    }

    private static bool IsMinute(string section, int start, int end)
    {
        for (int i = start - 1; i >= 0; i--)
        {
            char c = char.ToLowerInvariant(section[i]);
            if (c is 'h')
                return true;
            if (c is 'y' or 'd' or 's')
                return false;
            if (c is not (':' or ' ' or ']'))
                break;
            if (c == ']')
                return true;
        }

        for (int i = end + 1; i < section.Length; i++)
        {
            char c = char.ToLowerInvariant(section[i]);
            if (c is 's')
                return true;
            if (c is 'y' or 'd' or 'h')
                return false;
            if (c is not (':' or ' ' or '.'))
                break;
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
    private static int AppendMeridiem(StringBuilder builder, string section, int position, DateTime moment)
    {
        ReadOnlySpan<char> rest = section.AsSpan(position);
        if (rest.StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase))
        {
            builder.Append(moment.Hour < 12 ? "AM" : "PM");
            return "AM/PM".Length - 1;
        }

        if (rest.StartsWith("A/P", StringComparison.OrdinalIgnoreCase))
        {
            builder.Append(moment.Hour < 12 ? rest[0] : rest[2]);
            return "A/P".Length - 1;
        }

        return 0;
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
