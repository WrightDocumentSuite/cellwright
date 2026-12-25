using System.Globalization;
using Cellwright.Formulas.Functions;

namespace Cellwright.Formulas;

/// <summary>
/// Text that stands for a number: an amount, a fraction, a date or a time. Arithmetic, <c>VALUE</c>,
/// the criteria of <c>COUNTIF</c> and every function that wants a number read it by the same rules.
/// </summary>
/// <remarks>
/// The rules were measured with Excel on some 7,000 texts, see docs/formulas.md. Which character
/// separates thousands, whether the day or the month comes first and what the months are called
/// depends on the machine there; here it is always as in the United States.
/// </remarks>
internal static class NumberText
{
    // The powers of ten a number may begin with, and those a zero may be written with.
    private const int HighestPower = 307;
    private const int LowestPower = -309;
    private const int FurthestPowerOfZero = 308;

    /// <summary>Longer text is not looked at, whatever it says.</summary>
    private const int Longest = 255;

    private const int SignificantDigits = 15;
    private const int LongestMoment = 64;
    private const int LargestFractionPart = 32767;
    private const int SecondsPerDay = 86_400;

    private static readonly string[] s_months =
    [
        "January", "February", "March", "April", "May", "June",
        "July", "August", "September", "October", "November", "December",
    ];

    // The powers of ten a double holds exactly.
    private static readonly double[] s_powers =
    [
        1E0, 1E1, 1E2, 1E3, 1E4, 1E5, 1E6, 1E7, 1E8, 1E9, 1E10, 1E11,
        1E12, 1E13, 1E14, 1E15, 1E16, 1E17, 1E18, 1E19, 1E20, 1E21, 1E22,
    ];

    /// <summary>Reads text as a number the way arithmetic does.</summary>
    public static bool TryRead(ReadOnlySpan<char> text, ExcelDateSystem dateSystem, out double number)
    {
        // Blanks may stand before an amount, but not before a date or a time.
        ReadOnlySpan<char> trimmed = text.Trim(' ');
        if (text.Length <= Longest && trimmed.Length > 0 && MayBegin(trimmed[0]))
        {
            return TryReadAmount(trimmed, out number) ||
                (text[0] != ' ' && TryReadMoment(trimmed, dateSystem, out number));
        }

        number = 0;
        return false;
    }

    /// <summary>
    /// Reads text as a date, a time or both, in either order. A time on its own is less than a day
    /// unless it has more than 24 hours, and there is no date before the first of the date system.
    /// </summary>
    public static bool TryReadMoment(ReadOnlySpan<char> text, ExcelDateSystem dateSystem, out double serial)
    {
        serial = 0;
        text = text.Trim(' ');
        if (text.Length is 0 or > LongestMoment)
            return false;
        if (TryReadTime(text, out serial))
            return true;
        if (TryReadDate(text, dateSystem, out int day))
        {
            serial = day;
            return true;
        }

        // A date in Chinese or Japanese goes without a time.
        for (int i = 1; i < text.Length - 1; i++)
        {
            if (text[i] != ' ' || text.Contains('年'))
                continue;

            ReadOnlySpan<char> left = text[..i].TrimEnd(' ');
            ReadOnlySpan<char> right = text[i..].TrimStart(' ');
            if ((TryReadDate(left, dateSystem, out day) && TryReadTime(right, out double time)) ||
                (TryReadTime(left, out time) && TryReadDate(right, dateSystem, out day)))
            {
                serial = day + time;
                return true;
            }
        }

        return false;
    }

    // Most text begins with a letter, and few letters begin a month.
    private static bool MayBegin(char first) =>
        char.IsAsciiDigit(first) || first is '+' or '-' or '(' or '.' or '%' or '$' or '€' ||
        (char.IsAsciiLetter(first) && "JFMASOND".Contains(char.ToUpperInvariant(first), StringComparison.Ordinal));

    /// <summary>
    /// Reads a number or a fraction with a sign or brackets around it, which stand for a minus, and
    /// a percent sign or a currency, but not both.
    /// </summary>
    private static bool TryReadAmount(ReadOnlySpan<char> text, out double number)
    {
        number = 0;
        bool isSigned = false;
        bool isNegative = false;
        bool isPercent = false;
        bool isMoney = false;
        while (true)
        {
            text = text.Trim(' ');
            if (text.IsEmpty)
                return false;

            char first = text[0];
            char last = text[^1];
            if (last is '%' || first is '%')
            {
                if (isPercent || isMoney)
                    return false;
                isPercent = true;
                text = last == '%' ? text[..^1] : text[1..];
            }
            else if (last is '€' || first is '€' or '$')
            {
                if (isPercent || isMoney)
                    return false;
                isMoney = true;
                text = last == '€' ? text[..^1] : text[1..];
            }
            else if (first is '+' or '-' or '(')
            {
                if (isSigned || (first == '(' && last != ')'))
                    return false;
                isSigned = true;
                isNegative = first != '+';
                text = first == '(' ? text[1..^1] : text[1..];
            }
            else
            {
                break;
            }
        }

        if (!TryReadDigits(text, isPercent, out number))
        {
            if (!TryReadFraction(text, out number))
                return false;
            number = isPercent ? number / 100 : number;
        }

        number = isNegative ? -number : number;
        return true;
    }

    /// <summary>
    /// Reads digits with a point and an exponent. Digits after the fifteenth count as zeros. The
    /// commas have three digits or more behind each of them, and none after a zero at the start.
    /// </summary>
    /// <param name="text">The digits, without a sign.</param>
    /// <param name="isPercent">Whether they are hundredths, which moves the limits of the exponent.</param>
    /// <param name="number">What they come to.</param>
    private static bool TryReadDigits(ReadOnlySpan<char> text, bool isPercent, out double number)
    {
        number = 0;
        long mantissa = 0;
        int kept = 0;
        int power = 0;
        int sinceComma = -1;
        bool hasDigits = false;
        bool hasPoint = false;
        int i = 0;
        for (; i < text.Length && text[i] is not ('e' or 'E'); i++)
        {
            char c = text[i];
            if (c == ',')
            {
                if (!hasDigits || hasPoint || text[0] == '0' || sinceComma is >= 0 and < 3)
                    return false;
                sinceComma = 0;
            }
            else if (c == '.')
            {
                if (hasPoint || sinceComma is >= 0 and < 3)
                    return false;
                hasPoint = true;
                sinceComma = -1;
            }
            else if (char.IsAsciiDigit(c))
            {
                hasDigits = true;
                sinceComma += sinceComma >= 0 ? 1 : 0;
                bool isKept = kept < SignificantDigits;
                if (isKept)
                {
                    mantissa = (mantissa * 10) + (c - '0');
                    kept += mantissa > 0 ? 1 : 0;
                }

                power += (isKept, hasPoint) switch { (true, true) => -1, (false, false) => 1, _ => 0 };
            }
            else
            {
                return false;
            }
        }

        if (!hasDigits || sinceComma is >= 0 and < 3)
            return false;
        if (i < text.Length)
        {
            if (!TryReadExponent(text[(i + 1)..], out int exponent))
                return false;
            power += exponent;
        }

        int smaller = isPercent ? 2 : 0;
        if (mantissa == 0)
            return Math.Abs(power - smaller) <= FurthestPowerOfZero;
        if (power - smaller + kept - 1 is < LowestPower or > HighestPower)
            return false;

        number = power switch
        {
            >= 0 and <= 22 => mantissa * s_powers[power],
            < 0 and >= -22 => mantissa / s_powers[-power],
            _ => double.Parse($"{mantissa}E{power}", NumberStyles.AllowExponent, CultureInfo.InvariantCulture),
        };
        if (isPercent)
        {
            number = double.IsFinite(number)
                ? number / 100
                : double.Parse($"{mantissa}E{power - smaller}", NumberStyles.AllowExponent, CultureInfo.InvariantCulture);
        }

        return true;
    }

    private static bool TryReadExponent(ReadOnlySpan<char> text, out int exponent)
    {
        exponent = 0;
        bool isNegative = text is ['-', ..];
        if (text is ['-' or '+', ..])
            text = text[1..];
        if (text.IsEmpty || text.ContainsAnyExceptInRange('0', '9'))
            return false;

        // What is out of range is so by far.
        foreach (char c in text)
            exponent = Math.Min((exponent * 10) + (c - '0'), 100_000);
        exponent = isNegative ? -exponent : exponent;
        return true;
    }

    /// <summary>Reads a whole number and a fraction, <c>1 1/2</c>. Without the whole number it is a date.</summary>
    private static bool TryReadFraction(ReadOnlySpan<char> text, out double number)
    {
        number = 0;
        int blank = text.IndexOf(' ');
        int slash = text.IndexOf('/');
        if (blank < 1 || slash < blank || text[..blank].ContainsAnyExceptInRange('0', '9') ||
            !TryReadSmall(text[(blank + 1)..slash], 5, out int numerator) ||
            !TryReadSmall(text[(slash + 1)..], 5, out int denominator) ||
            numerator > LargestFractionPart || denominator is 0 or > LargestFractionPart ||
            !TryReadDigits(text[..blank], isPercent: false, out double whole))
        {
            return false;
        }

        number = whole + ((double)numerator / denominator);
        return true;
    }

    /// <summary>
    /// Reads <c>h:m</c> or <c>h:m:s</c>, or only the hour before AM or PM. One of the parts may be
    /// past its limit, as in <c>36:00</c> or <c>0:90</c>, but not two, and none beside AM or PM.
    /// Seconds have decimals, of which three count.
    /// </summary>
    private static bool TryReadTime(ReadOnlySpan<char> text, out double days)
    {
        days = 0;
        bool hasHalf = TryCutHalfOfDay(ref text, out bool isAfternoon);
        int colon = text.IndexOf(':');
        if (colon < 0)
        {
            if (!hasHalf || !TryReadPart(text, out int alone) || alone > 12)
                return false;
            days = ((alone % 12) + (isAfternoon ? 12 : 0)) / 24.0;
            return true;
        }

        ReadOnlySpan<char> rest = text[(colon + 1)..].Trim(' ');
        int milliseconds = 0;
        int point = rest.IndexOf('.');
        int second = rest.IndexOf(':');
        if (point >= 0)
        {
            // Minutes and seconds with decimals may end with a colon: 1:30.5:
            ReadOnlySpan<char> decimals = rest[(point + 1)..];
            if (second > point && decimals is [_, .., ':'])
            {
                decimals = decimals[..^1];
                second = -1;
            }

            if (!TryReadMilliseconds(decimals, out milliseconds) || (hasHalf && decimals.IsEmpty))
                return false;
            rest = rest[..point];

            // Hours and minutes may end with a point as well: 1:30.
            if (decimals.IsEmpty && second < 0)
                point = -1;
        }

        if (!TryReadPart(text[..colon], out int hours) ||
            !TryReadPart(second < 0 ? rest : rest[..second], out int minutes, mayBeEmpty: second < 0 && !hasHalf && point < 0))
        {
            return false;
        }

        int seconds = 0;
        if (second >= 0 && !TryReadPart(rest[(second + 1)..], out seconds, mayBeEmpty: point < 0 && !hasHalf))
            return false;

        // With a point and two parts these are minutes and seconds: 1:30.5.
        if (point >= 0 && second < 0)
            (hours, minutes, seconds) = (0, hours, minutes);

        int excesses = (hours >= 24 ? 1 : 0) + (minutes >= 60 ? 1 : 0) + (seconds >= 60 ? 1 : 0);
        if (excesses > (hasHalf ? 0 : 1) || (hasHalf && hours > 12))
            return false;

        if (hasHalf)
            hours = (hours % 12) + (isAfternoon ? 12 : 0);
        days = ((hours * 3600) + (minutes * 60) + seconds + (milliseconds / 1000.0)) / SecondsPerDay;
        return true;
    }

    // The fourth decimal rounds the third, and those behind it do not count.
    private static bool TryReadMilliseconds(ReadOnlySpan<char> decimals, out int milliseconds)
    {
        milliseconds = 0;
        if (decimals.ContainsAnyExceptInRange('0', '9'))
            return false;

        for (int i = 0; i < 3; i++)
            milliseconds = (milliseconds * 10) + (i < decimals.Length ? decimals[i] - '0' : 0);
        if (decimals.Length > 3 && decimals[3] >= '5')
            milliseconds++;
        return true;
    }

    /// <summary>
    /// Takes AM, PM or one letter of them off the end, with or without a point behind it. A blank
    /// has to stand before it.
    /// </summary>
    private static bool TryCutHalfOfDay(ref ReadOnlySpan<char> text, out bool isAfternoon)
    {
        int blank = text.LastIndexOf(' ');
        ReadOnlySpan<char> half = text[(blank + 1)..];
        if (half is [.., '.'])
            half = half[..^1];
        isAfternoon = half is ['p' or 'P', ..];
        if (blank < 1 || half is not (['a' or 'A' or 'p' or 'P'] or ['a' or 'A' or 'p' or 'P', 'm' or 'M']))
            return false;

        text = text[..blank].TrimEnd(' ');
        return true;
    }

    // Four digits at most, and a zero only before one other.
    private static bool TryReadPart(ReadOnlySpan<char> text, out int value, bool mayBeEmpty = false)
    {
        text = text.Trim(' ');
        value = 0;
        return text.IsEmpty ? mayBeEmpty : TryReadSmall(text, 4, out value) && (text[0] != '0' || text.Length <= 2);
    }

    private static bool TryReadSmall(ReadOnlySpan<char> text, int maxDigits, out int value)
    {
        value = 0;
        if (text.IsEmpty || text.Length > maxDigits)
            return false;

        foreach (char c in text)
        {
            if (!char.IsAsciiDigit(c))
                return false;
            value = (value * 10) + (c - '0');
        }

        return true;
    }

    /// <summary>
    /// Reads a date: <c>1/15/2020</c> with dashes or slashes, the year first if it has four digits,
    /// or with the name of the month. Without a year it is one of this year. Where the second part
    /// cannot be a day it is the year, and the date the first of the month: <c>2/30</c> is in 1930,
    /// and so is <c>1930-02</c>.
    /// </summary>
    private static bool TryReadDate(ReadOnlySpan<char> text, ExcelDateSystem dateSystem, out int serial)
    {
        serial = 0;
        if (text.Contains('年'))
            return TryReadEastAsianDate(text, dateSystem, out serial);
        if (!TryCutPart(ref text, out ReadOnlySpan<char> first, out char separator) ||
            !TryCutPart(ref text, out ReadOnlySpan<char> second, out char nextSeparator))
        {
            return false;
        }

        ReadOnlySpan<char> third = [];
        if (nextSeparator != '\0' && (!TryCutPart(ref text, out third, out char last) || last != '\0'))
            return false;

        if (TryReadMonth(first, out int month))
        {
            if (third.IsEmpty)
                return separator != ',' && TryReadMonthAnd(second, month, dateSystem, out serial);
            return TryReadYear(third, out int year) && TryGetSerial(year, month, second, dateSystem, out serial);
        }

        if (TryReadMonth(second, out month))
        {
            int year = DateTime.Today.Year;
            return (third.IsEmpty ? separator != ',' : TryReadYear(third, out year)) &&
                TryGetSerial(year, month, first, dateSystem, out serial);
        }

        // Without a name nothing but a dash or a slash makes a date of the numbers.
        if (separator is not ('/' or '-'))
            return false;
        bool isYearFirst = first.Length == 4;
        if (third.IsEmpty && !isYearFirst)
        {
            return TryReadSmall(first, 2, out month) && second.ContainsAnyExcept('0') &&
                TryReadMonthAnd(second, month, dateSystem, out serial);
        }

        if (third.IsEmpty)
            third = "1";
        else if (nextSeparator is not ('/' or '-'))
            return false;

        return TryReadSmall(isYearFirst ? second : first, 2, out month) &&
            TryReadYear(isYearFirst ? first : third, out int given) &&
            TryGetSerial(given, month, isYearFirst ? third : second, dateSystem, out serial);
    }

    /// <summary>
    /// Reads <c>2024年1月2日</c> or <c>2024年1月</c>. Only an Excel set up for Chinese or Japanese does,
    /// but there is no other way to take it.
    /// </summary>
    private static bool TryReadEastAsianDate(ReadOnlySpan<char> text, ExcelDateSystem dateSystem, out int serial)
    {
        serial = 0;
        int yearEnd = text.IndexOf('年');
        int monthEnd = text.IndexOf('月');
        if (yearEnd != 4 || monthEnd < yearEnd)
            return false;

        ReadOnlySpan<char> day = text[(monthEnd + 1)..];
        if (day.IsEmpty)
            day = "1";
        else if (day[^1] == '日')
            day = day[..^1];
        else
            return false;

        return TryReadYear(text[..yearEnd], out int year) &&
            TryReadSmall(text[(yearEnd + 1)..monthEnd], 2, out int month) &&
            TryGetSerial(year, month, day, dateSystem, out serial);
    }

    private static bool TryReadMonthAnd(ReadOnlySpan<char> dayOrYear, int month, ExcelDateSystem dateSystem, out int serial) =>
        TryGetSerial(DateTime.Today.Year, month, dayOrYear, dateSystem, out serial) ||
        (TryReadYear(dayOrYear, out int year) && TryGetSerial(year, month, "1", dateSystem, out serial));

    /// <summary>
    /// Cuts off the digits or the letters at the start and what separates them from the rest: a
    /// dash, a slash or a comma with blanks around it, only blanks, or nothing at all.
    /// </summary>
    private static bool TryCutPart(scoped ref ReadOnlySpan<char> text, out ReadOnlySpan<char> part, out char separator)
    {
        separator = '\0';
        int end = 0;
        while (end < text.Length && char.IsAsciiDigit(text[end]))
            end++;
        if (end == 0)
        {
            while (end < text.Length && char.IsAsciiLetter(text[end]))
                end++;
        }

        part = text[..end];
        ReadOnlySpan<char> rest = text[end..].TrimStart(' ');
        if (part.IsEmpty || rest.IsEmpty)
        {
            text = [];
            return !part.IsEmpty;
        }

        separator = rest[0] is '/' or '-' or ',' ? rest[0] : ' ';
        text = separator == ' ' ? rest : rest[1..].TrimStart(' ');
        return true;
    }

    // The name of a month, or its beginning from the third letter on.
    private static bool TryReadMonth(ReadOnlySpan<char> text, out int month)
    {
        month = 0;
        if (text.Length < 3)
            return false;

        for (int i = 0; i < s_months.Length && month == 0; i++)
        {
            if (s_months[i].AsSpan().StartsWith(text, StringComparison.OrdinalIgnoreCase))
                month = i + 1;
        }

        return month > 0;
    }

    // One digit or two are a year from 1930 to 2029, and four one from 1900 on.
    private static bool TryReadYear(ReadOnlySpan<char> text, out int year)
    {
        if (!TryReadSmall(text, 4, out year) || text.Length == 3)
            return false;
        if (text.Length < 3)
            year += year < 30 ? 2000 : 1900;
        return year >= 1900;
    }

    private static bool TryGetSerial(
        int year, int month, ReadOnlySpan<char> dayText, ExcelDateSystem dateSystem, out int serial)
    {
        serial = 0;
        if (month is < 1 or > 12 || !TryReadSmall(dayText, 2, out int day) || day == 0)
            return false;

        // The 29 February 1900 has a number, though there was no such day.
        bool isLeapDay1900 = (year, month, day) == (1900, 2, 29);
        if (day > DateTime.DaysInMonth(year, month) && !isLeapDay1900)
            return false;

        serial = CalendarDay.StartOfMonth(year, month, dateSystem) + day - 1;
        return serial >= 0;
    }
}
