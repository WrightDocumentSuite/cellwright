using System.Globalization;
using System.Text;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// Numbers and days written out: <c>BAHTTEXT</c> in the words of Thai, <c>NUMBERSTRING</c> in the
/// characters of Japanese and <c>DATESTRING</c> by the years of the Japanese emperors. None of them
/// goes by the culture of the workbook.
/// </summary>
internal static class NumberWordFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("BAHTTEXT", 1, 1, BahtText);
        builder.Add("NUMBERSTRING", 2, 2, NumberString);
        builder.Add("DATESTRING", 1, 1, DateString);
    }

    private static readonly string[] ThaiDigits =
        ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];

    private static readonly string[] ThaiPlaces = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

    /// <summary>
    /// <c>BAHTTEXT(number)</c>: an amount of baht and satang. An amount below nothing keeps its word
    /// for the sign when it is rounded to nothing.
    /// </summary>
    private static FormulaValue BahtText(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error))
            return FormulaValue.Scalar(error);

        string amount = FifteenDigits.Of(Math.Abs(number)).ToString("0.00", CultureInfo.InvariantCulture);
        ReadOnlySpan<char> baht = amount.AsSpan(0, amount.Length - 3);
        ReadOnlySpan<char> satang = amount.AsSpan(amount.Length - 2);

        var words = new StringBuilder(number < 0 ? "ลบ" : "");
        if (satang is "00")
        {
            if (baht is "0")
                words.Append(ThaiDigits[0]);
            AppendThai(words, baht);
            words.Append("บาทถ้วน");
        }
        else
        {
            if (baht is not "0")
            {
                AppendThai(words, baht);
                words.Append("บาท");
            }

            AppendThai(words, satang);
            words.Append("สตางค์");
        }

        return FormulaValue.Text(words.ToString());
    }

    /// <summary>
    /// Thai counts in sixes: past the hundred thousands there are millions, and millions of them.
    /// A one at the end of any six has a word of its own once something stands before it.
    /// </summary>
    private static void AppendThai(StringBuilder words, ReadOnlySpan<char> digits)
    {
        bool begun = false;
        for (int i = 0; i < digits.Length; i++)
        {
            int left = digits.Length - 1 - i;
            int place = left % ThaiPlaces.Length;
            int digit = digits[i] - '0';
            if (digit > 0)
            {
                words.Append((digit, place) switch
                {
                    (1, 0) when begun => "เอ็ด",
                    (1, 1) => "",
                    (2, 1) => "ยี่",
                    _ => ThaiDigits[digit],
                });
                words.Append(ThaiPlaces[place]);
                begun = true;
            }

            if (place == 0 && left > 0)
                words.Append("ล้าน");
        }
    }

    /// <summary>How <c>NUMBERSTRING</c> writes a number.</summary>
    /// <param name="Digits">The ten digits.</param>
    /// <param name="Places">The tens, hundreds and thousands of a group of four digits.</param>
    /// <param name="Groups">The names of the groups of four digits, the units having none.</param>
    /// <param name="WritesOne">Whether a one before a ten, a hundred or a thousand is written.</param>
    private sealed record Numerals(string Digits, string Places, string Groups, bool WritesOne);

    private static readonly Numerals Everyday = new("〇一二三四五六七八九", " 十百千", " 万億兆", WritesOne: false);
    private static readonly Numerals Legal = new("〇壱弐参四伍六七八九", " 拾百阡", " 萬億兆", WritesOne: true);

    /// <summary>The number of digits up to which <c>NUMBERSTRING</c> writes a number at all.</summary>
    private const int LongestNumber = 255;

    /// <summary>
    /// <c>NUMBERSTRING(number, type)</c>: a whole number in the characters of every day (1), in
    /// those of contracts (2) or digit by digit (3).
    /// </summary>
    private static FormulaValue NumberString(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double type, out error))
        {
            return FormulaValue.Scalar(error);
        }

        type = Math.Truncate(type);
        if (number < 0 || type is not (1 or 2 or 3))
            return FormulaValue.Error(ExcelError.Number);

        string digits = FifteenDigits.Of(number).ToString("0", CultureInfo.InvariantCulture);
        if (type is 3)
        {
            return digits.Length > LongestNumber
                ? FormulaValue.Error(ExcelError.Value)
                : FormulaValue.Text(string.Create(digits.Length, digits, static (text, digits) => Spell(digits, Everyday.Digits, text)));
        }

        return FormulaValue.Text(digits.Length > LongestNumber
            ? Coercion.FormatNumber(number, room: 21)
            : WriteJapanese(digits, type is 1 ? Everyday : Legal));
    }

    private static void Spell(ReadOnlySpan<char> digits, string numerals, Span<char> text)
    {
        for (int i = 0; i < digits.Length; i++)
            text[i] = numerals[digits[i] - '0'];
    }

    /// <summary>
    /// Japanese counts in fours. There are names for three groups past the units, and whatever is
    /// too long for the last of them is written there digit by digit.
    /// </summary>
    private static string WriteJapanese(string digits, Numerals numerals)
    {
        if (digits is "0")
            return numerals.Digits[..1];

        const int Group = 4;
        int named = numerals.Groups.Length * Group;
        var text = new StringBuilder();
        int from = 0;
        if (digits.Length > named)
        {
            from = digits.Length - named + Group;
            foreach (char digit in digits.AsSpan(0, from))
                text.Append(numerals.Digits[digit - '0']);
            text.Append(numerals.Groups[^1]);
        }

        bool empty = true;
        for (int i = from; i < digits.Length; i++)
        {
            (int group, int place) = Math.DivRem(digits.Length - 1 - i, Group);
            int digit = digits[i] - '0';
            if (digit > 0)
            {
                if (digit > 1 || place == 0 || numerals.WritesOne)
                    text.Append(numerals.Digits[digit]);
                if (place > 0)
                    text.Append(numerals.Places[place]);
                empty = false;
            }

            if (place > 0)
                continue;
            if (group > 0 && !empty)
                text.Append(numerals.Groups[group]);
            empty = true;
        }

        return text.ToString();
    }

    /// <summary>The eras of Japan by their first days, the latest first.</summary>
    private static readonly (string Name, DateTime From)[] Eras =
    [
        ("令和", new DateTime(2019, 5, 1)),
        ("平成", new DateTime(1989, 1, 8)),
        ("昭和", new DateTime(1926, 12, 25)),
        ("大正", new DateTime(1912, 7, 30)),
        ("明治", new DateTime(1868, 1, 1)),
    ];

    /// <summary>
    /// <c>DATESTRING(date)</c>: a day with the year of its era. Where days are counted from 1904
    /// a number below zero is the day as far after the first one with a minus sign, as in a cell.
    /// </summary>
    private static FormulaValue DateString(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double serial, out CellValue error))
            return FormulaValue.Scalar(error);

        bool isBefore = serial < 0;
        if ((isBefore && context.DateSystem == ExcelDateSystem.Date1900) ||
            !DateTimeFunctions.TryMoment(Math.Abs(serial), context.DateSystem, out int number, out _))
        {
            return FormulaValue.Error(ExcelError.Value);
        }

        CalendarDay day = CalendarDay.Of(number, context.DateSystem);
        (string name, DateTime from) = Array.Find(Eras, era =>
            (day.Year, day.Month, day.Day).CompareTo((era.From.Year, era.From.Month, era.From.Day)) >= 0);
        return FormulaValue.Text(string.Create(
            CultureInfo.InvariantCulture,
            $"{(isBefore ? "-" : "")}{name}{day.Year - from.Year + 1:00}年{day.Month:00}月{day.Day:00}日"));
    }
}
