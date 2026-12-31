using System.Globalization;
using System.Text;

namespace Cellwright.Styles;

/// <summary>
/// Renders a value the way a number format code would display it: <c>#,##0.00</c>,
/// <c>yyyy-mm-dd</c>, <c>0.00%</c> and the rest of the vocabulary Excel puts in a cell's format
/// and in the second argument of <c>TEXT</c>.
/// </summary>
/// <remarks>
/// A format code has up to four sections separated by <c>;</c>: positive, negative, zero and
/// text. With fewer sections Excel reuses them by the documented rules, which is what
/// <see cref="SelectSection"/> implements. Which of the three renderers a section goes to is
/// decided by <see cref="FormatPlan"/> in one scan: a date, a ratio, or plain digits.
/// </remarks>
internal static class NumberFormatRenderer
{
    /// <summary>
    /// Stands in a format code for "minutes, whatever is next to it". The letter <c>m</c> is a
    /// month or a minute depending on its neighbours, and nothing in the invariant vocabulary
    /// says minutes outright; a format translated from a locale that does say so — a Russian
    /// lowercase <c>м</c> — needs a way to carry it. A private-use character, so it cannot
    /// collide with anything a format contains.
    /// </summary>
    internal const char ExplicitMinute = '\uE000';

    private const string GeneralName = "General";

    /// <summary>Formats a value with a number format code.</summary>
    /// <param name="value">Value to render; blank renders as an empty string.</param>
    /// <param name="code">Format code, e.g. <c>#,##0.00;[Red]-#,##0.00</c>.</param>
    /// <param name="culture">Culture for separators and month names.</param>
    /// <param name="dateSystem">Date system for turning serial numbers into dates.</param>
    public static string Format(
        in CellValue value, string code, CultureInfo culture, ExcelDateSystem dateSystem = ExcelDateSystem.Date1900) =>
        FormatCore(value, code, culture, dateSystem, forText: false, placesBeside: null) ?? "#####";

    /// <summary>
    /// Formats a value for a cell of some width, or returns <see langword="null"/> where Excel fills the cell
    /// with hashes: a date no calendar has, or a number that cannot be rounded to the room there is.
    /// </summary>
    /// <param name="value">Value to render; blank renders as an empty string.</param>
    /// <param name="code">Format code.</param>
    /// <param name="culture">Culture for separators and month names.</param>
    /// <param name="dateSystem">Date system for turning serial numbers into dates.</param>
    /// <param name="placesBeside">
    /// How many digits fit into the cell beside a text, which is the sign and what the format puts round
    /// <c>General</c>. No other format looks at the width.
    /// </param>
    internal static string? FormatToFit(
        in CellValue value, string code, CultureInfo culture, ExcelDateSystem dateSystem, Func<string, int> placesBeside) =>
        FormatCore(value, code, culture, dateSystem, forText: false, placesBeside);

    /// <summary>
    /// TEXT uses a fixed General width. An unmatched pair of conditions and a date no calendar has
    /// return #VALUE!.
    /// </summary>
    internal static string? FormatForText(in CellValue value, string code, CultureInfo culture, ExcelDateSystem dateSystem) =>
        FormatCore(value, code, culture, dateSystem, forText: true, static _ => GeneralNumber.MostPlaces);

    private static string? FormatCore(
        in CellValue value,
        string code,
        CultureInfo culture,
        ExcelDateSystem dateSystem,
        bool forText,
        Func<string, int>? placesBeside)
    {
        // TEXT with an empty format has nothing to show of a number but that it is below zero.
        if (forText && code.Length == 0 && (value.IsNumber || value.IsDateTime || value.IsTimeSpan))
            return value.ToSerialNumber(dateSystem) < 0 ? culture.NumberFormat.NegativeSign : "";

        if (string.IsNullOrEmpty(code) || code.Equals(GeneralName, StringComparison.OrdinalIgnoreCase))
        {
            return value.IsNumber || (forText && (value.IsDateTime || value.IsTimeSpan))
                ? General(value.ToSerialNumber(dateSystem), "", "", culture, forText, placesBeside)
                : value.ToString();
        }

        List<string> sections = Split(code);
        if (forText && sections.Exists(HasTwoLocales))
            return null;

        if (value.IsText || value.IsBoolean || value.IsError)
        {
            // The text section is the fourth one, or the last one when it is the section that
            // says where the text goes. Without either the text passes through.
            string text = value.ToString();
            string forTexts = sections[Math.Min(sections.Count, 4) - 1];
            if (sections.Count < 4 && IndexOf(forTexts, "@") < 0)
                return text;
            return forText && MixesTextAndDigits(forTexts) ? null : RenderText(forTexts, text, forText);
        }

        if (value.IsBlank)
            return "";

        double number = value.ToSerialNumber(dateSystem);
        string? section = SelectSection(sections, number, out bool dropsSign);
        if (section is null)
            return null;

        // A section only negative numbers can reach renders the absolute value: whatever sign
        // the reader is meant to see, parentheses or a minus, is written in that section.
        bool ownSign = dropsSign && number < 0;
        if (ownSign)
            number = Math.Abs(number);

        // A section for text shows a number the way no format at all would. Mixed with digit
        // placeholders it is not a format Excel accepts.
        if (IndexOf(section, "@") >= 0)
        {
            if (MixesTextAndDigits(section))
                return null;
            section = GeneralName;
        }

        int general = IndexOf(section, GeneralName);
        return general < 0
            ? Render(section, number, culture, dateSystem, ownSign, forText)
            : RenderGeneral(section, general, number, culture, forText, placesBeside);
    }

    private static bool MixesTextAndDigits(string section) =>
        IndexOf(section, "@") >= 0 &&
        FormatPlan.Analyze(section) is { IsTemporal: false } plan && (plan.HasDigits || plan.HasPoint);

    /// <summary>Whether a section has more than one part such as <c>[$€-407]</c>, which is no format to Excel.</summary>
    private static bool HasTwoLocales(string section)
    {
        int count = 0;
        for (int i = 0; i < section.Length; i++)
        {
            switch (section[i])
            {
                case '"':
                    i = SkipQuoted(section, i);
                    break;
                case '\\' or '_' or '*':
                    i++;
                    break;
                case '[':
                    if (section.AsSpan(i + 1).StartsWith("$"))
                        count++;
                    i = SkipBracket(section, i);
                    break;
                default:
                    break;
            }
        }

        return count > 1;
    }

    /// <summary>
    /// Renders a section with the word General in it, which stands for the number as it is: a unit
    /// may follow it and a colour or brackets go round it. The minus comes before all of them.
    /// Nothing else in the section may show the number a second time.
    /// </summary>
    private static string? RenderGeneral(
        string section, int position, double number, CultureInfo culture, bool forText, Func<string, int>? placesBeside)
    {
        string before = section[..position];
        string behind = section[(position + GeneralName.Length)..];
        foreach (string rest in (string[])[before, behind])
        {
            if (FormatPlan.Analyze(rest) is { IsTemporal: true } or { HasDigits: true } or { HasPoint: true } ||
                IndexOf(rest, GeneralName) >= 0)
            {
                return null;
            }
        }

        return General(number, before, behind, culture, forText, placesBeside);
    }

    /// <summary>A number as it is, between what stands before and behind it.</summary>
    private static string? General(
        double number, string before, string behind, CultureInfo culture, bool forText, Func<string, int>? placesBeside)
    {
        double magnitude = Math.Abs(number);
        string sign = number < 0 ? culture.NumberFormat.NegativeSign : "";
        string? digits = placesBeside is null
            ? FifteenDigits.Of(magnitude).ToString("G15", culture)
            : GeneralNumber.Fit(magnitude, placesBeside(sign + Around("")), culture);
        return digits is null ? null : sign + Around(digits);

        string Around(string text) =>
            before.Length + behind.Length == 0 ? text : RenderText($"{before}@{behind}", text, forText);
    }

    /// <summary>Where a section has a word or a sign outside its literals and brackets, or −1.</summary>
    private static int IndexOf(string section, string part)
    {
        for (int i = 0; i < section.Length; i++)
        {
            switch (section[i])
            {
                case '"':
                    i = SkipQuoted(section, i);
                    break;
                case '[':
                    i = SkipBracket(section, i);
                    break;
                case '\\' or '_' or '*':
                    i++;
                    break;
                default:
                    if (section.AsSpan(i).StartsWith(part, StringComparison.OrdinalIgnoreCase))
                        return i;
                    break;
            }
        }

        return -1;
    }

    /// <summary>Splits on the section separator, ignoring semicolons inside literals and brackets.</summary>
    private static List<string> Split(string code)
    {
        List<string> sections = [];
        int start = 0;
        for (int i = 0; i < code.Length; i++)
        {
            switch (code[i])
            {
                case '"':
                    i = SkipQuoted(code, i);
                    break;
                case '[':
                    i = SkipBracket(code, i);
                    break;
                case '\\':
                    i++;
                    break;
                case ';':
                    sections.Add(code[start..i]);
                    start = i + 1;
                    break;
                default:
                    break;
            }
        }

        sections.Add(code[start..]);
        return sections;
    }

    /// <summary>
    /// Picks the section for a number and says whether that section shows it without its sign.
    /// </summary>
    /// <remarks>
    /// Without conditions: one section covers everything; two split at zero; three add a
    /// section for zero. A condition in the first or second section replaces that section's
    /// usual share, and what no condition claims goes to the next section — the second when
    /// there are two, the third otherwise. A lone conditional section that does not apply
    /// leaves the number to the General format. A section for text does not count: beside it
    /// <c>0;@</c> has one section for numbers, and <c>[&gt;9]0;@</c> has none for a five.
    /// <para>
    /// The sign is the subtle part, and the rules here are Excel's, read off a grid of
    /// conditions and values. A section with a condition drops the minus only when nothing but
    /// negative numbers can satisfy it. The usual negative section — the second, unconditioned
    /// — always drops it. The catch-all that follows a conditional first section drops it too,
    /// except after <c>[=n]</c> and after <c>[&gt;n]</c> or <c>[&gt;=n]</c> with a positive
    /// <c>n</c>: there Excel treats what is left as ordinary numbers and keeps the minus.
    /// </para>
    /// </remarks>
    private static string? SelectSection(List<string> sections, double number, out bool dropsSign)
    {
        bool isBesideText = sections.Count >= 4 || (sections.Count > 1 && IndexOf(sections[^1], "@") >= 0);
        int count = isBesideText ? Math.Min(sections.Count - 1, 3) : sections.Count;
        NumberCondition? first = NumberCondition.Parse(sections[0]);
        NumberCondition? second = count > 1 ? NumberCondition.Parse(sections[1]) : null;
        dropsSign = false;
        if (first is null && second is null)
        {
            dropsSign = count >= 2;
            return count switch
            {
                1 => sections[0],
                2 => number < 0 ? sections[1] : sections[0],
                _ => number < 0 ? sections[1] : number == 0 ? sections[2] : sections[0],
            };
        }

        // Without a condition of its own the first section keeps its usual share, and zero is not
        // part of it once the second section has a condition.
        if (first?.Holds(number) ?? number > 0)
        {
            dropsSign = first is { IsNegativeOnly: true } && (count > 1 || !isBesideText);
            return sections[0];
        }

        bool restDropsSign = first is not { } leading ||
            !(leading.Operator == "=" || (leading.Operator is ">" or ">=" && leading.Limit > 0));
        if (count == 1)
        {
            dropsSign = restDropsSign;
            return isBesideText ? null : GeneralName;
        }

        if (second is { } condition)
        {
            if (condition.Holds(number))
            {
                dropsSign = condition.IsNegativeOnly;
                return sections[1];
            }
        }
        else if (count == 2 || number < 0)
        {
            dropsSign = count >= 3 || restDropsSign;
            return sections[1];
        }

        return count > 2 ? sections[2] : null;
    }

    /// <summary>A comparison written in brackets at the head of a section, such as <c>[&gt;=100]</c>.</summary>
    private readonly record struct NumberCondition(string Operator, double Limit)
    {
        public bool Holds(double number) => Operator switch
        {
            "<" => number < Limit,
            ">" => number > Limit,
            "<=" => number <= Limit,
            ">=" => number >= Limit,
            "=" => number == Limit,
            _ => number != Limit,
        };

        /// <summary>Whether no zero and no positive number satisfies the condition.</summary>
        public bool IsNegativeOnly => Operator switch
        {
            "<" => Limit <= 0,
            "<=" or "=" => Limit < 0,
            _ => false,
        };

        public static NumberCondition? Parse(ReadOnlySpan<char> section)
        {
            while (section.StartsWith("["))
            {
                int end = section.IndexOf(']');
                if (end < 0)
                    break;
                ReadOnlySpan<char> body = section[1..end].Trim();
                section = section[(end + 1)..];
                if (body.IsEmpty || body[0] is not ('<' or '>' or '='))
                    continue;
                int length = body.Length > 1 && body[1] is '=' or '>' ? 2 : 1;
                if (!double.TryParse(body[length..], NumberStyles.Float, CultureInfo.InvariantCulture, out double limit))
                    return null;
                string symbol = body[..length].ToString();
                return symbol is "<" or ">" or "<=" or ">=" or "=" or "<>" ? new NumberCondition(symbol, limit) : null;
            }

            return null;
        }
    }

    private static string RenderText(string section, string text, bool forText)
    {
        var builder = new StringBuilder();
        for (int i = 0; i < section.Length; i++)
        {
            char c = section[i];
            switch (c)
            {
                case '@':
                    builder.Append(text);
                    break;
                case '"':
                    int end = SkipQuoted(section, i);
                    builder.Append(section, i + 1, end - i - 1);
                    i = end;
                    break;
                case '[':
                    i = AppendBracket(builder, section, i);
                    break;
                case '\\' when i + 1 < section.Length:
                    builder.Append(section[++i]);
                    break;
                case '*' or '_' when i + 1 < section.Length:
                    if (c == '_' && forText)
                        builder.Append(' ');
                    i++;
                    break;
                default:
                    builder.Append(c);
                    break;
            }
        }

        return builder.ToString();
    }

    private static string? Render(
        string section, double number, CultureInfo culture, ExcelDateSystem dateSystem, bool sectionSpellsOutSign, bool forText)
    {
        var plan = FormatPlan.Analyze(section);
        if (plan.IsTemporal)
            return DateTimeSectionRenderer.Render(section, number, plan, culture, dateSystem, sectionSpellsOutSign, forText);

        return plan.IsFraction
            ? FractionSectionRenderer.Render(section, number, culture, sectionSpellsOutSign, forText)
            : NumericSectionRenderer.Render(section, number, plan, culture, sectionSpellsOutSign, forText);
    }

    /// <summary>Index of the closing quote of a literal starting at <paramref name="position"/>.</summary>
    internal static int SkipQuoted(string code, int position)
    {
        int end = code.IndexOf('"', position + 1);
        return end < 0 ? code.Length - 1 : end;
    }

    /// <summary>Index of the closing bracket of a section starting at <paramref name="position"/>.</summary>
    internal static int SkipBracket(string code, int position)
    {
        int end = code.IndexOf(']', position + 1);
        return end < 0 ? code.Length - 1 : end;
    }

    /// <summary>
    /// Writes what a part in brackets shows and returns the index of its closing bracket. Only the
    /// currency of <c>[$€-407]</c> is there to be seen: the characters between the dollar sign and
    /// the first hyphen, all of them literals. The mark of a language behind the hyphen, a colour
    /// and a condition show nothing.
    /// </summary>
    internal static int AppendBracket(StringBuilder builder, string section, int position)
    {
        int end = SkipBracket(section, position);
        ReadOnlySpan<char> body = section.AsSpan(position + 1, Math.Max(0, end - position - 1));
        if (body.StartsWith("$"))
        {
            int hyphen = body.IndexOf('-');
            builder.Append(hyphen < 0 ? body[1..] : body[1..hyphen]);
        }

        return end;
    }
}
