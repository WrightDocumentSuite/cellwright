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

    /// <summary>Formats a value with a number format code.</summary>
    /// <param name="value">Value to render; blank renders as an empty string.</param>
    /// <param name="code">Format code, e.g. <c>#,##0.00;[Red]-#,##0.00</c>.</param>
    /// <param name="culture">Culture for separators and month names.</param>
    /// <param name="dateSystem">Date system for turning serial numbers into dates.</param>
    public static string Format(
        in CellValue value, string code, CultureInfo culture, ExcelDateSystem dateSystem = ExcelDateSystem.Date1900) =>
        FormatCore(value, code, culture, dateSystem, forText: false) ?? "#####";

    /// <summary>TEXT uses a fixed General width. An unmatched pair of conditions returns #VALUE!.</summary>
    internal static string? FormatForText(in CellValue value, string code, CultureInfo culture, ExcelDateSystem dateSystem) =>
        FormatCore(value, code, culture, dateSystem, forText: true);

    private static string? FormatCore(
        in CellValue value, string code, CultureInfo culture, ExcelDateSystem dateSystem, bool forText)
    {
        if (string.IsNullOrEmpty(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase))
            return forText && (value.IsNumber || value.IsDateTime || value.IsTimeSpan)
                ? GeneralText(value.ToSerialNumber(dateSystem), culture)
                : General(value, culture);

        List<string> sections = Split(code);
        if (value.IsText || value.IsBoolean || value.IsError)
        {
            // The text section is the fourth one, or the last one when it is the section that
            // says where the text goes. Without either the text passes through.
            string text = value.ToString();
            if (sections.Count >= 4)
                return RenderText(sections[3], text);
            return HasTextPlaceholder(sections[^1]) ? RenderText(sections[^1], text) : text;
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
        if (HasTextPlaceholder(section))
        {
            if (FormatPlan.Analyze(section) is { IsTemporal: false, HasDigits: true })
                return null;
            section = "General";
        }

        if (section.Equals("General", StringComparison.OrdinalIgnoreCase))
            return forText ? GeneralText(number, culture) : number.ToString("G15", culture);
        return Render(section, number, culture, dateSystem, ownSign, forText);
    }

    /// <summary>Whether a section has an <c>@</c> outside its literals.</summary>
    private static bool HasTextPlaceholder(string section)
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
                case '@':
                    return true;
                default:
                    break;
            }
        }

        return false;
    }

    // TEXT with General uses up to eleven places including the decimal point.
    // Prefer scientific notation if it preserves more digits of a small number.
    private static string GeneralText(double value, CultureInfo culture)
    {
        double magnitude = Math.Abs(value);
        if (magnitude == 0)
            return "0";
        if (magnitude >= 1e11 || (magnitude < 1e-4 && Math.Round(magnitude, 9) != magnitude))
            return value.ToString("0.#####E+00", culture);
        int decimals = Math.Clamp(9 - (int)Math.Floor(Math.Log10(magnitude)), 0, 9);
        return value.ToString(decimals == 0 ? "0" : "0." + new string('#', decimals), culture);
    }

    /// <summary>What Excel shows for a value with no format of its own.</summary>
    private static string General(in CellValue value, CultureInfo culture) => value.Kind switch
    {
        CellValueKind.Blank => "",
        CellValueKind.Number => value.GetNumber().ToString("G15", culture),
        _ => value.ToString(),
    };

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
    /// leaves the number to the General format.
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
        NumberCondition? first = NumberCondition.Parse(sections[0]);
        NumberCondition? second = sections.Count > 1 ? NumberCondition.Parse(sections[1]) : null;
        dropsSign = false;
        if (first is null && second is null)
        {
            dropsSign = sections.Count >= 2;
            return sections.Count switch
            {
                1 => sections[0],
                2 => number < 0 ? sections[1] : sections[0],
                _ => number < 0 ? sections[1] : number == 0 ? sections[2] : sections[0],
            };
        }

        // Without a condition of its own the first section keeps its usual share.
        if (first?.Holds(number) ?? (sections.Count >= 3 ? number > 0 : number >= 0))
        {
            dropsSign = first is { IsNegativeOnly: true };
            return sections[0];
        }

        bool restDropsSign = first is not { } leading ||
            !(leading.Operator == "=" || (leading.Operator is ">" or ">=" && leading.Limit > 0));
        if (sections.Count == 1)
        {
            dropsSign = restDropsSign;
            return "General";
        }

        if (second is { } condition)
        {
            if (condition.Holds(number))
            {
                dropsSign = condition.IsNegativeOnly;
                return sections[1];
            }
        }
        else if (sections.Count == 2 || number < 0)
        {
            dropsSign = sections.Count >= 3 || restDropsSign;
            return sections[1];
        }

        return sections.Count > 2 ? sections[2] : null;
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

    private static string RenderText(string section, string text)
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
                    i = SkipBracket(section, i);
                    break;
                case '\\' when i + 1 < section.Length:
                    builder.Append(section[++i]);
                    break;
                case '*' or '_' when i + 1 < section.Length:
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
            return DateTimeSectionRenderer.Render(section, number, plan, culture, dateSystem);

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
}
