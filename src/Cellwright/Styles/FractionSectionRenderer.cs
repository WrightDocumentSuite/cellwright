using System.Globalization;
using System.Text;

namespace Cellwright.Styles;

/// <summary>
/// Renders the fraction formats — <c># ?/?</c>, <c>?/???</c>, <c># ??/16</c> — which show a
/// number as a whole part and a ratio instead of as decimals.
/// </summary>
/// <remarks>
/// The room the format gives the two halves of the ratio is the whole specification:
/// <c>?/???</c> asks for the closest ratio whose denominator runs to three digits, while
/// <c># ??/16</c> fixes the denominator and only asks how many sixteenths there are. Finding the
/// closest ratio under a ceiling is what continued fractions are for, and the convergents they
/// produce are exactly the best approximations — with one gap, filled below.
/// </remarks>
internal static class FractionSectionRenderer
{
    /// <returns>The text, or <see langword="null"/> for a section Excel does not accept.</returns>
    public static string? Render(string section, double number, CultureInfo culture, bool sectionSpellsOutSign, bool forText)
    {
        if (!Layout.TryParse(section, out Layout layout))
        {
            // A slash with no denominator after it. A cell falls back to digits; TEXT refuses.
            return forText
                ? null
                : NumericSectionRenderer.Render(section, number, FormatPlan.Analyze(section), culture, sectionSpellsOutSign);
        }

        // A comma between the whole part and the ratio would scale a number that is about to
        // be shown as a fraction; Excel answers #VALUE!.
        if (layout.Separator.StartsWith(','))
            return null;

        bool negative = number < 0;
        double magnitude = Math.Abs(number);
        long whole = layout.HasWholePart ? (long)Math.Floor(magnitude) : 0;
        (long numerator, long denominator) = Ratio(magnitude - whole, layout);

        // Rounding can push the ratio up to a whole one, which belongs in the whole part.
        if (layout.HasWholePart && denominator > 0 && numerator == denominator)
        {
            whole++;
            numerator = 0;
        }

        var builder = new StringBuilder();
        if (negative && !sectionSpellsOutSign && (layout.HasWholePart || numerator != 0))
            builder.Append(culture.NumberFormat.NegativeSign);

        AppendParts(builder, layout, whole, numerator, denominator, forText, culture);
        return builder.ToString();
    }

    private static (long Numerator, long Denominator) Ratio(double remainder, in Layout layout)
    {
        if (layout.FixedDenominator > 0)
        {
            long fixedDenominator = layout.FixedDenominator;
            return ((long)Math.Round(remainder * fixedDenominator, MidpointRounding.AwayFromZero), fixedDenominator);
        }

        return Approximate(remainder, Ceiling(layout.Denominator.Length));
    }

    private static long Ceiling(int digits) => digits switch
    {
        <= 0 => 9,
        >= 18 => long.MaxValue,
        _ => (long)Math.Pow(10, digits) - 1,
    };

    /// <summary>
    /// The closest ratio to <paramref name="value"/> whose denominator stays within the ceiling,
    /// by continued fractions.
    /// </summary>
    /// <remarks>
    /// The convergents are best approximations, but the closest ratio under a ceiling is
    /// sometimes not a convergent: it can be a part-way step towards the next one. When the next
    /// convergent overshoots the ceiling, the largest step towards it that still fits is tried
    /// as well, and whichever of the two lies nearer wins.
    /// </remarks>
    private static (long Numerator, long Denominator) Approximate(double value, long ceiling)
    {
        long previousNumerator = 0, previousDenominator = 1;
        long numerator = 1, denominator = 0;
        double remainder = value;

        for (int step = 0; step < 64; step++)
        {
            long term = (long)Math.Floor(remainder);
            long nextDenominator = (term * denominator) + previousDenominator;
            if (nextDenominator > ceiling || nextDenominator < 0)
                return Nearest(value, numerator, denominator, previousNumerator, previousDenominator, ceiling);

            long nextNumerator = (term * numerator) + previousNumerator;
            (previousNumerator, previousDenominator) = (numerator, denominator);
            (numerator, denominator) = (nextNumerator, nextDenominator);

            double fractional = remainder - term;
            if (fractional < 1e-12)
                break;

            remainder = 1 / fractional;
        }

        return denominator == 0 ? ((long)Math.Round(value), 1) : (numerator, denominator);
    }

    private static (long Numerator, long Denominator) Nearest(
        double value, long numerator, long denominator, long previousNumerator, long previousDenominator, long ceiling)
    {
        if (denominator == 0)
            return ((long)Math.Round(value), 1);

        long room = (ceiling - previousDenominator) / denominator;
        if (room <= 0)
            return (numerator, denominator);

        long candidateNumerator = (room * numerator) + previousNumerator;
        long candidateDenominator = (room * denominator) + previousDenominator;
        double convergent = Math.Abs(value - ((double)numerator / denominator));
        double candidate = Math.Abs(value - ((double)candidateNumerator / candidateDenominator));
        return candidate < convergent ? (candidateNumerator, candidateDenominator) : (numerator, denominator);
    }

    private static void AppendParts(
        StringBuilder builder, in Layout layout, long whole, long numerator, long denominator, bool forText,
        CultureInfo culture)
    {
        bool omitRatio = numerator == 0 && layout.HasWholePart && !layout.Numerator.Contains('0');
        bool showWhole = layout.HasWholePart && (whole != 0 || omitRatio || layout.RequiredWhole ||
            (numerator == 0 && layout.PaddedWhole));

        // Commas between the placeholders of the whole part group it by thousands, as they
        // would in any number: the separators travel with the digits and the commas go.
        string wholePart = layout.WholePart;
        string wholeDigits = showWhole ? Digits(whole) : "";
        if (wholePart.Contains(',') && FormatPlan.Analyze(wholePart).GroupThousands)
        {
            wholePart = wholePart.Replace(",", string.Empty, StringComparison.Ordinal);
            if (showWhole)
                wholeDigits = whole.ToString("#,##0", culture);
        }

        Spool(builder, wholePart, wholeDigits);

        // The delimiter belongs between two visible parts. Question marks reserve
        // space for the absent part, including punctuation on both sides of '/'.
        if (showWhole && !omitRatio)
            Spool(builder, layout.Separator, "");
        else if (layout.PaddedWhole || layout.Numerator.Contains('?') || (omitRatio && layout.Aligns))
            AppendSpaces(builder, layout.Separator);
        else if (omitRatio && !forText && string.IsNullOrWhiteSpace(layout.Separator))
            builder.Append(layout.Separator);

        if (omitRatio)
        {
            if (layout.Aligns)
            {
                builder.Append(' ', layout.Numerator.Length);
                AppendSpaces(builder, layout.Divider);
                builder.Append(' ', layout.Denominator.Length);
            }
        }
        else
        {
            Spool(builder, layout.Numerator, Digits(numerator));
            Spool(builder, layout.Divider, "");
            if (layout.FixedDenominator > 0)
                builder.Append(layout.Denominator);
            else if (layout.Denominator.Contains('?') && !layout.Denominator.Contains('0'))
                builder.Append(Digits(denominator).PadRight(layout.Denominator.Length));
            else
                Spool(builder, layout.Denominator, Digits(denominator));
        }

        Spool(builder, layout.Suffix, "");
    }

    private static void AppendSpaces(StringBuilder builder, string literal)
    {
        int start = builder.Length;
        Spool(builder, literal, "");
        for (int i = start; i < builder.Length; i++)
            builder[i] = ' ';
    }

    private static string Digits(long value) => value.ToString(CultureInfo.InvariantCulture);

    // Skip quoted and escaped punctuation, including the character consumed by
    // an underscore. In #_#/# the second # reserves space and is not a digit.
    private static int SkipLiteral(string format, int i) => format[i] switch
    {
        '"' => NumberFormatRenderer.SkipQuoted(format, i),
        '[' => NumberFormatRenderer.SkipBracket(format, i),
        '\\' or '_' or '*' => i + 1,
        _ => i,
    };

    private static void Spool(StringBuilder builder, string format, string digits)
    {
        int slots = 0;
        for (int i = 0; i < format.Length; i++)
        {
            if (format[i] is '0' or '#' or '?')
                slots++;
            else
                i = SkipLiteral(format, i);
        }

        int index = 0;
        for (int i = 0; i < format.Length; i++)
        {
            char c = format[i];
            switch (c)
            {
                case '"':
                    int end = NumberFormatRenderer.SkipQuoted(format, i);
                    builder.Append(format, i + 1, Math.Max(0, end - i - 1));
                    i = end;
                    break;
                case '[':
                    i = NumberFormatRenderer.AppendBracket(builder, format, i);
                    break;
                case '\\' when i + 1 < format.Length:
                    builder.Append(format[++i]);
                    break;
                case '_':
                    builder.Append(' ');
                    i++;
                    break;
                case '*':
                    i++;
                    break;
                case '0' or '?' or '#':
                    slots--;
                    int take = digits.Length - index - slots;
                    if (take > 0)
                    {
                        builder.Append(digits, index, take);
                        index += take;
                    }
                    else if (c != '#')
                        builder.Append(c == '0' ? '0' : ' ');
                    break;
                default:
                    builder.Append(c);
                    break;
            }
        }
    }

    private readonly record struct Layout(
        string WholePart, string Separator, string Numerator, string Divider, string Denominator, string Suffix,
        long FixedDenominator, bool HasWholePart, bool RequiredWhole, bool PaddedWhole)
    {
        public bool Aligns => PaddedWhole || Numerator.Contains('?') || Denominator.Contains('?');

        public static bool TryParse(string section, out Layout layout)
        {
            layout = default;
            int first = -1, last = -1, wholeEnd = -1, slash = -1;
            bool required = false, padded = false;
            for (int i = 0; i < section.Length; i++)
            {
                if (section[i] == '/')
                {
                    slash = i;
                    break;
                }

                if (section[i] is not ('0' or '#' or '?'))
                {
                    i = SkipLiteral(section, i);
                    continue;
                }

                // Only the last uninterrupted group before '/' is the numerator.
                if (last < 0 || i != last + 1)
                {
                    if (last >= 0)
                    {
                        ReadOnlySpan<char> run = section.AsSpan(first, last - first + 1);
                        required |= run.Contains('0');
                        padded |= run.Contains('?');
                        wholeEnd = last + 1;
                    }

                    first = i;
                }

                last = i;
            }

            if (slash < 0 || first < 0)
                return false;

            int start = slash + 1;
            while (start < section.Length && section[start] is not ('#' or '?') && !char.IsAsciiDigit(section[start]))
                start = SkipLiteral(section, start) + 1;
            if (start >= section.Length)
                return false;

            int end = start;
            long fixedDenominator = 0;
            if (section[start] is '0' or '?' or '#')
            {
                while (end < section.Length && section[end] is '0' or '?' or '#')
                    end++;
            }
            else
            {
                while (end < section.Length && char.IsAsciiDigit(section[end]))
                    end++;
                if (!long.TryParse(section.AsSpan(start, end - start), CultureInfo.InvariantCulture, out fixedDenominator))
                    return false;
            }

            int split = wholeEnd < 0 ? first : wholeEnd;
            layout = new Layout(section[..split], section[split..first], section[first..(last + 1)],
                section[(last + 1)..start], section[start..end], section[end..],
                fixedDenominator, wholeEnd >= 0, required, padded);
            return true;
        }
    }
}
