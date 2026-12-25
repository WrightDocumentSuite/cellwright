using System.Globalization;
using System.Text;

namespace Cellwright.Styles;

/// <summary>
/// Lays a number out along a format section. The digits are produced once, up front, and then
/// spooled into the placeholders as they come: <c>#</c> takes a digit if there is one,
/// <c>0</c> takes one or a zero, and everything else is punctuation.
/// </summary>
internal static class NumericSectionRenderer
{
    /// <param name="section">One section of a format code.</param>
    /// <param name="number">Value to render, already absolute when the section owns the sign.</param>
    /// <param name="plan">What the section asked for.</param>
    /// <param name="culture">Culture for separators.</param>
    /// <param name="sectionSpellsOutSign">
    /// Whether the format has a negative section of its own, in which case the minus is that
    /// section's business rather than ours.
    /// </param>
    /// <param name="forText">
    /// Whether the result is the text of <c>TEXT</c> rather than what a cell shows. Text has no
    /// width, so the space an underscore reserves is an actual space there.
    /// </param>
    public static string Render(
        string section, double number, in FormatPlan plan, CultureInfo culture, bool sectionSpellsOutSign = false,
        bool forText = false)
    {
        if (plan.IsScientific)
            return RenderScientific(section, number, plan, culture, forText);

        double scaled = Scale(number, plan);
        bool negative = scaled < 0;
        scaled = Math.Abs(scaled);
        string digits = FixedDigits(scaled, plan.DecimalDigits);

        // A negative number that rounds to nothing loses its minus, unless the section shows
        // no number at all: then the minus is all there is to see of it.
        var builder = new StringBuilder();
        if (negative && !sectionSpellsOutSign &&
            (!(plan.HasDigits || plan.HasPoint) || digits.AsSpan().ContainsAnyInRange('1', '9')))
        {
            builder.Append(culture.NumberFormat.NegativeSign);
        }

        EmitDigits(builder, section, digits, plan, culture, forText);
        return builder.ToString();
    }

    // Custom numeric formatting rounds decimal midpoints away from zero. The
    // standard F format rounds ties to even and can expose a binary approximation.
    private static string FixedDigits(double value, int places) =>
        FifteenDigits.Of(value).ToString(places == 0 ? "0" : "0." + new string('0', places), CultureInfo.InvariantCulture);

    private static void EmitDigits(
        StringBuilder builder, string section, string digits, in FormatPlan plan, CultureInfo culture,
        bool forText = false)
    {
        int point = digits.IndexOf('.', StringComparison.Ordinal);
        string whole = point < 0 ? digits : digits[..point];
        string fraction = point < 0 ? "" : digits[(point + 1)..];
        if (whole == "0" && plan.IntegerDigits == 0 && (!plan.IsScientific || CountIntegerSlots(section) == 0))
            whole = "";

        Emit(builder, section, whole, fraction, plan, culture, forText: forText);
    }

    private static double Scale(double number, in FormatPlan plan)
    {
        for (int i = 0; i < plan.PercentScale; i++)
            number *= 100;
        for (int i = 0; i < plan.ThousandScale; i++)
            number /= 1000;
        return number;
    }

    private static void Emit(
        StringBuilder builder, string section, string whole, string fraction, in FormatPlan plan, CultureInfo culture,
        string? exponentSign = null, bool forText = false)
    {
        int wholeSlots = CountIntegerSlots(section);

        // Past the last decimal that is not a zero, a '#' shows nothing and a '?' a space.
        int significant = fraction.AsSpan().LastIndexOfAnyInRange('1', '9');

        // Whether the scan is touching the digits, as in FormatPlan: a comma that touches them
        // groups or scales and is never printed; one that does not is a comma.
        bool attached = false;
        bool commaPrinted = false;

        // The digits sit at the right-hand end of the slots: with four slots and two digits the
        // first two are padding, and with more digits than slots the first one takes the rest.
        int padding = Math.Max(0, wholeSlots - whole.Length);
        int overflow = Math.Max(0, whole.Length - wholeSlots);
        int wholeIndex = 0;
        int fractionIndex = 0;
        int slotSeen = 0;
        bool afterPoint = false;

        for (int i = 0; i < section.Length; i++)
        {
            char c = section[i];
            bool wasAttached = attached;
            bool afterComma = commaPrinted;
            attached = false;
            commaPrinted = false;
            switch (c)
            {
                case '"':
                    int end = NumberFormatRenderer.SkipQuoted(section, i);
                    builder.Append(section, i + 1, end - i - 1);
                    i = end;
                    break;

                case '[':
                    i = NumberFormatRenderer.AppendBracket(builder, section, i);
                    break;

                case '\\' when i + 1 < section.Length:
                    builder.Append(section[++i]);
                    break;

                // An underscore reserves the width of the next character; an asterisk repeats
                // one to fill the cell. In a cell neither is a character; in the text TEXT
                // returns, the reserved width is a space.
                case '_' or '*':
                    if (c == '_' && forText && i + 1 < section.Length)
                        builder.Append(' ');
                    i++;
                    break;

                case '0' or '#' or '?':
                    attached = true;
                    if (slotSeen == 0 && exponentSign is not null)
                        builder.Append(exponentSign);
                    if (afterPoint)
                        EmitFractionDigit(builder, c, fraction, fractionIndex++, significant);
                    else
                        EmitWholeDigit(builder, c, whole, padding, overflow, ref wholeIndex, ref slotSeen, plan, culture);
                    break;

                // A format that begins with the point, as .00 does, shows the whole part all the same.
                case '.':
                    if (wholeSlots == 0 && !afterPoint)
                        builder.Append(whole);
                    afterPoint = true;
                    builder.Append(culture.NumberFormat.NumberDecimalSeparator);
                    break;

                // Touching the digits a comma groups or scales them and is not itself shown.
                // Anywhere else it is a comma; two in a row still show as one.
                case ',':
                    if (wasAttached)
                    {
                        attached = true;
                    }
                    else
                    {
                        if (!afterComma)
                            builder.Append(',');
                        commaPrinted = true;
                    }

                    break;

                case '%':
                    builder.Append(culture.NumberFormat.PercentSymbol);
                    break;

                default:
                    builder.Append(c);
                    break;
            }
        }
    }

    /// <summary>
    /// Writes one integer placeholder: padding while the digits have not started, then digits,
    /// with the first digit slot taking everything that did not fit — which is how <c>#,##0</c>
    /// shows a million in full rather than truncating it.
    /// </summary>
    private static void EmitWholeDigit(
        StringBuilder builder, char placeholder, string whole, int padding, int overflow,
        ref int index, ref int slotSeen, in FormatPlan plan, CultureInfo culture)
    {
        int slot = slotSeen++;
        if (slot < padding)
        {
            if (placeholder == '0')
                builder.Append('0');
            else if (placeholder == '?')
                builder.Append(' ');
            int remaining = padding - slot - 1 + whole.Length;
            if (plan.GroupThousands && remaining > 0 && remaining % 3 == 0)
            {
                if (placeholder == '0')
                    builder.Append(culture.NumberFormat.NumberGroupSeparator);
                else if (placeholder == '?')
                    builder.Append(' ');
            }
            return;
        }

        if (index >= whole.Length)
            return;

        int take = slot == padding ? overflow + 1 : 1;
        AppendGrouped(builder, whole.AsSpan(index, take), whole.Length - index, plan, culture);
        index += take;
    }

    /// <summary>Appends digits, inserting the group separator at the thousands boundaries.</summary>
    private static void AppendGrouped(
        StringBuilder builder, ReadOnlySpan<char> digits, int remaining, in FormatPlan plan, CultureInfo culture)
    {
        if (!plan.GroupThousands)
        {
            builder.Append(digits);
            return;
        }

        for (int i = 0; i < digits.Length; i++)
        {
            builder.Append(digits[i]);
            int left = remaining - i - 1;
            if (left > 0 && left % 3 == 0)
                builder.Append(culture.NumberFormat.NumberGroupSeparator);
        }
    }

    /// <summary>
    /// Writes one decimal placeholder. A <c>0</c> always shows its digit; a <c>#</c> shows it
    /// only while something other than zero is still to come, and a <c>?</c> leaves a space
    /// instead. That is why <c>0.##0</c> shows a half as <c>0.50</c>: the two optional places
    /// have nothing to show after the five, and the mandatory one adds its zero.
    /// </summary>
    private static void EmitFractionDigit(StringBuilder builder, char placeholder, string fraction, int index, int significant)
    {
        if (index <= significant || (placeholder == '0' && index < fraction.Length))
            builder.Append(fraction[index]);
        else if (placeholder == '0')
            builder.Append('0');
        else if (placeholder == '?')
            builder.Append(' ');
    }

    private static int CountIntegerSlots(string section)
    {
        int slots = 0;
        for (int i = 0; i < section.Length; i++)
        {
            char c = section[i];
            if (c == '"')
                i = NumberFormatRenderer.SkipQuoted(section, i);
            else if (c == '[')
                i = NumberFormatRenderer.SkipBracket(section, i);
            else if (c is '\\' or '_' or '*')
                i++;
            else if (c == '.')
                break;
            else if (c is '0' or '#' or '?')
                slots++;
        }

        return slots;
    }

    /// <summary>
    /// Scientific notation. The mantissa follows the digits before the <c>E</c> and the exponent
    /// the placeholders after it, so <c>0.00E+00</c> gives <c>1.23E+04</c>. Without a digit before
    /// the point the mantissa is below one: <c>.00E+00</c> gives <c>.12E+05</c>.
    /// </summary>
    private static string RenderScientific(
        string section, double number, in FormatPlan plan, CultureInfo culture, bool forText)
    {
        int marker = plan.ExponentPosition;
        string mantissa = section[..marker];
        string exponentMask = section[(marker + 2)..];
        int slots = CountIntegerSlots(mantissa);
        int exponent = 0;
        string digits;
        if (number == 0)
        {
            digits = new string('0', Math.Max(1, slots));
        }
        else
        {
            // The exponent is a multiple of the number of mantissa slots.
            // Split the decimal representation first so subnormal inputs never
            // need division by a power of ten that rounded to zero.
            string text = FifteenDigits.Of(Math.Abs(number)).ToString("0.##############E+0", CultureInfo.InvariantCulture);
            int e = text.IndexOf('E');
            int power = int.Parse(text.AsSpan(e + 1), CultureInfo.InvariantCulture);
            int width = Math.Clamp(slots, 1, 308);
            int shift = slots == 0 ? -1 : ((power % width) + width) % width;
            exponent = power - shift;
            double coefficient = double.Parse(text[..e], CultureInfo.InvariantCulture);
            digits = FixedDigits(shift < 0 ? coefficient / 10 : coefficient * Math.Pow(10, shift), plan.DecimalDigits);
            if (slots == 0 ? digits[0] == '1' : digits.Length > width + (plan.DecimalDigits > 0 ? plan.DecimalDigits + 1 : 0))
            {
                exponent += width;
                digits = FixedDigits(slots == 0 ? 0.1 : 1, plan.DecimalDigits);
            }
        }

        var builder = new StringBuilder();
        if (number < 0)
            builder.Append(culture.NumberFormat.NegativeSign);
        EmitDigits(builder, mantissa, digits, plan, culture, forText);
        builder.Append(section[marker]);

        string sign = exponent < 0 ? culture.NumberFormat.NegativeSign :
            section[marker + 1] == '+' ? culture.NumberFormat.PositiveSign : "";
        Emit(builder, exponentMask, Math.Abs(exponent).ToString(CultureInfo.InvariantCulture), "", default, culture, sign, forText);
        return builder.ToString();
    }
}
