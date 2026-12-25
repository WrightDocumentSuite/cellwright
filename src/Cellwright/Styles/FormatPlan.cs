namespace Cellwright.Styles;

/// <summary>
/// What one section of a number format asks for, worked out in a single scan before anything is
/// rendered. The digit counts decide the padding, and the scaling has to be known up front
/// because a trailing comma divides the number before any digit is placed.
/// </summary>
internal readonly record struct FormatPlan
{
    /// <summary>Whether the section spells out a date or a time rather than a number.</summary>
    public bool IsTemporal { get; init; }

    /// <summary>
    /// Whether the section shows an elapsed duration, written <c>[h]</c> or <c>[mm]</c>. Behind a
    /// day or a year Excel reads the brackets as the plain letters.
    /// </summary>
    public bool IsElapsed => ElapsedUnit != '\0';

    internal char ElapsedUnit { get; init; }

    /// <summary>Whether a time in the section is on a twelve-hour clock.</summary>
    public bool HasMeridiem { get; init; }

    /// <summary>Mandatory digits before the decimal point, from the <c>0</c> placeholders.</summary>
    public int IntegerDigits { get; init; }

    /// <summary>Digit positions after the decimal point, mandatory and optional together.</summary>
    public int DecimalDigits { get; init; }

    /// <summary>Mandatory digits after the decimal point, from the <c>0</c> placeholders.</summary>
    public int RequiredDecimals { get; init; }

    /// <summary>Whether thousands are grouped, which a comma between digit placeholders asks for.</summary>
    public bool GroupThousands { get; init; }

    /// <summary>How many times the number is divided by a thousand, from the trailing commas.</summary>
    public int ThousandScale { get; init; }

    /// <summary>Whether the section has any digit placeholder at all.</summary>
    public bool HasDigits { get; init; }

    /// <summary>Whether the section has a decimal point, which shows the whole part even without a placeholder.</summary>
    public bool HasPoint { get; init; }

    /// <summary>How many times the number is multiplied by a hundred, from the percent signs.</summary>
    public int PercentScale { get; init; }

    /// <summary>Whether the section uses scientific notation.</summary>
    public bool IsScientific => ExponentPosition > 0;

    internal int ExponentPosition { get; init; }

    /// <summary>
    /// Whether the section shows a ratio rather than decimals, as <c># ?/?</c> does. A date
    /// separates its parts with the same character, so this only holds where nothing temporal
    /// was seen.
    /// </summary>
    public bool IsFraction { get; init; }

    /// <summary>
    /// The unit a part in brackets counts, as <c>[hh]</c> does with hours: one letter for hours,
    /// minutes or seconds, however often it is repeated. Anything else has none, and the colour
    /// <c>[Magenta]</c> is not a number of minutes.
    /// </summary>
    internal static char ElapsedUnitIn(ReadOnlySpan<char> body)
    {
        char unit = body.IsEmpty ? '\0' : char.ToLowerInvariant(body[0]);
        if (unit is not ('h' or 'm' or 's'))
            return '\0';

        foreach (char c in body)
        {
            if (char.ToLowerInvariant(c) != unit)
                return '\0';
        }

        return unit;
    }

    /// <summary>Reads a section and works out how it wants its number laid out.</summary>
    public static FormatPlan Analyze(string section)
    {
        bool temporal = false;
        bool sawDate = false;
        char elapsedUnit = '\0';
        bool meridiem = false;
        int exponentPosition = 0;
        bool group = false;
        int integerDigits = 0;
        int decimalDigits = 0;
        int requiredDecimals = 0;
        int percent = 0;
        int scale = 0;
        bool afterPoint = false;
        bool afterExponent = false;
        bool sawDigit = false;
        bool ratio = false;

        // A comma belongs to the number only while it touches it: straight after a digit
        // placeholder, or after another comma that does. 'attached' says the scan is still
        // touching, 'pending' counts the commas since the last placeholder. They divide by a
        // thousand when they close the digits — before the point, or at the end — and mean
        // nothing when more digits follow. Any other comma is a character to print.
        bool attached = false;
        int pending = 0;

        for (int i = 0; i < section.Length; i++)
        {
            char c = section[i];
            bool wasAttached = attached;
            attached = false;
            switch (c)
            {
                case '"':
                    i = NumberFormatRenderer.SkipQuoted(section, i);
                    break;

                case '\\' or '*' or '_':
                    i++;
                    break;

                case '[':
                    {
                        int end = NumberFormatRenderer.SkipBracket(section, i);
                        char unit = ElapsedUnitIn(section.AsSpan(i + 1, Math.Max(0, end - i - 1)));
                        temporal |= unit != '\0';
                        if (unit != '\0' && !sawDate)
                            elapsedUnit = unit;

                        i = end;
                        break;
                    }

                case 'y' or 'Y' or 'd' or 'D':
                    temporal = true;
                    sawDate = true;
                    break;

                case 'h' or 'H' or 's' or 'S' or NumberFormatRenderer.ExplicitMinute:
                    temporal = true;
                    break;

                // A lone 'm' is a month or a minute depending on its neighbours, but either way
                // the section is temporal — unless it is the 'm' of "AM/PM", handled below.
                case 'm' or 'M':
                    temporal = true;
                    break;

                case 'A' or 'a':
                    if (Matches(section, i, "AM/PM") || Matches(section, i, "A/P"))
                    {
                        meridiem = true;
                        temporal = true;
                        i += Matches(section, i, "AM/PM") ? 4 : 2;
                    }

                    break;

                // The placeholders after the E belong to the exponent and say nothing about how
                // many decimals the mantissa carries.
                case '0' or '#' or '?' when afterExponent:
                    break;

                case '0' or '#' or '?':
                    sawDigit = true;
                    attached = true;
                    pending = 0;
                    if (afterPoint)
                    {
                        decimalDigits++;
                        if (c == '0')
                            requiredDecimals = decimalDigits;
                    }
                    else if (c == '0')
                    {
                        integerDigits++;
                    }

                    break;

                case '.':
                    if (wasAttached)
                        scale += pending;
                    pending = 0;
                    afterPoint = true;
                    break;

                case ',' when wasAttached:
                    attached = true;
                    pending++;
                    group |= !afterPoint && HasDigitAfter(section, i);
                    break;

                case '%':
                    percent++;
                    break;

                // Placeholders either side of a slash ask for a ratio. A date uses the same
                // character, so this only counts where nothing has named a date part.
                case '/' when sawDigit:
                    // Literal characters may separate the slash from either set of digits.
                    ratio = true;
                    break;

                case 'E' or 'e':
                    if (sawDigit && !afterExponent && i + 1 < section.Length && section[i + 1] is '+' or '-')
                    {
                        exponentPosition = i;
                        afterExponent = true;
                    }

                    break;

                default:
                    break;
            }
        }

        return new FormatPlan
        {
            IsTemporal = temporal,
            ElapsedUnit = elapsedUnit,
            HasMeridiem = meridiem,
            IntegerDigits = integerDigits,
            DecimalDigits = decimalDigits,
            RequiredDecimals = requiredDecimals,
            GroupThousands = group,
            ThousandScale = scale + pending,
            HasDigits = sawDigit,
            HasPoint = afterPoint,
            PercentScale = percent,
            ExponentPosition = exponentPosition,
            IsFraction = ratio && !temporal,
        };
    }

    private static bool HasDigitAfter(string section, int position)
    {
        for (int i = position + 1; i < section.Length; i++)
        {
            if (section[i] is '0' or '#' or '?')
                return true;
            if (section[i] != ',')
                return false;
        }

        return false;
    }

    private static bool Matches(string section, int position, string token) =>
        section.AsSpan(position).StartsWith(token, StringComparison.OrdinalIgnoreCase);
}
