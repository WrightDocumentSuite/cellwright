using System.Globalization;
using System.Text;
using Cellwright.Styles;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// Rewrites a number format typed under some locale into the invariant vocabulary the renderer
/// understands. Excel stores the format argument of <c>TEXT</c> verbatim, so a Russian file
/// carries <c># ##0,00</c> and <c>ДД.ММ.ГГГГ</c>: the comma is its decimal point, the space its
/// group separator, and the date letters are not the English ones.
/// </summary>
/// <remarks>
/// The rules were read off Excel itself, formatting the same numbers under six separator
/// settings and a Russian regional format. They are the invariant grammar with the characters
/// swapped — with a few turns of their own:
/// <list type="bullet">
/// <item>The group separator is a separator only straight after a digit placeholder: between
/// two it groups, at the end it divides by a thousand — even when it is a space, so
/// <c>0,00 %</c> shows a thousandth of what its author meant. Anywhere else it is itself.</item>
/// <item>A space before the locale's own currency sign is the one exception: <c>0,00 ₽</c>
/// keeps the space and the number.</item>
/// <item>A point that is neither separator is not a character a number format may put
/// before its digits; Excel answers <c>#VALUE!</c>. A comma in the same position is a
/// literal.</item>
/// </list>
/// Russian date letters and the Russian name of the General format are understood as well.
/// Excel under that locale does not accept the English letters at all; here both work.
/// </remarks>
internal static class LocalizedFormatCode
{
    private static bool IsDigitPlaceholder(char c) => c is '#' or '0' or '?';

    private static bool IsSpace(char c) => c is ' ' or '\u00A0' or '\u202F';

    /// <summary>
    /// Translates a format code, or returns <see langword="null"/> when Excel would refuse it
    /// under this culture.
    /// </summary>
    public static string? ToInvariant(string code, CultureInfo culture)
    {
        NumberFormatInfo numbers = culture.NumberFormat;
        string decimalSeparator = numbers.NumberDecimalSeparator;
        string groupSeparator = numbers.NumberGroupSeparator;
        Letters? letters = Letters.For(culture);
        bool invariantSeparators = decimalSeparator == "." && groupSeparator == ",";
        if (invariantSeparators && letters is null)
            return code;

        // Locales whose group separator is a narrow or non-breaking space get it typed as a
        // plain space, which is also what the space in "# ##0" means to their Excel.
        bool spaceGroups = groupSeparator.Length == 1 && IsSpace(groupSeparator[0]);
        string currency = numbers.CurrencySymbol;

        var builder = new StringBuilder(code.Length + 8);

        // Whether the last thing written was a digit placeholder or a separator attached to one.
        bool afterDigit = false;
        for (int i = 0; i < code.Length; i++)
        {
            char c = code[i];
            switch (c)
            {
                case '"':
                    {
                        int closing = code.IndexOf('"', i + 1);
                        int end = closing < 0 ? code.Length - 1 : closing;
                        builder.Append(code, i, end - i + 1);
                        i = end;
                        afterDigit = false;
                        continue;
                    }

                case '\\' or '_' or '*' when i + 1 < code.Length:
                    builder.Append(c).Append(code[i + 1]);
                    i++;
                    afterDigit = false;
                    continue;

                case '[':
                    {
                        int bracket = code.IndexOf(']', i + 1);
                        int stop = bracket < 0 ? code.Length - 1 : bracket;
                        AppendBracket(builder, code.AsSpan(i, stop - i + 1), decimalSeparator, letters);
                        i = stop;
                        afterDigit = false;
                        continue;
                    }

                case ';':
                    builder.Append(c);
                    afterDigit = false;
                    continue;

                default:
                    break;
            }

            if (IsDigitPlaceholder(c))
            {
                builder.Append(c);
                afterDigit = true;
                continue;
            }

            if (!invariantSeparators && Matches(code, i, decimalSeparator))
            {
                builder.Append('.');
                i += decimalSeparator.Length - 1;
                afterDigit = true;
                continue;
            }

            bool isGroup = !invariantSeparators &&
                (Matches(code, i, groupSeparator) || (spaceGroups && IsSpace(c)));
            if (isGroup)
            {
                int length = spaceGroups ? 1 : groupSeparator.Length;
                bool beforeCurrency = spaceGroups && currency.Length > 0 &&
                    code.AsSpan(i + 1).StartsWith(currency, StringComparison.Ordinal);
                if (afterDigit && !beforeCurrency)
                {
                    builder.Append(',');
                }
                else
                {
                    AppendLiteral(builder, c);
                    afterDigit = false;
                }

                i += length - 1;
                continue;
            }

            if (!invariantSeparators && c == '.')
            {
                // Not a separator here, and Excel does not take it for a literal when digits
                // follow: "0.00" under a comma locale is no format at all. After the digits,
                // or among date letters, it is a full stop.
                if (i + 1 < code.Length && IsDigitPlaceholder(code[i + 1]))
                    return null;

                builder.Append("\\.");
                afterDigit = false;
                continue;
            }

            if (!invariantSeparators && c == ',')
            {
                builder.Append("\\,");
                afterDigit = false;
                continue;
            }

            if (letters is not null && code.AsSpan(i).StartsWith(letters.General, StringComparison.OrdinalIgnoreCase))
            {
                builder.Append("General");
                i += letters.General.Length - 1;
                afterDigit = false;
                continue;
            }

            if (letters is not null && letters.TryTranslate(c, out char translated))
            {
                builder.Append(translated);
                afterDigit = false;
                continue;
            }

            // The exponent sits inside the number, so a separator after it still belongs to
            // the digits: "0 E+00" under a space separator is a thousandth in scientific form.
            if (afterDigit && c is 'E' or 'e' && i + 1 < code.Length && code[i + 1] is '+' or '-')
            {
                builder.Append(c).Append(code[i + 1]);
                i++;
                continue;
            }

            builder.Append(c);
            afterDigit = false;
        }

        return builder.ToString();
    }

    /// <summary>
    /// Copies a bracketed part. An elapsed-time unit gets its letters translated and a condition
    /// its decimal separator; colours, locale tags and everything else pass through.
    /// </summary>
    private static void AppendBracket(
        StringBuilder builder, ReadOnlySpan<char> bracket, string decimalSeparator, Letters? letters)
    {
        ReadOnlySpan<char> body = bracket.Length >= 2 ? bracket[1..^1] : default;
        if (letters is not null && !body.IsEmpty && IsElapsedUnit(body, letters))
        {
            builder.Append('[');
            foreach (char c in body)
            {
                letters.TryTranslate(c, out char translated);
                builder.Append(translated == NumberFormatRenderer.ExplicitMinute ? 'm' : translated);
            }

            builder.Append(']');
            return;
        }

        if (!body.IsEmpty && body[0] is '<' or '>' or '=' && decimalSeparator != ".")
        {
            builder.Append(bracket.ToString().Replace(decimalSeparator, ".", StringComparison.Ordinal));
            return;
        }

        builder.Append(bracket);
    }

    /// <summary>Whether a bracket holds one repeated hour, minute or second letter.</summary>
    private static bool IsElapsedUnit(ReadOnlySpan<char> body, Letters letters)
    {
        if (!letters.TryTranslate(body[0], out char unit) ||
            unit is not ('h' or 'm' or 's' or NumberFormatRenderer.ExplicitMinute))
        {
            return false;
        }

        foreach (char c in body)
        {
            if (char.ToUpperInvariant(c) != char.ToUpperInvariant(body[0]))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Writes a character that stands for itself. A space and an apostrophe mean nothing to the
    /// invariant grammar; a point or a comma would, and are escaped.
    /// </summary>
    private static void AppendLiteral(StringBuilder builder, char c)
    {
        if (c is '.' or ',')
            builder.Append('\\');
        builder.Append(c);
    }

    private static bool Matches(string code, int index, string separator) =>
        separator.Length > 0 && code.AsSpan(index).StartsWith(separator, StringComparison.Ordinal);

    /// <summary>
    /// The date and time letters of a language, and its name for the General format.
    /// </summary>
    /// <remarks>
    /// Only Russian is here, because it is the only table checked against an Excel running
    /// under that regional format — eighty formats, among them the one that makes guessing
    /// unsafe: a lowercase <c>м</c> is minutes wherever it stands, while a capital <c>М</c> is
    /// a month unless hours or seconds are next to it. Other languages have their own letters
    /// and, presumably, their own such turns; they belong here once they have been measured.
    /// </remarks>
    private sealed class Letters
    {
        private static readonly Letters Russian = new("Основной");

        private Letters(string general) => General = general;

        public string General { get; }

        public static Letters? For(CultureInfo culture) =>
            culture.TwoLetterISOLanguageName == "ru" ? Russian : null;

        public bool TryTranslate(char c, out char invariant)
        {
            invariant = c switch
            {
                'Д' or 'д' => 'd',
                'Г' or 'г' => 'y',
                'Ч' or 'ч' => 'h',
                'С' or 'с' => 's',
                'М' => 'm',
                'м' => NumberFormatRenderer.ExplicitMinute,
                _ => '\0',
            };
            return invariant != '\0';
        }
    }
}
