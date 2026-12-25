using System.Buffers;
using System.Globalization;
using System.Text;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// String functions. Positions are 1-based as in Excel, and results longer than a cell can
/// hold become <c>#VALUE!</c>, except for those of <c>CONCATENATE</c>, which are cut.
/// </summary>
internal static class TextFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("CONCAT", 1, FunctionDefinition.Unlimited, Concat, wantsRawReferences: true);
        builder.Add("CONCATENATE", 1, FunctionDefinition.Unlimited, Concatenate);
        builder.Add("TEXTJOIN", 3, FunctionDefinition.Unlimited, TextJoin, wantsRawReferences: true);
        builder.Add("LEN", 1, 1, (c, a) => FormulaValue.Number(Args.Text(c, a[0]).Length));
        builder.Add("LEFT", 1, 2, (c, a) => Slice(c, a, fromLeft: true));
        builder.Add("RIGHT", 1, 2, (c, a) => Slice(c, a, fromLeft: false));
        builder.Add("MID", 3, 3, Mid);
        builder.Add("TRIM", 1, 1, (c, a) => Wrap(Trim(Args.Text(c, a[0]))));
        builder.Add("CLEAN", 1, 1, (c, a) => Wrap(Clean(Args.Text(c, a[0]))));
        builder.Add("UPPER", 1, 1, (c, a) => FormulaValue.Text(LetterCase.Upper(Args.Text(c, a[0]))));
        builder.Add("LOWER", 1, 1, (c, a) => FormulaValue.Text(LetterCase.Lower(Args.Text(c, a[0]))));
        builder.Add("PROPER", 1, 1, (c, a) => FormulaValue.Text(LetterCase.Proper(Args.Text(c, a[0]))));
        builder.Add("SUBSTITUTE", 3, 4, Substitute);
        builder.Add("REPLACE", 4, 4, Replace);
        builder.Add("FIND", 2, 3, (c, a) => Search(c, a, StringComparison.Ordinal, wildcards: false));
        builder.Add("SEARCH", 2, 3, (c, a) => Search(c, a, StringComparison.OrdinalIgnoreCase, wildcards: true));
        builder.Add("REPT", 2, 2, Repeat);
        builder.Add("ENCODEURL", 1, 1, EncodeUrl);
        builder.Add("EXACT", 2, 2, (c, a) => FormulaValue.Boolean(string.Equals(Args.Text(c, a[0]), Args.Text(c, a[1]), StringComparison.Ordinal)));
        builder.Add("VALUE", 1, 1, Value);
        builder.Add("T", 1, 1, (c, a) => Operators.Dereference(a[0], c) is { IsText: true } text ? FormulaValue.Scalar(text) : FormulaValue.Text(""));
        builder.Add("TEXT", 2, 2, Text);
        builder.Add("FIXED", 1, 3, Fixed);
    }

    /// <summary>The most decimals <c>FIXED</c> and <c>DOLLAR</c> write.</summary>
    internal const int MostDecimals = 127;

    /// <summary>The longest text a number format gives in a formula, and the longest format <c>TEXT</c> reads.</summary>
    internal const int LongestFormatted = 255;

    /// <summary>
    /// <c>FIXED(number, [decimals], [no_commas])</c> rounds a number and returns it as text.
    /// Negative decimals round to the left of the point, so <c>FIXED(12345.6,-2)</c> is 12,300.
    /// </summary>
    private static FormulaValue Fixed(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error))
            return FormulaValue.Scalar(error);

        int decimals = 2;
        if (Args.IsGiven(args, 1))
        {
            if (!Args.TryNumber(context, args[1], out double requested, out error))
                return FormulaValue.Scalar(error);
            decimals = (int)Math.Truncate(requested);
        }

        bool grouped = true;
        if (args.Length > 2)
        {
            if (!Args.TryBoolean(context, args[2], out bool suppress, out error))
                return FormulaValue.Scalar(error);
            grouped = !suppress;
        }

        if (decimals > MostDecimals)
            return FormulaValue.Error(ExcelError.Value);

        if (decimals < 0)
        {
            number = Args.Round(number, decimals);
            decimals = 0;
        }

        string format = (grouped ? "#,##0" : "0") + (decimals > 0 ? "." + new string('0', decimals) : "");
        string text = FifteenDigits.Of(number).ToString(format, CultureInfo.InvariantCulture);

        // What rounds to nothing has no sign in Excel: −0.001 is 0.00.
        if (text[0] == '-' && !text.AsSpan(1).ContainsAnyExcept("0,."))
            text = text[1..];

        return text.Length > LongestFormatted ? FormulaValue.Error(ExcelError.Value) : FormulaValue.Text(text);
    }

    /// <summary>
    /// <c>TEXT(value, format)</c> renders a value through a number format code. Formatting is
    /// culture-invariant, like the rest of the library: the separators and month names do not
    /// change with the machine the code runs on.
    /// </summary>
    private static FormulaValue Text(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        CellValue value = Operators.Dereference(args[0], context);
        if (value.IsError)
            return FormulaValue.Scalar(value);

        // Text that stands for a number is formatted as one. A section for text gets the rest.
        if (value.IsText && Coercion.ToNumber(value, context.DateSystem) is { IsNumber: true } number)
            value = number;

        string code = Args.Text(context, args[1]);
        if (code.Length > LongestFormatted)
            return FormulaValue.Error(ExcelError.Value);

        CultureInfo culture = context.FormatCulture;
        if (!ReferenceEquals(culture, CultureInfo.InvariantCulture))
        {
            // A format Excel refuses under this locale — a point beside the digits where the
            // point is no separator — is #VALUE! there, and here.
            if (LocalizedFormatCode.ToInvariant(code, culture) is not { } translated)
                return FormulaValue.Error(ExcelError.Value);
            code = translated;
            culture = context.TextOutputCulture;
        }

        string? result = Cellwright.Styles.NumberFormatRenderer.FormatForText(value, code, culture, context.DateSystem);
        return result is null || result.Length > LongestFormatted
            ? FormulaValue.Error(ExcelError.Value)
            : FormulaValue.Text(result);
    }

    private static FormulaValue Concat(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        var builder = new StringBuilder();
        foreach (ref readonly FormulaValue arg in args)
        {
            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                if (values.Current.IsError)
                    return FormulaValue.Scalar(values.Current);

                string text = Coercion.ToText(values.Current, context.DateSystem);
                if ((long)text.Length * values.Weight > SheetLimits.MaxCellTextLength - builder.Length)
                    return FormulaValue.Error(ExcelError.Calc);
                builder.Insert(builder.Length, text, values.Weight);
            }
        }

        return FormulaValue.Text(builder.ToString());
    }

    private static FormulaValue Concatenate(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = "";
        foreach (ref readonly FormulaValue arg in args)
            text = Operators.Join(text, Args.Text(context, arg));
        return FormulaValue.Text(text);
    }

    /// <summary>
    /// <c>TEXTJOIN(separator, ignore_empty, …)</c>. Several separators are put in one after the
    /// other, starting over at the end: <c>TEXTJOIN({", ","; "},TRUE,A1:A9)</c> joins in pairs.
    /// </summary>
    private static FormulaValue TextJoin(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Operators.TryGetElements(args[0], context, out ArrayValue given))
            return FormulaValue.Error(ExcelError.Value);

        var separators = new string[given.Count];
        for (int i = 0; i < separators.Length; i++)
        {
            if (given.Values[i].IsError)
                return FormulaValue.Scalar(given.Values[i]);
            separators[i] = Coercion.ToText(given.Values[i], context.DateSystem);
        }

        bool ignoreEmpty = true;
        if (!args[1].IsOmitted && !Args.TryBoolean(context, args[1], out ignoreEmpty, out CellValue error))
            return FormulaValue.Scalar(error);

        var builder = new StringBuilder();
        int joined = 0;
        foreach (ref readonly FormulaValue arg in args[2..])
        {
            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                CellValue value = values.Current;
                if (value.IsError)
                    return FormulaValue.Scalar(value);
                if (ignoreEmpty && (value.IsBlank || (value.IsText && value.GetText().Length == 0)))
                    continue;

                string text = Coercion.ToText(value, context.DateSystem);
                for (int left = values.Weight; left > 0; left--)
                {
                    if (joined > 0)
                        builder.Append(separators[(joined - 1) % separators.Length]);
                    builder.Append(text);
                    joined++;
                    if (builder.Length > SheetLimits.MaxCellTextLength)
                        return FormulaValue.Error(ExcelError.Calc);
                }
            }
        }

        return FormulaValue.Text(builder.ToString());
    }

    /// <summary>
    /// <c>LEFT</c> and <c>RIGHT</c>. Two halves of a character outside the first 65,536, as those
    /// of an emoji, count as one here, though <c>LEN</c>, <c>MID</c> and all others count two.
    /// </summary>
    private static FormulaValue Slice(EvalContext context, ReadOnlySpan<FormulaValue> args, bool fromLeft)
    {
        string text = Args.Text(context, args[0]);
        int count = Math.Min(text.Length, 1);
        if (args.Length > 1 && !Args.TryCount(context, args[1], out count, out CellValue error, atMost: text.Length))
            return FormulaValue.Scalar(error);

        int taken = 0;
        for (; count > 0 && taken < text.Length; count--)
        {
            int at = fromLeft ? taken : text.Length - taken - 2;
            taken += at >= 0 && at + 1 < text.Length && char.IsSurrogatePair(text[at], text[at + 1]) ? 2 : 1;
        }

        return Wrap(fromLeft ? text[..taken] : text[^taken..]);
    }

    private static FormulaValue Mid(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]);
        if (!Args.TryCount(context, args[1], out int start, out CellValue error) ||
            !Args.TryCount(context, args[2], out int count, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (start < 1)
            return FormulaValue.Error(ExcelError.Value);
        if (start > text.Length)
            return FormulaValue.Text("");

        int available = Math.Min(count, text.Length - start + 1);
        return Wrap(text.Substring(start - 1, available));
    }

    /// <summary>
    /// <c>ENCODEURL(text)</c>: everything but Latin letters, digits, <c>-</c>, <c>.</c> and <c>_</c>
    /// as the bytes of UTF-8 behind percent signs. The tilde is written that way too, though no
    /// address asks for it, and a result as long as a cell can hold is one character too long.
    /// Half of a pair of characters has no bytes, and is <c>#VALUE!</c>.
    /// </summary>
    private static FormulaValue EncodeUrl(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        var encoded = new StringBuilder();
        Span<byte> parts = stackalloc byte[4];
        ReadOnlySpan<char> text = Args.Text(context, args[0]);
        while (!text.IsEmpty)
        {
            if (Rune.DecodeFromUtf16(text, out Rune character, out int length) != OperationStatus.Done)
                return FormulaValue.Error(ExcelError.Value);

            text = text[length..];
            if (character.IsAscii && ((char)character.Value is '-' or '.' or '_' || char.IsAsciiLetterOrDigit((char)character.Value)))
            {
                encoded.Append((char)character.Value);
                continue;
            }

            foreach (byte part in parts[..character.EncodeToUtf8(parts)])
                encoded.Append('%').Append(part.ToString("X2", CultureInfo.InvariantCulture));
        }

        return encoded.Length >= SheetLimits.MaxCellTextLength
            ? FormulaValue.Error(ExcelError.Value)
            : FormulaValue.Text(encoded.ToString());
    }

    private static FormulaValue Substitute(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]);
        string search = Args.Text(context, args[1]);
        string replacement = Args.Text(context, args[2]);
        if (args.Length == 3)
            return Wrap(search.Length == 0 ? text : text.Replace(search, replacement, StringComparison.Ordinal));

        // Which one it is has to be a number: a logical value is not taken for one.
        if (Operators.Dereference(args[3], context).IsBoolean)
            return FormulaValue.Error(ExcelError.Value);
        if (!Args.TryInteger(context, args[3], out int occurrence, out CellValue error, tooLarge: ExcelError.Value))
            return FormulaValue.Scalar(error);
        if (occurrence is < 1 or int.MaxValue)
            return FormulaValue.Error(ExcelError.Value);
        if (search.Length == 0)
            return Wrap(text);

        int position = -1;
        for (int i = 0; i < occurrence; i++)
        {
            position = text.IndexOf(search, position + 1, StringComparison.Ordinal);
            if (position < 0)
                return Wrap(text);
        }

        return Wrap(string.Concat(text.AsSpan(0, position), replacement, text.AsSpan(position + search.Length)));
    }

    private static FormulaValue Replace(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]);
        if (!Args.TryCount(context, args[1], out int start, out CellValue error) ||
            !Args.TryCount(context, args[2], out int count, out error))
        {
            return FormulaValue.Scalar(error);
        }

        string replacement = Args.Text(context, args[3]);
        if (start is < 1 or > SheetLimits.MaxCellTextLength || count > SheetLimits.MaxCellTextLength)
            return FormulaValue.Error(ExcelError.Value);

        int prefix = Math.Min(start - 1, text.Length);
        int suffixStart = prefix + Math.Min(count, text.Length - prefix);
        return Wrap(string.Concat(text.AsSpan(0, prefix), replacement, text.AsSpan(suffixStart)));
    }

    private static FormulaValue Search(
        EvalContext context, ReadOnlySpan<FormulaValue> args, StringComparison comparison, bool wildcards)
    {
        string needle = Args.Text(context, args[0]);
        string haystack = Args.Text(context, args[1]);
        int start = 1;
        if (args.Length > 2 && !Args.TryInteger(context, args[2], out start, out CellValue error, tooLarge: ExcelError.Value))
            return FormulaValue.Scalar(error);

        // FIND finds nothing at all right behind the end, and SEARCH does not.
        if (start < 1 || start > haystack.Length + (wildcards ? 0 : 1))
            return FormulaValue.Error(ExcelError.Value);

        int index = wildcards && Wildcard.IsPattern(needle)
            ? Wildcard.IndexOf(haystack, needle, start - 1)
            : haystack.IndexOf(needle, start - 1, comparison);

        return index < 0 ? FormulaValue.Error(ExcelError.Value) : FormulaValue.Number(index + 1);
    }

    private static FormulaValue Repeat(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]);
        if (!Args.TryCount(context, args[1], out int count, out CellValue error))
            return FormulaValue.Scalar(error);
        if (text.Length == 0)
            return FormulaValue.Text("");
        if ((long)text.Length * count > SheetLimits.MaxCellTextLength)
            return FormulaValue.Error(ExcelError.Value);

        return Wrap(string.Concat(Enumerable.Repeat(text, count)));
    }

    private static FormulaValue Value(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        CellValue value = Operators.Dereference(args[0], context);
        if (value.IsBlank)
            return FormulaValue.Number(0);
        if (value.IsNumber)
            return FormulaValue.Scalar(value);

        // Only here and in DATEVALUE and TIMEVALUE may blanks stand before a date or a time.
        string text = Args.Text(context, args[0]).TrimStart(' ');
        return FormulaValue.Scalar(Coercion.ParseNumber(text, context.DateSystem));
    }

    private static string Trim(string text)
    {
        // Excel's TRIM also collapses runs of interior spaces.
        var builder = new StringBuilder(text.Length);
        bool pendingSpace = false;
        foreach (char c in text.Trim(' '))
        {
            if (c == ' ')
            {
                pendingSpace = true;
                continue;
            }

            if (pendingSpace && builder.Length > 0)
                builder.Append(' ');
            pendingSpace = false;
            builder.Append(c);
        }

        return builder.ToString();
    }

    private static string Clean(string text)
    {
        var builder = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            // The delete character is the one control character that stays.
            if (!char.IsControl(c) || c == '\u007F')
                builder.Append(c);
        }

        return builder.ToString();
    }

    private static FormulaValue Wrap(string text) =>
        text.Length > SheetLimits.MaxCellTextLength ? FormulaValue.Error(ExcelError.Value) : FormulaValue.Text(text);
}
