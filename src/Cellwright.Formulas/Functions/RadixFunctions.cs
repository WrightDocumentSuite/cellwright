namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>BASE</c> and <c>DECIMAL</c>: a number written with the digits of any base up to 36, and read
/// from them again. Unlike <c>DEC2HEX</c> and its family they know no negative numbers and are not
/// held to ten digits.
/// </summary>
internal static class RadixFunctions
{
    private const string Digits = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
    private const int LongestText = 255;

    /// <summary>The first whole number a double may not tell from the next one.</summary>
    private const double Limit = 1L << 53;

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("BASE", 2, 3, Base);
        builder.Add("DECIMAL", 2, 2, Decimal);
    }

    /// <summary>
    /// <c>BASE(number, radix, [length])</c>. The length is a least one, and a zero has none of its
    /// own: it is <c>0</c> when no length is given and nothing at all when that is zero.
    /// </summary>
    private static FormulaValue Base(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double length = 1;
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double radix, out error) ||
            (Args.IsGiven(args, 2) && !Args.TryNumber(context, args[2], out length, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        radix = Math.Truncate(radix);
        if (number is < 0 or >= Limit || !IsRadix(radix) || length is < 0 or >= LongestText + 1)
            return FormulaValue.Error(ExcelError.Number);

        Span<char> written = stackalloc char[LongestText];
        int at = written.Length;
        for (long left = (long)number; left > 0; left /= (long)radix)
            written[--at] = Digits[(int)(left % (long)radix)];

        int from = Math.Min(at, written.Length - (int)length);
        written[from..at].Fill('0');
        return FormulaValue.Text(new string(written[from..]));
    }

    /// <summary>
    /// <c>DECIMAL(text, radix)</c>. Blanks may stand in front and nowhere else. As programmers write
    /// them, a number in base 16 may begin with <c>0x</c> or <c>x</c> and end with <c>h</c>, and one
    /// in base 2 end with <c>b</c>, except that a mere zero has none of these at its end.
    /// </summary>
    private static FormulaValue Decimal(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string given = Args.Text(context, args[0]);
        if (!Args.TryNumber(context, args[1], out double radix, out CellValue error))
            return FormulaValue.Scalar(error);
        if (given.Length > LongestText)
            return FormulaValue.Error(ExcelError.Value);

        radix = Math.Truncate(radix);
        if (!IsRadix(radix))
            return FormulaValue.Error(ExcelError.Number);

        ReadOnlySpan<char> text = WithoutMarks(given.AsSpan().TrimStart(" \t"), radix);

        // Beyond what a double holds exactly the last digit depends on the order of the additions,
        // and Excel begins at the right.
        double number = 0;
        double place = 1;
        for (int i = text.Length - 1; i >= 0; i--, place *= radix)
        {
            int digit = Digits.IndexOf(char.ToUpperInvariant(text[i]), StringComparison.Ordinal);
            if (digit < 0 || digit >= radix)
                return FormulaValue.Error(ExcelError.Number);
            if (digit > 0)
                number += digit * place;
        }

        return double.IsFinite(number) ? FormulaValue.Number(number) : FormulaValue.Error(ExcelError.Number);
    }

    /// <summary>The digits alone. What cannot be taken off stays, and is no digit then.</summary>
    private static ReadOnlySpan<char> WithoutMarks(ReadOnlySpan<char> text, double radix)
    {
        bool hasPrefix = false;
        if (radix == 16 && text.TrimStart('0') is ['x' or 'X', ..] number)
        {
            hasPrefix = true;
            text = number[1..];
        }

        bool hasEnding = text.Length > 0 && ((radix == 16 && text[^1] is 'h' or 'H') || (radix == 2 && text[^1] is 'b' or 'B'));
        return hasEnding && (hasPrefix || text[..^1].ContainsAnyExcept('0')) ? text[..^1] : text;
    }

    private static bool IsRadix(double radix) => radix is >= 2 and <= 36;
}
