namespace Cellwright.Formulas.Functions;

/// <summary>
/// The engineering catalog of §18.17.7: number bases in two's complement, the step functions,
/// and <c>CONVERT</c> with its unit table.
/// </summary>
/// <remarks>
/// All but <c>CONVERT</c> read their last argument first, and stop at the first one that is
/// wrong: <c>DEC2BIN("x",11)</c> is <c>#NUM!</c> for the eleven places.
/// </remarks>
internal static class EngineeringFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("BIN2DEC", 1, 1, (c, a) => FromBase(c, a, 2));
        builder.Add("OCT2DEC", 1, 1, (c, a) => FromBase(c, a, 8));
        builder.Add("HEX2DEC", 1, 1, (c, a) => FromBase(c, a, 16));
        builder.Add("DEC2BIN", 1, 2, (c, a) => ToBase(c, a, 2));
        builder.Add("DEC2OCT", 1, 2, (c, a) => ToBase(c, a, 8));
        builder.Add("DEC2HEX", 1, 2, (c, a) => ToBase(c, a, 16));
        builder.Add("BIN2OCT", 1, 2, (c, a) => Rebase(c, a, 2, 8));
        builder.Add("BIN2HEX", 1, 2, (c, a) => Rebase(c, a, 2, 16));
        builder.Add("OCT2BIN", 1, 2, (c, a) => Rebase(c, a, 8, 2));
        builder.Add("OCT2HEX", 1, 2, (c, a) => Rebase(c, a, 8, 16));
        builder.Add("HEX2BIN", 1, 2, (c, a) => Rebase(c, a, 16, 2));
        builder.Add("HEX2OCT", 1, 2, (c, a) => Rebase(c, a, 16, 8));
        builder.Add("DELTA", 1, 2, Delta);
        builder.Add("GESTEP", 1, 2, GeStep);
        builder.Add("CONVERT", 3, 3, UnitConversions.Convert);
    }

    /// <summary>The digits a number has at most.</summary>
    private const int Digits = 10;

    /// <summary>Bits of the fixed two's-complement window each base works in.</summary>
    private static int Bits(int radix) => radix switch
    {
        2 => 10,   // ten binary digits
        8 => 30,   // ten octal digits
        _ => 40,   // ten hexadecimal digits
    };

    private static FormulaValue FromBase(EvalContext context, ReadOnlySpan<FormulaValue> args, int radix)
    {
        if (!TryParse(context, args[0], radix, out long value, out CellValue error))
            return FormulaValue.Scalar(error);

        return FormulaValue.Number(value);
    }

    private static FormulaValue ToBase(EvalContext context, ReadOnlySpan<FormulaValue> args, int radix) =>
        TryPlaces(context, args, out int places, out CellValue error) &&
        Args.TryNumber(context, args[0], out double number, out error)
            ? Render(Math.Truncate(number), places, radix)
            : FormulaValue.Scalar(error);

    private static FormulaValue Rebase(EvalContext context, ReadOnlySpan<FormulaValue> args, int from, int to) =>
        TryPlaces(context, args, out int places, out CellValue error) &&
        TryParse(context, args[0], from, out long value, out error)
            ? Render(value, places, to)
            : FormulaValue.Scalar(error);

    /// <summary>
    /// Reads how many digits to write at least, zero when that was not said. It has to be a
    /// number of them there can be, even where it changes nothing.
    /// </summary>
    private static bool TryPlaces(EvalContext context, ReadOnlySpan<FormulaValue> args, out int places, out CellValue error)
    {
        places = 0;
        error = CellValue.Blank;
        if (!Args.IsGiven(args, 1))
            return true;
        if (!Args.TryNumber(context, args[1], out double number, out error))
            return false;

        number = Math.Truncate(number);
        places = number is >= 1 and <= Digits ? (int)number : 0;
        error = CellValue.Error(ExcelError.Number);
        return places > 0;
    }

    /// <summary>
    /// Reads a based number of up to ten digits, the top bit carrying the sign. Empty text is a
    /// zero, and spaces are no digits.
    /// </summary>
    private static bool TryParse(EvalContext context, in FormulaValue argument, int radix, out long value, out CellValue error)
    {
        value = 0;
        error = Operators.Dereference(argument, context);
        if (error.IsError)
            return false;

        string text = Coercion.ToText(error, context.DateSystem);
        error = CellValue.Error(ExcelError.Number);
        if (text.Length > Digits)
            return false;

        long magnitude = 0;
        foreach (char c in text)
        {
            int digit = char.ToUpperInvariant(c) switch
            {
                >= '0' and <= '9' => c - '0',
                >= 'A' and <= 'F' => char.ToUpperInvariant(c) - 'A' + 10,
                _ => -1,
            };
            if (digit < 0 || digit >= radix)
                return false;

            magnitude = (magnitude * radix) + digit;
        }

        // Ten digits span a fixed number of bits, and the highest bit is the sign.
        long window = 1L << Bits(radix);
        value = magnitude >= window / 2 ? magnitude - window : magnitude;
        error = CellValue.Blank;
        return true;
    }

    /// <summary>Writes a whole number in the base's ten-digit window.</summary>
    private static FormulaValue Render(double value, int places, int radix)
    {
        long window = 1L << Bits(radix);
        if (value < -(window / 2) || value >= window / 2)
            return FormulaValue.Error(ExcelError.Number);

        // A negative number fills the whole window, however many places were asked for.
        if (value < 0)
            return FormulaValue.Text(ToDigits((long)value + window, radix).PadLeft(Digits, '0'));

        string digits = ToDigits((long)value, radix);
        return places > 0 && places < digits.Length
            ? FormulaValue.Error(ExcelError.Number)
            : FormulaValue.Text(digits.PadLeft(places, '0'));
    }

    private static string ToDigits(long value, int radix)
    {
        if (value == 0)
            return "0";

        Span<char> buffer = stackalloc char[41];
        int at = buffer.Length;
        while (value > 0)
        {
            long digit = value % radix;
            buffer[--at] = (char)(digit < 10 ? '0' + digit : 'A' + digit - 10);
            value /= radix;
        }

        return new string(buffer[at..]);
    }

    private static FormulaValue Delta(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double second = 0;
        CellValue error = CellValue.Blank;
        if (Args.IsGiven(args, 1) && !Args.TryNumber(context, args[1], out second, out error))
            return FormulaValue.Scalar(error);

        return Args.TryNumber(context, args[0], out double first, out error)
            ? FormulaValue.Number(first == second ? 1 : 0)
            : FormulaValue.Scalar(error);
    }

    private static FormulaValue GeStep(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double step = 0;
        CellValue error = CellValue.Blank;
        if (Args.IsGiven(args, 1) && !Args.TryNumber(context, args[1], out step, out error))
            return FormulaValue.Scalar(error);

        return Args.TryNumber(context, args[0], out double number, out error)
            ? FormulaValue.Number(number >= step ? 1 : 0)
            : FormulaValue.Scalar(error);
    }
}
