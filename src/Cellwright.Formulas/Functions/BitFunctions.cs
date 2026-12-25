namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>BITAND</c>, <c>BITOR</c>, <c>BITXOR</c> and the two shifts, which take whole numbers of up to
/// 48 binary digits.
/// </summary>
internal static class BitFunctions
{
    private const int Width = 48;
    private const double Limit = 1L << Width;

    /// <summary>The longest shift Excel knows, in either direction.</summary>
    private const int LongestShift = 53;

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("BITAND", 2, 2, (c, a) => Combine(c, a, static (x, y) => x & y));
        builder.Add("BITOR", 2, 2, (c, a) => Combine(c, a, static (x, y) => x | y));
        builder.Add("BITXOR", 2, 2, (c, a) => Combine(c, a, static (x, y) => x ^ y));
        builder.Add("BITLSHIFT", 2, 2, (c, a) => Shift(c, a, direction: 1));
        builder.Add("BITRSHIFT", 2, 2, (c, a) => Shift(c, a, direction: -1));
    }

    private static FormulaValue Combine(EvalContext context, ReadOnlySpan<FormulaValue> args, Func<long, long, long> combine)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double y, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return HasBits(x) && HasBits(y)
            ? FormulaValue.Number(combine((long)x, (long)y))
            : FormulaValue.Error(ExcelError.Number);
    }

    /// <summary>
    /// Shifts to the left by a positive number of places in the one direction and to the right in
    /// the other. What does not fit into 48 digits is refused, unless all of it is gone: a one
    /// moved by 48 places is <c>#NUM!</c> and by 49 a zero.
    /// </summary>
    private static FormulaValue Shift(EvalContext context, ReadOnlySpan<FormulaValue> args, int direction)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double places, out error))
        {
            return FormulaValue.Scalar(error);
        }

        places = Math.Truncate(places) * direction;
        if (!HasBits(number) || (Math.Abs(places) > LongestShift && number != 0))
            return FormulaValue.Error(ExcelError.Number);
        if (number == 0 || places > Width)
            return FormulaValue.Number(0);

        double shifted = Math.Floor(Math.ScaleB(number, (int)places));
        return shifted < Limit ? FormulaValue.Number(shifted) : FormulaValue.Error(ExcelError.Number);
    }

    private static bool HasBits(double number) => number is >= 0 and < Limit && number == Math.Floor(number);
}
