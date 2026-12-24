namespace Cellwright.Formulas.Functions;

/// <summary>
/// The two dynamic array functions that make an array out of nothing rather than reshaping one
/// they were handed.
/// </summary>
internal static class ArrayBuilderFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("SEQUENCE", 1, 4, Sequence, acceptsErrors: true);
        builder.Add("RANDARRAY", 0, 5, RandomArray, isVolatile: true, acceptsErrors: true);
    }

    /// <summary>
    /// <c>SEQUENCE(rows, [columns], [start], [step])</c>: the counting numbers laid out in a
    /// rectangle, filled across each row before moving down. The step is added time and again, so
    /// that a fraction it cannot hold exactly adds up just as it does in Excel.
    /// </summary>
    private static FormulaValue Sequence(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryRead(context, args, 0, 1, out double rows, out CellValue error) ||
            !TryRead(context, args, 1, 1, out double columns, out error) ||
            !TryRead(context, args, 2, 1, out double start, out error) ||
            !TryRead(context, args, 3, 1, out double step, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (RefusalOf(ref rows, ref columns) is { } refusal)
            return FormulaValue.Error(refusal);

        var values = new CellValue[(int)rows * (int)columns];
        double value = start;
        for (int i = 0; i < values.Length; i++)
        {
            values[i] = double.IsFinite(value) ? CellValue.Number(value) : CellValue.Error(ExcelError.Number);
            value += step;
        }

        return FormulaValue.Array(new ArrayValue((int)rows, (int)columns, values));
    }

    /// <summary>
    /// <c>RANDARRAY([rows], [columns], [min], [max], [whole])</c>: a rectangle of random
    /// numbers, whole ones between the bounds inclusive or fractions from the interval below the
    /// top. For whole numbers the bounds have to be whole as well.
    /// </summary>
    private static FormulaValue RandomArray(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        bool whole = false;
        if (!TryRead(context, args, 0, 1, out double rows, out CellValue error) ||
            !TryRead(context, args, 1, 1, out double columns, out error) ||
            !TryRead(context, args, 2, 0, out double minimum, out error) ||
            !TryRead(context, args, 3, 1, out double maximum, out error) ||
            (Args.IsGiven(args, 4) && !Args.TryBoolean(context, args[4], out whole, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        if (RefusalOf(ref rows, ref columns) is { } refusal)
            return FormulaValue.Error(refusal);
        if (minimum > maximum || (whole && (minimum != Math.Floor(minimum) || maximum != Math.Floor(maximum))))
            return FormulaValue.Error(ExcelError.Value);

        var values = new CellValue[(int)rows * (int)columns];
        for (int i = 0; i < values.Length; i++)
        {
            double share = Random.Shared.NextDouble();
            values[i] = CellValue.Number(whole
                ? Math.Min(minimum + Math.Floor(share * (maximum - minimum + 1)), maximum)
                : minimum + (share * (maximum - minimum)));
        }

        return FormulaValue.Array(new ArrayValue((int)rows, (int)columns, values));
    }

    /// <summary>Reads one of the numbers, which an empty cell is a zero for and a missing argument is not.</summary>
    private static bool TryRead(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int index, double otherwise, out double number, out CellValue error)
    {
        number = otherwise;
        error = CellValue.Blank;
        return !Args.IsGiven(args, index) || Args.TryNumber(context, args[index], out number, out error);
    }

    /// <summary>
    /// Rounds a requested shape down and says what is wrong with it, if anything. An empty
    /// rectangle is <c>#CALC!</c> — a shape with nothing in it, which is a different complaint
    /// from a shape that makes no sense at all.
    /// </summary>
    private static ExcelError? RefusalOf(ref double rows, ref double columns)
    {
        rows = Math.Floor(rows);
        columns = Math.Floor(columns);
        if (rows is < 0 or > SheetLimits.MaxRow || columns is < 0 or > SheetLimits.MaxRow)
            return ExcelError.Value;
        if (rows == 0 || columns == 0)
            return ExcelError.Calc;
        return rows * columns > ArrayValue.MaxCells ? ExcelError.Number : null;
    }
}
