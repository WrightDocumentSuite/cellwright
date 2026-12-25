namespace Cellwright.Formulas.Functions;

/// <summary>
/// The matrix trio of §18.17.7: multiply, invert, take the determinant, and the unit matrix of
/// Excel 2013. The three demand every
/// cell be a number. The first one that is not decides, before the shape is looked at: an error
/// is the answer itself, a blank or a word is <c>#VALUE!</c>.
/// </summary>
internal static class MatrixFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("MMULT", 2, 2, Multiply, wantsRawReferences: true);
        builder.Add("MINVERSE", 1, 1, Inverse, wantsRawReferences: true);
        builder.Add("MDETERM", 1, 1, Determinant, wantsRawReferences: true);
        builder.Add("MUNIT", 1, 1, Unit);
    }

    private static FormulaValue Multiply(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadMatrix(context, args[0], out double[,] left, out FormulaValue refused) ||
            !TryReadMatrix(context, args[1], out double[,] right, out refused))
        {
            return refused;
        }

        if (left.GetLength(1) != right.GetLength(0))
            return FormulaValue.Error(ExcelError.Value);

        int rows = left.GetLength(0);
        int inner = left.GetLength(1);
        int columns = right.GetLength(1);
        var values = new CellValue[rows * columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                double sum = 0;
                for (int k = 0; k < inner; k++)
                    sum += left[r, k] * right[k, c];
                values[(r * columns) + c] = CellValue.Number(sum);
            }
        }

        return FormulaValue.Array(new ArrayValue(rows, columns, values));
    }

    private static FormulaValue Inverse(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadMatrix(context, args[0], out double[,] matrix, out FormulaValue refused))
            return refused;
        if (matrix.GetLength(0) != matrix.GetLength(1))
            return FormulaValue.Error(ExcelError.Value);
        if (!Matrix.TryInvert(matrix, out double[,] inverse))
            return FormulaValue.Error(ExcelError.Number);

        int size = matrix.GetLength(0);
        var values = new CellValue[size * size];
        for (int r = 0; r < size; r++)
        {
            for (int c = 0; c < size; c++)
            {
                if (!double.IsFinite(inverse[r, c]))
                    return FormulaValue.Error(ExcelError.Number);
                values[(r * size) + c] = CellValue.Number(inverse[r, c]);
            }
        }

        return FormulaValue.Array(new ArrayValue(size, size, values));
    }

    private static FormulaValue Determinant(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadMatrix(context, args[0], out double[,] matrix, out FormulaValue refused))
            return refused;
        if (matrix.GetLength(0) != matrix.GetLength(1))
            return FormulaValue.Error(ExcelError.Value);

        return FormulaValue.Number(Matrix.Determinant(matrix));
    }

    /// <summary><c>MUNIT(size)</c>: ones from the top left to the bottom right corner and zeros elsewhere.</summary>
    private static FormulaValue Unit(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryInteger(context, args[0], out int size, out CellValue error, tooLarge: ExcelError.Value))
            return FormulaValue.Scalar(error);
        if (size < 1 || (long)size * size > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Value);

        var values = new CellValue[size * size];
        Array.Fill(values, CellValue.Number(0));
        for (int i = 0; i < size; i++)
            values[(i * size) + i] = CellValue.Number(1);
        return FormulaValue.Array(new ArrayValue(size, size, values));
    }

    /// <summary>The argument as a dense numeric matrix, or what is wrong with its first cell that is no number.</summary>
    private static bool TryReadMatrix(
        EvalContext context, in FormulaValue value, out double[,] matrix, out FormulaValue refused)
    {
        matrix = new double[0, 0];
        refused = FormulaValue.Error(ExcelError.Value);
        if (!Operators.TryGetArray(value, context, out ArrayValue array))
            return false;

        matrix = new double[array.Rows, array.Columns];
        for (int r = 0; r < array.Rows; r++)
        {
            for (int c = 0; c < array.Columns; c++)
            {
                CellValue cell = array[r, c];
                if (cell.IsError)
                    refused = FormulaValue.Scalar(cell);
                if (cell.Kind is not (CellValueKind.Number or CellValueKind.DateTime or CellValueKind.TimeSpan))
                    return false;

                matrix[r, c] = cell.ToSerialNumber(context.DateSystem);
            }
        }

        return true;
    }
}
