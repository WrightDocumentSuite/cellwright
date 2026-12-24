namespace Cellwright.Formulas.Functions;

/// <summary>
/// The fits that answer with values rather than coefficients — <c>TREND</c> and <c>GROWTH</c> —
/// and <c>LOGEST</c>, the exponential twin of LINEST. All three ride the LINEST machinery;
/// the exponential pair only takes the logarithm on the way in and undoes it on the way out.
/// </summary>
internal static class TrendFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("TREND", 1, 4, (c, a) => Predict(c, a, exponential: false), wantsRawReferences: true);
        builder.Add("GROWTH", 1, 4, (c, a) => Predict(c, a, exponential: true), wantsRawReferences: true);
        builder.Add("LOGEST", 1, 4, Logest, wantsRawReferences: true);
    }

    private static FormulaValue Predict(EvalContext context, ReadOnlySpan<FormulaValue> args, bool exponential)
    {
        if (!Operators.TryGetArray(args[0], context, out ArrayValue observed))
            return FormulaValue.Error(ExcelError.Value);
        if (!RegressionFunctions.TryReadDesign(context, args, observed, out RegressionDesign design, out CellValue rejected))
            return FormulaValue.Scalar(rejected);

        bool intercept = true;
        if (args.Length > 3 && !args[3].IsOmitted && !Args.TryBoolean(context, args[3], out intercept, out CellValue error))
            return FormulaValue.Scalar(error);

        if (exponential && !TryLogarithms(design.Y))
            return FormulaValue.Error(ExcelError.Number);
        if (!TryReadTargets(context, args, design, out double[,] targets, out int rows, out int columns, out CellValue refused))
            return FormulaValue.Scalar(refused);

        int variables = design.X.GetLength(1);
        double[] coefficients = RegressionFunctions.Solve(design.Y, design.X, intercept, out _, out _);
        var cells = new CellValue[rows * columns];
        for (int i = 0; i < cells.Length; i++)
        {
            double predicted = 0;
            for (int a = 0; a < coefficients.Length; a++)
                predicted += coefficients[a] * RegressionFunctions.Term(targets, i, a, variables);
            if (exponential)
                predicted = Math.Exp(predicted);
            cells[i] = double.IsNaN(predicted) || double.IsInfinity(predicted)
                ? CellValue.Error(ExcelError.Number)
                : CellValue.Number(predicted);
        }

        return FormulaValue.Array(new ArrayValue(rows, columns, cells));
    }

    /// <summary>
    /// <c>LOGEST</c> — LINEST on the logarithms, with the first row exponentiated so that the
    /// answer reads <c>y = b·m₁ˣ</c>. The statistics rows describe the logarithmic fit, which
    /// is what Excel reports too.
    /// </summary>
    private static FormulaValue Logest(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Operators.TryGetArray(args[0], context, out ArrayValue observed))
            return FormulaValue.Error(ExcelError.Value);
        if (!RegressionFunctions.TryReadDesign(context, args, observed, out RegressionDesign design, out CellValue rejected))
            return FormulaValue.Scalar(rejected);

        bool intercept = true;
        if (args.Length > 2 && !args[2].IsOmitted && !Args.TryBoolean(context, args[2], out intercept, out CellValue error))
            return FormulaValue.Scalar(error);
        bool statistics = false;
        if (args.Length > 3 && !Args.TryBoolean(context, args[3], out statistics, out CellValue failure))
            return FormulaValue.Scalar(failure);

        if (!TryLogarithms(design.Y))
            return FormulaValue.Error(ExcelError.Number);

        // The linear fit of the logarithms is the one LINEST makes, then the top row is brought
        // back from the log scale.
        ArrayValue block = RegressionFunctions.Fit(design.Y, design.X, intercept, statistics);
        var cells = (CellValue[])block.Values.Clone();
        for (int j = 0; j < block.Columns; j++)
        {
            if (cells[j].Kind == CellValueKind.Number)
                cells[j] = CellValue.Number(Math.Exp(cells[j].GetNumber()));
        }

        return FormulaValue.Array(new ArrayValue(block.Rows, block.Columns, cells));
    }

    private static bool TryLogarithms(double[] y)
    {
        for (int i = 0; i < y.Length; i++)
        {
            if (y[i] <= 0)
                return false;
            y[i] = Math.Log(y[i]);
        }

        return true;
    }

    /// <summary>
    /// The points to predict at: the third argument when given, the fit's own points otherwise.
    /// The answer has the shape of the observations or, for a single variable, that of the points.
    /// Those of several variables are written the way the fit has them, a column for each or a row.
    /// </summary>
    private static bool TryReadTargets(
        EvalContext context, ReadOnlySpan<FormulaValue> args, in RegressionDesign design,
        out double[,] targets, out int rows, out int columns, out CellValue refused)
    {
        targets = design.X;
        rows = design.Rows;
        columns = design.Columns;
        refused = CellValue.Error(ExcelError.Reference);
        if (!Args.IsGiven(args, 2))
            return true;

        if (!Operators.TryGetArray(args[2], context, out ArrayValue wanted))
            return false;

        int variables = design.X.GetLength(1);
        if (variables == 1)
            (rows, columns) = (wanted.FullRows, wanted.FullColumns);
        else if ((design.IsRow ? wanted.FullRows : wanted.FullColumns) != variables)
            return false;
        else if (design.IsRow)
            columns = wanted.FullColumns;
        else
            rows = wanted.FullRows;

        refused = CellValue.Error(ExcelError.Value);
        return !wanted.IsCut &&
            RegressionFunctions.TryReadPoints(context, wanted, rows * columns, variables, across: design.IsRow, out targets);
    }
}
