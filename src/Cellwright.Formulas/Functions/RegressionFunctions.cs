namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>LINEST</c>: the straight line, or plane, that comes closest to a set of observations.
/// </summary>
/// <remarks>
/// A variable that says nothing the others do not say already is left out of the fit and
/// reported with a coefficient of zero, as Excel does. That also takes care of fewer
/// observations than there are terms to find. Which one goes follows from the order they are
/// taken in, and that was worked out from Excel's answers, as was how close to nothing it has
/// to come: a variable stays with two millionths of its own and goes with a fifth of one.
/// </remarks>
internal static class RegressionFunctions
{
    /// <summary>The part of a variable that has to be its own for it to be in the fit.</summary>
    private const double Negligible = 1e-6;

    /// <summary>How close two variables have to be to have the same left of them.</summary>
    private const double Alike = 1e-9;

    /// <summary>A change this small beside the values is what rounding leaves of a constant.</summary>
    private const double Rounding = 1e-14;

    public static void Register(FunctionRegistryBuilder builder) =>
        builder.Add("LINEST", 1, 4, Linest, wantsRawReferences: true);

    private static FormulaValue Linest(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Operators.TryGetArray(args[0], context, out ArrayValue observed))
            return FormulaValue.Error(ExcelError.Value);

        if (!TryReadDesign(context, args, observed, out RegressionDesign design, out CellValue rejected))
            return FormulaValue.Scalar(rejected);

        bool intercept = true;
        if (args.Length > 2 && !args[2].IsOmitted &&
            !Args.TryBoolean(context, args[2], out intercept, out CellValue error))
        {
            return FormulaValue.Scalar(error);
        }

        bool statistics = false;
        if (args.Length > 3 && !Args.TryBoolean(context, args[3], out statistics, out CellValue failure))
        {
            return FormulaValue.Scalar(failure);
        }

        return FormulaValue.Array(Fit(design.Y, design.X, intercept, statistics));
    }

    /// <summary>
    /// Reads the observations and the columns that explain them. The pair may be written either
    /// way up — a column of observations beside columns of variables, or a row beside rows — and
    /// which it is follows from the shape of the observations. In several rows and columns they
    /// go with one variable of the same shape. Shared with TREND and GROWTH, whose designs read
    /// the same way.
    /// </summary>
    internal static bool TryReadDesign(
        EvalContext context, ReadOnlySpan<FormulaValue> args, ArrayValue observed,
        out RegressionDesign design, out CellValue rejected)
    {
        rejected = CellValue.Error(ExcelError.Reference);
        int n = observed.Count;
        var y = new double[n];
        double[,] x = new double[0, 0];
        design = new RegressionDesign(y, x, observed.Rows, observed.Columns);
        for (int i = 0; i < n; i++)
        {
            if (!Numeric(observed.Values[i], context, out y[i]))
            {
                rejected = CellValue.Error(ExcelError.Value);
                return false;
            }
        }

        if (n == 0)
            return false;

        // Left out, the variable is simply the position of each observation, which is what makes
        // LINEST(y) a trend over time.
        if (!Args.IsGiven(args, 1))
        {
            x = new double[n, 1];
            for (int i = 0; i < n; i++)
                x[i, 0] = i + 1;
            design = design with { X = x };
            return true;
        }

        if (!Operators.TryGetArray(args[1], context, out ArrayValue explanatory))
            return false;

        bool fits = design.IsRow ? explanatory.FullColumns == n
            : design.IsColumn ? explanatory.FullRows == n
            : explanatory.FullRows == design.Rows && explanatory.FullColumns == design.Columns;
        if (!fits)
            return false;

        int variables = design.IsRow ? explanatory.FullRows : design.IsColumn ? explanatory.FullColumns : 1;
        if (explanatory.IsCut || !TryReadPoints(context, explanatory, n, variables, across: design.IsRow, out x))
        {
            rejected = CellValue.Error(ExcelError.Value);
            return false;
        }

        design = design with { X = x };
        return true;
    }

    /// <summary>
    /// Reads the values of the variables at a number of points: one variable from an array of any
    /// shape, several from the columns of an array or, going across, from its rows.
    /// </summary>
    /// <returns>False when one of the elements is no number.</returns>
    internal static bool TryReadPoints(
        EvalContext context, ArrayValue array, int points, int variables, bool across, out double[,] x)
    {
        x = new double[points, variables];
        for (int i = 0; i < points; i++)
        {
            for (int j = 0; j < variables; j++)
            {
                CellValue cell = variables == 1 ? array.Values[i] : across ? array[j, i] : array[i, j];
                if (!Numeric(cell, context, out x[i, j]))
                    return false;
            }
        }

        return true;
    }

    private static bool Numeric(in CellValue value, EvalContext context, out double number) =>
        Aggregates.TryNumeric(value, fromRange: true, context, out number, out _);

    /// <summary>The answer of <c>LINEST</c>, which <c>LOGEST</c> asks for as well.</summary>
    internal static ArrayValue Fit(double[] y, double[,] x, bool intercept, bool statistics)
    {
        double[] coefficients = Solve(y, x, intercept, out double[,] inverse, out int terms);
        return statistics
            ? WithStatistics(y, x, coefficients, inverse, intercept, terms)
            : Coefficients(coefficients, x.GetLength(1), intercept);
    }

    /// <summary>
    /// Solves the least-squares fit. The coefficients arrive in term order — the variables first,
    /// then the constant when asked for one — with a zero for each variable that was left out,
    /// and so do the rows and columns of the inverse.
    /// </summary>
    /// <param name="y">The observations.</param>
    /// <param name="x">The variables, one per column.</param>
    /// <param name="intercept">Whether there is a constant to be found as well.</param>
    /// <param name="inverse">The inverse of the cross-product matrix.</param>
    /// <param name="found">How many terms were found and not left out.</param>
    internal static double[] Solve(double[] y, double[,] x, bool intercept, out double[,] inverse, out int found)
    {
        int variables = x.GetLength(1);
        int terms = variables + (intercept ? 1 : 0);
        var coefficients = new double[terms];
        inverse = new double[terms, terms];

        (List<int> taken, List<Direction> directions, double[,] shares) = Decompose(x, terms);
        found = taken.Count;

        // How far the observations go in each direction, whatever is left of them going to the next.
        double[] rest = [.. y];
        var moments = new double[found];
        for (int k = 0; k < found; k++)
            moments[k] = directions[k].TakeOutOf(rest);

        // From the last direction back, what a term adds and the row it has in the inverse of the
        // triangle are found the same way.
        var solved = new double[found, found];
        for (int a = found - 1; a >= 0; a--)
        {
            double sum = moments[a];
            for (int b = a + 1; b < found; b++)
                sum -= shares[a, taken[b]] * coefficients[taken[b]];
            coefficients[taken[a]] = sum;

            for (int k = a; k < found; k++)
            {
                double part = k == a ? 1 : 0;
                for (int b = a + 1; b <= k; b++)
                    part -= shares[a, taken[b]] * solved[b, k];
                solved[a, k] = part;
            }
        }

        for (int a = 0; a < found; a++)
        {
            for (int b = 0; b < found; b++)
            {
                for (int k = Math.Max(a, b); k < found; k++)
                    inverse[taken[a], taken[b]] += solved[a, k] * solved[b, k] / directions[k].Square;
            }
        }

        return coefficients;
    }

    /// <summary>
    /// Splits the terms into directions at right angles to each other. The constant is taken
    /// first, and then each time the variable that has most left once the directions before it are
    /// out of it, the later one of two that have the same.
    /// </summary>
    /// <returns>
    /// The terms in the order they were taken, their directions, and for each direction how often
    /// it is in every term.
    /// </returns>
    private static (List<int> Taken, List<Direction> Directions, double[,] Shares) Decompose(double[,] x, int terms)
    {
        int n = x.GetLength(0);
        int variables = x.GetLength(1);
        var taken = new List<int>();
        var directions = new List<Direction>();
        var shares = new double[terms, terms];
        var columns = new double[]?[terms];
        for (int term = 0; term < terms; term++)
        {
            var column = new double[n];
            for (int i = 0; i < n; i++)
                column[i] = Term(x, i, term, variables);
            columns[term] = column;
        }

        double[] whole = [.. columns.Select(static column => Length(column!))];
        if (terms > variables)
        {
            Take(variables);

            // What counts is how a variable changes, not how large it is.
            for (int j = 0; j < variables; j++)
            {
                double change = Length(columns[j]!);
                whole[j] = change <= whole[j] * Rounding ? double.PositiveInfinity : change;
            }
        }

        while (true)
        {
            int next = -1;
            double most = 0;
            for (int j = variables - 1; j >= 0; j--)
            {
                double left = columns[j] is { } column ? Length(column) : 0;
                if (left > whole[j] * Negligible && left > most * (1 + Alike))
                    (next, most) = (j, left);
            }

            if (next < 0)
                return (taken, directions, shares);
            Take(next);
        }

        void Take(int term)
        {
            // Again, since taking out the directions one by one leaves some of them behind.
            double[] left = columns[term]!;
            int place = taken.Count;
            for (int k = 0; k < place; k++)
                shares[k, term] += directions[k].TakeOutOf(left);

            var direction = new Direction(left, Square(left));
            shares[place, term] = 1;
            columns[term] = null;
            taken.Add(term);
            directions.Add(direction);
            for (int j = 0; j < variables; j++)
            {
                if (columns[j] is { } column)
                    shares[place, j] = direction.TakeOutOf(column);
            }
        }
    }

    private static double Length(double[] column) => Math.Sqrt(Square(column));

    private static double Square(double[] column)
    {
        double sum = 0;
        foreach (double value in column)
            sum += value * value;
        return sum;
    }

    /// <summary>One term of the fit at one observation; the last term is the constant.</summary>
    internal static double Term(double[,] x, int row, int term, int variables) =>
        term < variables ? x[row, term] : 1;

    /// <summary>
    /// The coefficients as Excel lays them out: the variables in reverse, then the constant.
    /// A fit told to pass through the origin still reports the constant, as a zero.
    /// </summary>
    private static ArrayValue Coefficients(double[] coefficients, int variables, bool intercept)
    {
        var cells = new CellValue[variables + 1];
        for (int j = 0; j < variables; j++)
            cells[j] = CellValue.Number(coefficients[variables - 1 - j]);

        cells[variables] = CellValue.Number(intercept ? coefficients[variables] : 0);
        return new ArrayValue(1, variables + 1, cells);
    }

    /// <summary>
    /// The five-row block: the coefficients, the uncertainty in each, then how much of the
    /// variation the fit accounts for and how confident that makes it. Cells the shape leaves
    /// over are <c>#N/A</c>, which is how Excel fills them too.
    /// </summary>
    private static ArrayValue WithStatistics(
        double[] y, double[,] x, double[] coefficients, double[,] inverse, bool intercept, int terms)
    {
        int variables = x.GetLength(1);
        int columns = variables + 1;
        (double residual, double total) = Spread(y, x, coefficients, intercept);
        int freedom = y.Length - terms;
        int explaining = terms - (intercept ? 1 : 0);
        double regression = total - residual;

        // A fit that goes through every point it was given leaves nothing uncertain.
        double deviation = freedom > 0 ? Math.Sqrt(residual / freedom) : 0;

        var cells = new CellValue[5 * columns];
        Array.Fill(cells, CellValue.Error(ExcelError.NotAvailable));
        for (int j = 0; j <= variables; j++)
        {
            // The variables are listed in reverse and the constant last, so the column a term
            // lands in is not the term's own position.
            bool constant = j == variables;
            int term = constant ? variables : variables - 1 - j;
            cells[j] = CellValue.Number(constant && !intercept ? 0 : coefficients[term]);
            cells[columns + j] = constant && !intercept
                ? CellValue.Error(ExcelError.NotAvailable)
                : Statistic(deviation * Math.Sqrt(inverse[term, term]));
        }

        cells[(2 * columns) + 0] = Statistic(total == 0 ? 1 : regression / total);
        cells[(2 * columns) + 1] = Statistic(deviation);
        cells[(3 * columns) + 0] = Statistic(
            residual == 0 || freedom == 0 ? double.NaN : regression / explaining / (residual / freedom));
        cells[(3 * columns) + 1] = CellValue.Number(freedom);
        cells[(4 * columns) + 0] = CellValue.Number(regression);
        cells[(4 * columns) + 1] = CellValue.Number(residual);
        return new ArrayValue(5, columns, cells);
    }

    /// <summary>
    /// What the fit failed to account for, and what there was to account for in the first place.
    /// A fit through the origin measures the second against zero rather than against the mean.
    /// </summary>
    private static (double Residual, double Total) Spread(
        double[] y, double[,] x, double[] coefficients, bool intercept)
    {
        int variables = x.GetLength(1);
        double mean = 0;
        if (intercept)
        {
            foreach (double value in y)
                mean += value;
            mean /= y.Length;
        }

        double residual = 0;
        double total = 0;
        for (int i = 0; i < y.Length; i++)
        {
            double predicted = 0;
            for (int a = 0; a < coefficients.Length; a++)
                predicted += coefficients[a] * Term(x, i, a, variables);

            residual += (y[i] - predicted) * (y[i] - predicted);
            total += (y[i] - mean) * (y[i] - mean);
        }

        return (residual, total);
    }

    private static CellValue Statistic(double value) =>
        double.IsNaN(value) || double.IsInfinity(value)
            ? CellValue.Error(ExcelError.Number)
            : CellValue.Number(value);

    /// <summary>
    /// One of the directions at right angles the terms were split into. It keeps the length it
    /// came with: made one long, the constant would no longer take out the exact mean.
    /// </summary>
    /// <param name="Values">How far it goes at each observation.</param>
    /// <param name="Square">The square of its length.</param>
    private readonly record struct Direction(double[] Values, double Square)
    {
        /// <summary>Takes this direction out of a column, and tells how often it was in there.</summary>
        public double TakeOutOf(double[] column)
        {
            double product = 0;
            for (int i = 0; i < column.Length; i++)
                product += column[i] * Values[i];

            double times = product / Square;
            for (int i = 0; i < column.Length; i++)
                column[i] -= times * Values[i];
            return times;
        }
    }
}

/// <summary>What a fit is made from.</summary>
/// <param name="Y">The observations, row by row.</param>
/// <param name="X">The variables, one per column.</param>
/// <param name="Rows">How many rows the observations were written in.</param>
/// <param name="Columns">How many columns they were written in.</param>
internal readonly record struct RegressionDesign(double[] Y, double[,] X, int Rows, int Columns)
{
    /// <summary>Whether the observations are a single row, and each variable is one too.</summary>
    public bool IsRow => Rows == 1 && Columns > 1;

    /// <summary>Whether the observations are a single column, or just one.</summary>
    public bool IsColumn => Columns == 1;
}
