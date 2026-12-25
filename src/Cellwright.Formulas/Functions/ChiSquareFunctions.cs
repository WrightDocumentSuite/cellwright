namespace Cellwright.Formulas.Functions;

/// <summary>
/// The two distributions of a test statistic: chi-squared, and the F of a ratio of variances.
/// </summary>
/// <remarks>
/// Both are nearly always read from the right, because a test asks how unlikely a statistic at
/// least this large would be. Excel's older names give the right tail and its newer ones the
/// left, which is a trap worth naming: <c>CHIDIST</c> and <c>CHISQ.DIST</c> are not the same
/// function.
/// </remarks>
internal static class ChiSquareFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("CHISQ.DIST", 3, 3, ChiSquare);
        builder.Add("CHISQ.DIST.RT", 2, 2, ChiSquareRight);
        builder.Add("CHIDIST", 2, 2, ChiSquareRight);
        builder.Add("CHISQ.INV", 2, 2, (c, a) => ChiSquareInverse(c, a, fromRight: false));
        builder.Add("CHISQ.INV.RT", 2, 2, (c, a) => ChiSquareInverse(c, a, fromRight: true));
        builder.Add("CHIINV", 2, 2, (c, a) => ChiSquareInverse(c, a, fromRight: true));

        builder.Add("F.DIST", 4, 4, FisherDistribution);
        builder.Add("F.DIST.RT", 3, 3, FisherRight);
        builder.Add("FDIST", 3, 3, FisherRight);
        builder.Add("F.INV", 3, 3, (c, a) => FisherInverse(c, a, fromRight: false));
        builder.Add("F.INV.RT", 3, 3, (c, a) => FisherInverse(c, a, fromRight: true));
        builder.Add("FINV", 3, 3, (c, a) => FisherInverse(c, a, fromRight: true));
    }

    private static FormulaValue ChiSquare(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double freedom, out error) ||
            !Args.TryBoolean(context, args[2], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        freedom = Math.Truncate(freedom);
        if (x < 0 || freedom is < 1 or > StudentFunctions.MostFreedom)
            return FormulaValue.Error(ExcelError.Number);
        if (cumulative)
            return DistributionFunctions.Finite(Tail.Gamma(freedom / 2, x / 2).Lower);
        if (x == 0)
            return freedom < 2 ? FormulaValue.Error(ExcelError.Number) : FormulaValue.Number(freedom == 2 ? 0.5 : 0);

        return DistributionFunctions.Finite(Tail.GammaHeight(freedom / 2, x / 2, x));
    }

    private static FormulaValue ChiSquareRight(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double freedom, out error))
        {
            return FormulaValue.Scalar(error);
        }

        freedom = Math.Truncate(freedom);
        if (x < 0 || freedom is < 1 or > StudentFunctions.MostFreedom)
            return FormulaValue.Error(ExcelError.Number);

        return DistributionFunctions.Finite(Tail.Gamma(freedom / 2, x / 2).Upper);
    }

    private static FormulaValue ChiSquareInverse(EvalContext context, ReadOnlySpan<FormulaValue> args, bool fromRight)
    {
        if (!Args.TryNumber(context, args[0], out double probability, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double freedom, out error))
        {
            return FormulaValue.Scalar(error);
        }

        freedom = Math.Truncate(freedom);
        if (freedom < 1 || (!fromRight && freedom > StudentFunctions.MostFreedom))
            return FormulaValue.Error(ExcelError.Number);

        return IsAtEnd(probability, fromRight, out FormulaValue end)
            ? end
            : DistributionFunctions.Finite(2 * Tail.GammaPoint(freedom / 2, probability, fromRight));
    }

    /// <summary>
    /// The shares with no point to look for: nothing lies below zero, and nothing above infinity.
    /// </summary>
    private static bool IsAtEnd(double probability, bool fromRight, out FormulaValue end)
    {
        end = probability == (fromRight ? 1 : 0) ? FormulaValue.Number(0) : FormulaValue.Error(ExcelError.Number);
        return probability is <= 0 or >= 1;
    }

    /// <summary>The lesser of the two shares of an F distribution that <paramref name="x"/> parts.</summary>
    public static double LesserTail(double x, double first, double second)
    {
        Tail tail = Fisher(x, first, second);
        return Math.Min(tail.Lower, tail.Upper);
    }

    /// <summary>
    /// The F distribution at <paramref name="x"/>. The gap is formed from <c>x − 1</c>, which is
    /// where the middle lies.
    /// </summary>
    private static Tail Fisher(double x, double first, double second)
    {
        double all = (first * x) + second;
        return Tail.Beta(first / 2, second / 2, first * x / all, second / all, (x - 1) / all * first * (second / 2));
    }

    private static FormulaValue FisherDistribution(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryRatio(context, args, out double x, out double first, out double second, out CellValue error))
            return FormulaValue.Scalar(error);
        if (!Args.TryBoolean(context, args[3], out bool cumulative, out error))
            return FormulaValue.Scalar(error);

        if (cumulative)
        {
            return double.IsInfinity(first * x)
                ? FormulaValue.Error(ExcelError.DivisionByZero)
                : DistributionFunctions.Finite(Fisher(x, first, second).Lower);
        }

        if (x == 0)
            return first < 2 ? FormulaValue.Error(ExcelError.Number) : FormulaValue.Number(first == 2 ? 1 : 0);
        if (double.IsInfinity(first * x))
            return FormulaValue.Error(ExcelError.Number);

        double all = (first * x) + second;
        return DistributionFunctions.Finite(Tail.BetaHeight(
            first / 2, second / 2, first * x / all, second / all, (x - 1) / all * first * (second / 2), x));
    }

    private static FormulaValue FisherRight(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryRatio(context, args, out double x, out double first, out double second, out CellValue error))
            return FormulaValue.Scalar(error);

        return double.IsInfinity(first * x)
            ? FormulaValue.Error(ExcelError.DivisionByZero)
            : DistributionFunctions.Finite(Fisher(x, first, second).Upper);
    }

    private static FormulaValue FisherInverse(EvalContext context, ReadOnlySpan<FormulaValue> args, bool fromRight)
    {
        if (!Args.TryNumber(context, args[0], out double probability, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double first, out error) ||
            !Args.TryNumber(context, args[2], out double second, out error))
        {
            return FormulaValue.Scalar(error);
        }

        first = Math.Truncate(first);
        second = Math.Truncate(second);
        if (first is < 1 or > StudentFunctions.MostFreedom || second is < 1 or > StudentFunctions.MostFreedom)
            return FormulaValue.Error(ExcelError.Number);

        return IsAtEnd(probability, fromRight, out FormulaValue end)
            ? end
            : DistributionFunctions.Finite(Tail.BetaOdds(first / 2, second / 2, probability, fromRight) * (second / first));
    }

    /// <summary>Reads the point and the two degrees of freedom an F distribution is written with.</summary>
    private static bool TryRatio(
        EvalContext context, ReadOnlySpan<FormulaValue> args,
        out double x, out double first, out double second, out CellValue error)
    {
        first = 0;
        second = 0;
        if (!Args.TryNumber(context, args[0], out x, out error) ||
            !Args.TryNumber(context, args[1], out first, out error) ||
            !Args.TryNumber(context, args[2], out second, out error))
        {
            return false;
        }

        first = Math.Truncate(first);
        second = Math.Truncate(second);
        if (x < 0 || first is < 1 or > StudentFunctions.MostFreedom || second is < 1 or > StudentFunctions.MostFreedom)
        {
            error = CellValue.Error(ExcelError.Number);
            return false;
        }

        return true;
    }
}
