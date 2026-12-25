namespace Cellwright.Formulas.Functions;

/// <summary>
/// Student's t distribution and the confidence intervals built on it.
/// </summary>
/// <remarks>
/// The t family is unusual in having three cumulative forms — left tail, right tail and both
/// tails at once — because a t test is nearly always asking about a tail rather than about the
/// distribution itself. All three come off the same incomplete beta.
/// </remarks>
internal static class StudentFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("T.DIST", 3, 3, Student);
        builder.Add("T.DIST.RT", 2, 2, (c, a) => Tails(c, a, doubled: false));
        builder.Add("T.DIST.2T", 2, 2, (c, a) => Tails(c, a, doubled: true));
        builder.Add("TDIST", 3, 3, LegacyStudent);
        builder.Add("T.INV", 2, 2, StudentInverse);
        builder.Add("T.INV.2T", 2, 2, TwoTailedInverse);
        builder.Add("TINV", 2, 2, TwoTailedInverse);
        builder.Add("CONFIDENCE", 3, 3, (c, a) => Confidence(c, a, student: false));
        builder.Add("CONFIDENCE.NORM", 3, 3, (c, a) => Confidence(c, a, student: false));
        builder.Add("CONFIDENCE.T", 3, 3, (c, a) => Confidence(c, a, student: true));
    }

    /// <summary>The most degrees of freedom any distribution of a test statistic is worked out for.</summary>
    internal const double MostFreedom = 1e10;

    /// <summary>
    /// The share of a t distribution lying above <paramref name="t"/>. The degrees of freedom need
    /// not be whole: a t test between samples of unlike variance arrives at others.
    /// </summary>
    public static double Above(double t, double freedom)
    {
        double half = Around(t, freedom).Upper / 2;
        return t >= 0 ? half : 1 - half;
    }

    /// <summary>
    /// The distribution of the square, whose upper tail is both tails of the t at once. The gap is
    /// formed from <c>t² − 1</c>, which is where the middle lies.
    /// </summary>
    private static Tail Around(double t, double freedom)
    {
        double square = t * t;
        double all = freedom + square;
        return Tail.Beta(
            0.5, freedom / 2, square / all, freedom / all, freedom / 2 * (Math.FusedMultiplyAdd(t, t, -1) / all));
    }

    /// <summary>
    /// The height of the curve, taken from its height at one. There the square stands in the very
    /// middle, so nothing is lost however many degrees there are.
    /// </summary>
    private static double Density(double t, double freedom)
    {
        double all = freedom + 1;
        double one = Tail.BetaHeight(0.5, freedom / 2, 1 / all, freedom / all, gap: 0, divisor: 1);
        return one * Math.Exp(-all / 2 * SpecialFunctions.LogOnePlus(Math.FusedMultiplyAdd(t, t, -1) / all));
    }

    private static FormulaValue Student(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double t, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double freedom, out error) ||
            !Args.TryBoolean(context, args[2], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        freedom = Math.Truncate(freedom);
        if (!cumulative && freedom < 1)
            return FormulaValue.Error(ExcelError.DivisionByZero);
        if (freedom < 1 || (cumulative && freedom > MostFreedom) || double.IsInfinity(t * t))
            return FormulaValue.Error(ExcelError.Number);

        return DistributionFunctions.Finite(cumulative ? Above(-t, freedom) : Density(t, freedom));
    }

    /// <summary>The right tail, or both tails together, in which case the point must not be negative.</summary>
    private static FormulaValue Tails(EvalContext context, ReadOnlySpan<FormulaValue> args, bool doubled)
    {
        if (!Args.TryNumber(context, args[0], out double t, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double freedom, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return doubled && t < 0 ? FormulaValue.Error(ExcelError.Number) : Tails(t, freedom, doubled);
    }

    private static FormulaValue Tails(double t, double freedom, bool doubled)
    {
        freedom = Math.Truncate(freedom);
        if (freedom is < 1 or > MostFreedom || double.IsInfinity(t * t))
            return FormulaValue.Error(ExcelError.Number);

        return DistributionFunctions.Finite(doubled ? 2 * Above(t, freedom) : Above(t, freedom));
    }

    /// <summary>
    /// <c>TDIST(x, df, tails)</c>, which predates the split into named forms and takes the
    /// number of tails as an argument. It has never accepted a negative point.
    /// </summary>
    private static FormulaValue LegacyStudent(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double t, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double freedom, out error) ||
            !Args.TryInteger(context, args[2], out int tails, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return t < 0 || tails is not (1 or 2)
            ? FormulaValue.Error(ExcelError.Number)
            : Tails(t, freedom, doubled: tails == 2);
    }

    private static FormulaValue StudentInverse(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double probability, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double freedom, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return Quantile(probability, freedom);
    }

    /// <summary>
    /// <c>T.INV.2T(p, df)</c>: the point beyond which, in either direction, a share <c>p</c> of the
    /// distribution lies. A share above one has no such point, and Excel goes on to a negative one.
    /// </summary>
    private static FormulaValue TwoTailedInverse(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double probability, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double freedom, out error))
        {
            return FormulaValue.Scalar(error);
        }

        FormulaValue below = Quantile(probability / 2, freedom);
        return below.IsError ? below : FormulaValue.Number(-below.AsScalar.GetNumber());
    }

    /// <summary>
    /// The point below which a given share lies. A zero share asks for an infinite point, which
    /// with one degree of freedom, where the point is a cotangent, is a division by zero.
    /// </summary>
    private static FormulaValue Quantile(double share, double freedom)
    {
        freedom = Math.Truncate(freedom);
        if (share == 0 && freedom == 1)
            return FormulaValue.Error(ExcelError.DivisionByZero);
        if (freedom is < 1 or > MostFreedom || share is <= 0 or >= 1)
            return FormulaValue.Error(ExcelError.Number);

        return DistributionFunctions.Finite(Point(share, freedom));
    }

    private static double Point(double share, double freedom)
    {
        if (share == 0.5)
            return 0;

        // With one degree of freedom the point goes on past what its square leaves room for.
        double tail = Math.Min(share, 1 - share);
        double point = freedom == 1
            ? tail < 0.25 ? 1 / Math.Tan(Math.PI * tail) : Math.Tan(Math.PI * (0.5 - tail))
            : Math.Sqrt(freedom * Tail.BetaOdds(0.5, freedom / 2, 2 * tail, isUpper: true));
        return share < 0.5 ? -point : point;
    }

    /// <summary>
    /// Half the width of a confidence interval about a mean. The normal form assumes the spread
    /// of the population is known; the t form allows for its having been estimated from the
    /// sample, which is why it needs one fewer degree of freedom than there are observations.
    /// </summary>
    private static FormulaValue Confidence(EvalContext context, ReadOnlySpan<FormulaValue> args, bool student)
    {
        if (!Args.TryNumber(context, args[0], out double alpha, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double deviation, out error) ||
            !Args.TryNumber(context, args[2], out double size, out error))
        {
            return FormulaValue.Scalar(error);
        }

        size = Math.Floor(size);
        if (alpha is <= 0 or >= 1 || deviation <= 0 || size < 1)
            return FormulaValue.Error(ExcelError.Number);
        if (!student)
            return DistributionFunctions.Finite(SpecialFunctions.NormalQuantile(1 - (alpha / 2)) * deviation / Math.Sqrt(size));
        if (size < 2)
            return FormulaValue.Error(ExcelError.DivisionByZero);
        if (size - 1 > MostFreedom)
            return FormulaValue.Error(ExcelError.Number);

        return DistributionFunctions.Finite(-Point(alpha / 2, size - 1) * deviation / Math.Sqrt(size));
    }
}
