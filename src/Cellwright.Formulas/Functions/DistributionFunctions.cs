namespace Cellwright.Formulas.Functions;

/// <summary>
/// The continuous distributions: normal, log-normal, Student's t, chi-squared, F, beta, gamma,
/// exponential and Weibull.
/// </summary>
/// <remarks>
/// Each is a thin reading of <see cref="SpecialFunctions"/>. Excel renamed this whole catalog
/// in 2010 — <c>NORMDIST</c> became <c>NORM.DIST</c> and so on — but kept the old names working,
/// and files thirty years old are full of them, so both spellings are registered against the
/// same implementation. Where an argument leaves a distribution undefined the answer is
/// <c>#NUM!</c>, as it is in Excel.
/// </remarks>
internal static class DistributionFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("NORM.DIST", 4, 4, Normal);
        builder.Add("NORMDIST", 4, 4, Normal);
        builder.Add("NORM.INV", 3, 3, NormalInverse);
        builder.Add("NORMINV", 3, 3, NormalInverse);
        builder.Add("NORM.S.DIST", 1, 2, StandardNormal);
        builder.Add("NORMSDIST", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.NormalBelow));
        builder.Add("NORM.S.INV", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.NormalQuantile));
        builder.Add("NORMSINV", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.NormalQuantile));
        builder.Add("PHI", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.NormalDensity));
        builder.Add("GAUSS", 1, 1, (c, a) => Args.Map(c, a[0], static z => SpecialFunctions.Erf(z / Math.Sqrt(2)) / 2));
        builder.Add("STANDARDIZE", 3, 3, Standardize);

        builder.Add("LOGNORM.DIST", 4, 4, LogNormal);
        builder.Add("LOGNORMDIST", 3, 3, (c, a) => LogNormalBelow(c, a));
        builder.Add("LOGNORM.INV", 3, 3, LogNormalInverse);
        builder.Add("LOGINV", 3, 3, LogNormalInverse);

        builder.Add("EXPON.DIST", 3, 3, Exponential);
        builder.Add("EXPONDIST", 3, 3, Exponential);
        builder.Add("WEIBULL.DIST", 4, 4, Weibull);
        builder.Add("WEIBULL", 4, 4, Weibull);

        builder.Add("ERF", 1, 2, ErrorFunction);
        builder.Add("ERF.PRECISE", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.Erf));
        builder.Add("ERFC", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.Erfc));
        builder.Add("ERFC.PRECISE", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.Erfc));

        builder.Add("GAMMA", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.Gamma));
        builder.Add("GAMMALN", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.LogGamma));
        builder.Add("GAMMALN.PRECISE", 1, 1, (c, a) => Args.Map(c, a[0], SpecialFunctions.LogGamma));
        builder.Add("GAMMA.DIST", 4, 4, GammaDistribution);
        builder.Add("GAMMADIST", 4, 4, GammaDistribution);
        builder.Add("GAMMA.INV", 3, 3, GammaInverse);
        builder.Add("GAMMAINV", 3, 3, GammaInverse);

        builder.Add("BETA.DIST", 4, 6, BetaDistribution);
        builder.Add("BETADIST", 3, 5, BetaCumulative);
        builder.Add("BETA.INV", 3, 5, BetaInverse);
        builder.Add("BETAINV", 3, 5, BetaInverse);

        StudentFunctions.Register(builder);
        ChiSquareFunctions.Register(builder);
        DiscreteDistributionFunctions.Register(builder);
    }

    /// <summary>
    /// <c>ERF(lower, [upper])</c>: the error function, or the span of it between two points
    /// when a second is given.
    /// </summary>
    private static FormulaValue ErrorFunction(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double lower, out CellValue error))
            return FormulaValue.Scalar(error);
        if (args.Length < 2)
            return Finite(SpecialFunctions.Erf(lower));

        // Unlike most of what may be left out, an upper limit may not be left empty.
        if (args[1].IsOmitted)
            return FormulaValue.Error(ExcelError.NotAvailable);
        if (!Args.TryNumber(context, args[1], out double upper, out error))
            return FormulaValue.Scalar(error);

        return Finite(SpecialFunctions.Erf(upper) - SpecialFunctions.Erf(lower));
    }

    private static FormulaValue Normal(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double mean, out error) ||
            !Args.TryNumber(context, args[2], out double deviation, out error) ||
            !Args.TryBoolean(context, args[3], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (deviation <= 0)
            return FormulaValue.Error(ExcelError.Number);

        double z = (x - mean) / deviation;
        if (!double.IsFinite(z))
            return FormulaValue.Error(ExcelError.Number);
        return Finite(cumulative
            ? SpecialFunctions.NormalBelow(z)
            : Precision.Settle(SpecialFunctions.NormalDensity(z) / deviation));
    }

    private static FormulaValue NormalInverse(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double probability, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double mean, out error) ||
            !Args.TryNumber(context, args[2], out double deviation, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (deviation <= 0 || probability is <= 0 or >= 1)
            return FormulaValue.Error(ExcelError.Number);

        return Finite(mean + (deviation * SpecialFunctions.NormalQuantile(probability)));
    }

    private static FormulaValue StandardNormal(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double z, out CellValue error))
            return FormulaValue.Scalar(error);

        bool cumulative = true;
        if (args.Length > 1 && !Args.TryBoolean(context, args[1], out cumulative, out error))
            return FormulaValue.Scalar(error);

        return Finite(cumulative ? SpecialFunctions.NormalBelow(z) : SpecialFunctions.NormalDensity(z));
    }

    private static FormulaValue Standardize(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double mean, out error) ||
            !Args.TryNumber(context, args[2], out double deviation, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return deviation <= 0
            ? FormulaValue.Error(ExcelError.Number)
            : Finite(Precision.Settle((x - mean) / deviation));
    }

    private static FormulaValue LogNormal(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double mean, out error) ||
            !Args.TryNumber(context, args[2], out double deviation, out error) ||
            !Args.TryBoolean(context, args[3], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (deviation <= 0 || x <= 0)
            return FormulaValue.Error(ExcelError.Number);

        double z = (Math.Log(x) - mean) / deviation;
        return Finite(cumulative
            ? SpecialFunctions.NormalBelow(z)
            : SpecialFunctions.NormalDensity(z) / (x * deviation));
    }

    /// <summary>The 1990s spelling, which only ever had the cumulative form.</summary>
    private static FormulaValue LogNormalBelow(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<FormulaValue> extended = [args[0], args[1], args[2], FormulaValue.Boolean(true)];
        return LogNormal(context, extended);
    }

    private static FormulaValue LogNormalInverse(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double probability, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double mean, out error) ||
            !Args.TryNumber(context, args[2], out double deviation, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (deviation <= 0 || probability is <= 0 or >= 1)
            return FormulaValue.Error(ExcelError.Number);

        return Finite(Math.Exp(mean + (deviation * SpecialFunctions.NormalQuantile(probability))));
    }

    private static FormulaValue Exponential(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double rate, out error) ||
            !Args.TryBoolean(context, args[2], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (x < 0 || rate <= 0)
            return FormulaValue.Error(ExcelError.Number);

        return Finite(cumulative ? -SpecialFunctions.ExpMinusOne(-rate * x) : rate * Math.Exp(-rate * x));
    }

    private static FormulaValue Weibull(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double shape, out error) ||
            !Args.TryNumber(context, args[2], out double scale, out error) ||
            !Args.TryBoolean(context, args[3], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (x < 0 || shape <= 0 || scale <= 0)
            return FormulaValue.Error(ExcelError.Number);

        double ratio = Precision.Raise(x / scale, shape);
        if (double.IsInfinity(ratio))
            return FormulaValue.Error(ExcelError.Number);
        if (cumulative)
            return Finite(-SpecialFunctions.ExpMinusOne(-ratio));

        // Excel divides by the scale raised to the shape, and answers for it where that is out of
        // range. At zero it answers nothing, even where the curve is at its highest there.
        double divisor = Precision.Raise(scale, shape);
        if (divisor == 0 || double.IsInfinity(divisor))
            return FormulaValue.Error(divisor == 0 ? ExcelError.DivisionByZero : ExcelError.Number);

        return x == 0
            ? FormulaValue.Number(0)
            : Finite(shape / scale * Precision.Raise(x / scale, shape - 1) * Math.Exp(-ratio));
    }

    private static FormulaValue GammaDistribution(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double shape, out error) ||
            !Args.TryNumber(context, args[2], out double scale, out error) ||
            !Args.TryBoolean(context, args[3], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (x < 0 || shape <= 0 || scale <= 0)
            return FormulaValue.Error(ExcelError.Number);

        double z = x / scale;
        if (cumulative)
            return Finite(Tail.Gamma(shape, z).Lower);
        if (x == 0)
            return shape <= 1 ? FormulaValue.Error(ExcelError.Number) : FormulaValue.Number(0);

        return Finite(Tail.GammaHeight(shape, z, x));
    }

    private static FormulaValue GammaInverse(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double probability, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double shape, out error) ||
            !Args.TryNumber(context, args[2], out double scale, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (shape <= 0 || scale <= 0 || probability is < 0 or >= 1)
            return FormulaValue.Error(ExcelError.Number);
        if (probability == 0)
            return FormulaValue.Number(0);

        return Finite(Tail.GammaPoint(shape, probability, isUpper: false) * scale);
    }

    /// <summary>
    /// <c>BETA.DIST(x, alpha, beta, cumulative, [a], [b])</c>. The optional bounds rescale the
    /// distribution from the unit interval it is defined on to the one the caller cares about.
    /// </summary>
    private static FormulaValue BetaDistribution(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double alpha, out error) ||
            !Args.TryNumber(context, args[2], out double beta, out error) ||
            !Args.TryBoolean(context, args[3], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (!TryBounds(context, args, 4, out double low, out double high, out error))
            return FormulaValue.Scalar(error);

        if (alpha <= 0 || beta <= 0 || high <= low || x < low || x > high)
            return FormulaValue.Error(ExcelError.Number);

        double scaled = (x - low) / (high - low);
        double rest = (high - x) / (high - low);
        double gap = Tail.Gap(alpha, beta, scaled, rest);
        if (cumulative)
            return Finite(Tail.Beta(alpha, beta, scaled, rest, gap).Lower);

        // At the very end the curve may be endlessly high. Excel notices it only from 0 to 1, and
        // answers 0 at the ends of any other interval.
        if (scaled == 0 || rest == 0)
        {
            bool isUsualEnd = scaled == 0 ? x == 0 : x == 1;
            return isUsualEnd && (scaled == 0 ? alpha : beta) <= 1
                ? FormulaValue.Error(ExcelError.Number)
                : FormulaValue.Number(0);
        }

        return Finite(Tail.BetaHeight(alpha, beta, scaled, rest, gap, scaled * rest) / (high - low));
    }

    /// <summary>The older spelling, which is the cumulative form and nothing else.</summary>
    private static FormulaValue BetaCumulative(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<FormulaValue> extended =
        [
            args[0], args[1], args[2], FormulaValue.Boolean(true),
            Args.At(args, 3), Args.At(args, 4),
        ];

        return BetaDistribution(context, extended);
    }

    private static FormulaValue BetaInverse(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double probability, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double alpha, out error) ||
            !Args.TryNumber(context, args[2], out double beta, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (!TryBounds(context, args, 3, out double low, out double high, out error))
            return FormulaValue.Scalar(error);

        if (alpha <= 0 || beta <= 0 || high <= low || probability is <= 0 or >= 1)
            return FormulaValue.Error(ExcelError.Number);

        double odds = Tail.BetaOdds(alpha, beta, probability, isUpper: false);
        return odds is > 0 and < double.PositiveInfinity
            ? Finite(low + (odds / (1 + odds) * (high - low)))
            : FormulaValue.Error(ExcelError.Number);
    }

    /// <summary>Reads the optional pair of bounds a beta distribution may be stretched onto.</summary>
    private static bool TryBounds(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int index,
        out double low, out double high, out CellValue error)
    {
        low = 0;
        high = 1;
        error = CellValue.Blank;
        if (Args.IsGiven(args, index) && !Args.TryNumber(context, args[index], out low, out error))
            return false;

        return !Args.IsGiven(args, index + 1) ||
            Args.TryNumber(context, args[index + 1], out high, out error);
    }

    /// <summary>A result that ran off the end of the number line is <c>#NUM!</c>, not infinity.</summary>
    internal static FormulaValue Finite(double value) =>
        double.IsNaN(value) || double.IsInfinity(value)
            ? FormulaValue.Error(ExcelError.Number)
            : FormulaValue.Number(value);
}
