namespace Cellwright.Formulas.Functions;

/// <summary>
/// The distributions that count things: binomial, negative binomial, Poisson and hypergeometric.
/// </summary>
/// <remarks>
/// Each cumulative form could be a loop over its own probabilities, and for a handful of trials
/// that is what it amounts to. They are read off the incomplete beta and gamma instead, because
/// a binomial over a million trials is an ordinary thing to write in a spreadsheet and summing a
/// million terms to answer it is not.
/// </remarks>
internal static class DiscreteDistributionFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("BINOM.DIST", 4, 4, Binomial);
        builder.Add("BINOMDIST", 4, 4, Binomial);
        builder.Add("BINOM.DIST.RANGE", 3, 4, BinomialRange);
        builder.Add("BINOM.INV", 3, 3, BinomialInverse);
        builder.Add("CRITBINOM", 3, 3, BinomialInverse);
        builder.Add("NEGBINOM.DIST", 4, 4, NegativeBinomial);
        builder.Add("NEGBINOMDIST", 3, 3, NegativeBinomialDensity);
        builder.Add("POISSON.DIST", 3, 3, Poisson);
        builder.Add("POISSON", 3, 3, Poisson);
        builder.Add("HYPGEOM.DIST", 4, 5, Hypergeometric);
        builder.Add("HYPGEOMDIST", 4, 4, Hypergeometric);
    }

    private static FormulaValue Binomial(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double successes, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double trials, out error) ||
            !Args.TryNumber(context, args[2], out double chance, out error) ||
            !Args.TryBoolean(context, args[3], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        successes = Math.Floor(successes);
        trials = Math.Floor(trials);
        if (successes < 0 || successes > trials || trials >= int.MaxValue || chance is < 0 or > 1)
            return FormulaValue.Error(ExcelError.Number);

        // Where every trial succeeds, Excel answers zero for some of the successes and refuses
        // the question for none of them.
        if (!cumulative && chance == 1 && successes == 0 && trials > 0)
            return FormulaValue.Error(ExcelError.Number);

        return DistributionFunctions.Finite(cumulative
            ? BinomialBelow(successes, trials, chance)
            : Mass(successes, trials, chance));
    }

    /// <summary>
    /// <c>BINOM.DIST.RANGE(trials, chance, successes, [most])</c>: the chance of a number of
    /// successes, or of one between two bounds.
    /// </summary>
    private static FormulaValue BinomialRange(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double trials, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double chance, out error) ||
            !Args.TryNumber(context, args[2], out double least, out error))
        {
            return FormulaValue.Scalar(error);
        }

        double most = least;
        if (Args.IsGiven(args, 3) && !Args.TryNumber(context, args[3], out most, out error))
            return FormulaValue.Scalar(error);

        trials = Math.Floor(trials);
        least = Math.Floor(least);
        most = Math.Floor(most);
        if (least < 0 || most < least || most > trials || trials >= int.MaxValue || chance is < 0 or > 1)
            return FormulaValue.Error(ExcelError.Number);
        if (most == trials)
            return DistributionFunctions.Finite(least == 0 ? 1 : BinomialAbove(least - 1, trials, chance));
        if (least == 0)
            return DistributionFunctions.Finite(BinomialBelow(most, trials, chance));

        // Few terms are added up. The difference of two tails loses the digits they have in common,
        // which are fewer the more terms lie between them, and fewer on the side that gets smaller.
        double sum = 0;
        if (most - least < MostTerms)
        {
            for (double successes = least; successes <= most; successes++)
                sum += Mass(successes, trials, chance);
        }
        else
        {
            sum = least > trials * chance
                ? BinomialAbove(least - 1, trials, chance) - BinomialAbove(most, trials, chance)
                : BinomialBelow(most, trials, chance) - BinomialBelow(least - 1, trials, chance);
        }

        return DistributionFunctions.Finite(Precision.Settle(sum));
    }

    /// <summary>Up to how many terms a sum is taken term by term.</summary>
    private const int MostTerms = 1000;

    private static double Mass(double successes, double trials, double chance)
    {
        double failures = trials - successes;
        if (failures == 0)
            return Math.Pow(chance, trials);
        if (successes == 0)
            return Math.Exp(trials * SpecialFunctions.LogOnePlus(-chance));

        return Tail.BetaHeight(
            successes, failures, chance, 1 - chance, Math.FusedMultiplyAdd(trials, chance, -successes),
            successes * failures / trials);
    }

    /// <summary>
    /// The chance of no more than <paramref name="successes"/> successes. Stated as an
    /// incomplete beta it costs the same whether the trials number ten or ten million.
    /// </summary>
    private static double BinomialBelow(double successes, double trials, double chance) =>
        successes >= trials
            ? 1
            : Tail.Beta(
                trials - successes, successes + 1, 1 - chance, chance,
                Math.FusedMultiplyAdd(-(trials + 1), chance, successes + 1)).Lower;

    /// <summary>The chance of more than <paramref name="successes"/> successes, which keeps its digits when it is small.</summary>
    private static double BinomialAbove(double successes, double trials, double chance) =>
        Tail.Beta(
            trials - successes, successes + 1, 1 - chance, chance,
            Math.FusedMultiplyAdd(-(trials + 1), chance, successes + 1)).Upper;

    /// <summary>
    /// <c>BINOM.INV(trials, chance, alpha)</c>: the fewest successes whose chance of not being
    /// exceeded reaches <c>alpha</c>, found by halving the range.
    /// </summary>
    private static FormulaValue BinomialInverse(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double trials, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double chance, out error) ||
            !Args.TryNumber(context, args[2], out double alpha, out error))
        {
            return FormulaValue.Scalar(error);
        }

        trials = Math.Floor(trials);
        if (trials is < 0 or >= int.MaxValue || chance is <= 0 or >= 1 || alpha is <= 0 or >= 1)
            return FormulaValue.Error(ExcelError.Number);

        // A share that is exactly one of the distribution's own is reached by it, and must not be
        // missed for the last digit of a sum.
        alpha *= 1 - 5e-15;
        long low = 0;
        long high = (long)trials;
        while (low < high)
        {
            long middle = low + ((high - low) / 2);
            if (BinomialBelow(middle, trials, chance) < alpha)
                low = middle + 1;
            else
                high = middle;
        }

        return FormulaValue.Number(low);
    }

    /// <summary>
    /// <c>NEGBINOM.DIST(failures, successes, chance, cumulative)</c>: how many failures come
    /// before a given number of successes.
    /// </summary>
    private static FormulaValue NegativeBinomial(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double failures, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double successes, out error) ||
            !Args.TryNumber(context, args[2], out double chance, out error) ||
            !Args.TryBoolean(context, args[3], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        failures = Math.Floor(failures);
        successes = Math.Floor(successes);
        if (failures < 0 || successes < 1 || chance is <= 0 or >= 1)
            return FormulaValue.Error(ExcelError.Number);

        if (cumulative)
        {
            return DistributionFunctions.Finite(Tail.Beta(
                successes, failures + 1, chance, 1 - chance,
                Math.FusedMultiplyAdd(successes + failures + 1, chance, -successes)).Lower);
        }

        return DistributionFunctions.Finite(failures == 0
            ? Math.Pow(chance, successes)
            : Tail.BetaHeight(
                successes, failures, chance, 1 - chance,
                Math.FusedMultiplyAdd(successes + failures, chance, -successes), failures));
    }

    /// <summary>The 1990s spelling, which has no cumulative form.</summary>
    private static FormulaValue NegativeBinomialDensity(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<FormulaValue> extended = [args[0], args[1], args[2], FormulaValue.Boolean(false)];
        return NegativeBinomial(context, extended);
    }

    private static FormulaValue Poisson(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double events, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double mean, out error) ||
            !Args.TryBoolean(context, args[2], out bool cumulative, out error))
        {
            return FormulaValue.Scalar(error);
        }

        events = Math.Floor(events);
        if (events < 0 || mean < 0)
            return FormulaValue.Error(ExcelError.Number);
        if (events == 0)
            return FormulaValue.Number(Math.Exp(-mean));
        if (mean == 0)
            return FormulaValue.Number(cumulative ? 1 : 0);

        return DistributionFunctions.Finite(cumulative
            ? Tail.Gamma(events + 1, mean).Upper
            : Tail.GammaHeight(events, mean, events));
    }

    /// <summary>
    /// <c>HYPGEOM.DIST(drawn_successes, drawn, successes, population, [cumulative])</c>: drawing
    /// without replacement, where each draw changes the odds of the next.
    /// </summary>
    private static FormulaValue Hypergeometric(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<double> counts = stackalloc double[4];
        for (int i = 0; i < 4; i++)
        {
            if (!Args.TryNumber(context, args[i], out double value, out CellValue error))
                return FormulaValue.Scalar(error);
            counts[i] = Math.Floor(value);
        }

        bool cumulative = false;
        if (args.Length > 4 && !Args.TryBoolean(context, args[4], out cumulative, out CellValue rejected))
            return FormulaValue.Scalar(rejected);

        double drawnSuccesses = counts[0], drawn = counts[1], successes = counts[2], population = counts[3];
        if (drawnSuccesses < 0 || drawn < 0 || successes < 0 || drawnSuccesses >= int.MaxValue ||
            drawn > population || successes > population || population >= int.MaxValue)
        {
            return FormulaValue.Error(ExcelError.Number);
        }

        // Every chance follows from the one beside it, so all of them are measured against the
        // likeliest number and divided by their sum. That is exact where logarithms of factorials
        // are not, and short with a population of millions too: from the likeliest number on the
        // chances fall away and soon count for nothing. A number that cannot come up is no error;
        // it is only never drawn.
        double others = population - successes - drawn;
        double likeliest = Math.Floor((drawn + 1) * (successes + 1) / (population + 2));
        double all = 1;
        double below = likeliest <= drawnSuccesses ? 1 : 0;
        double asked = likeliest == drawnSuccesses ? 1 : 0;

        // Below the range of normal numbers a chance would not get any smaller: the smallest one,
        // multiplied by anything above a half, rounds to itself again.
        const double Nothing = 1e-307;
        double chance = 1;
        for (double k = likeliest; chance > Nothing && (k <= drawnSuccesses || chance > all * 1e-17); k++)
        {
            chance *= (successes - k) * (drawn - k) / ((k + 1) * (others + k + 1));
            Count(k + 1);
        }

        chance = 1;
        for (double k = likeliest; chance > Nothing && (k >= drawnSuccesses || chance > below * 1e-17); k--)
        {
            chance *= k * (others + k) / ((successes - k + 1) * (drawn - k + 1));
            Count(k - 1);
        }

        return FormulaValue.Number((cumulative ? below : asked) / all);

        void Count(double number)
        {
            all += chance;
            if (number <= drawnSuccesses)
                below += chance;
            if (number == drawnSuccesses)
                asked = chance;
        }
    }
}
