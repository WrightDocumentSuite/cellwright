namespace Cellwright.Formulas.Functions;

/// <summary>
/// Statistical functions beyond the base catalog. <c>FREQUENCY</c> lives here; the
/// correlation and hypothesis-test families share the file's pairing helpers.
/// </summary>
internal static class ExtendedStatisticalFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("FREQUENCY", 2, 2, Frequency, wantsRawReferences: true);
        builder.Add("AVEDEV", 1, FunctionDefinition.Unlimited, (c, a) => Moments(c, a, MomentKind.AverageDeviation), wantsRawReferences: true);
        builder.Add("DEVSQ", 1, FunctionDefinition.Unlimited, (c, a) => Moments(c, a, MomentKind.SquaredDeviation), wantsRawReferences: true);
        builder.Add("GEOMEAN", 1, FunctionDefinition.Unlimited, (c, a) => Moments(c, a, MomentKind.GeometricMean), wantsRawReferences: true);
        builder.Add("HARMEAN", 1, FunctionDefinition.Unlimited, (c, a) => Moments(c, a, MomentKind.HarmonicMean), wantsRawReferences: true);
        builder.Add("KURT", 1, FunctionDefinition.Unlimited, (c, a) => Moments(c, a, MomentKind.Kurtosis), wantsRawReferences: true);
        builder.Add("SKEW", 1, FunctionDefinition.Unlimited, (c, a) => Moments(c, a, MomentKind.Skewness), wantsRawReferences: true);
        builder.Add("SKEW.P", 1, FunctionDefinition.Unlimited, (c, a) => Moments(c, a, MomentKind.SkewnessPopulation), wantsRawReferences: true);
        builder.Add("TRIMMEAN", 2, 2, TrimMean, wantsRawReferences: true);
        builder.Add("FISHER", 1, 1, (c, a) => Args.Map(c, a[0], static x => Math.Abs(x) < 1 ? 0.5 * Math.Log((1 + x) / (1 - x)) : double.NaN));
        builder.Add("FISHERINV", 1, 1, (c, a) => Args.Map(c, a[0], static y => Math.Tanh(y)));
        builder.Add("PERCENTRANK", 2, 3, (c, a) => PercentRank(c, a, exclusive: false), wantsRawReferences: true);
        builder.Alias("PERCENTRANK.INC", "PERCENTRANK");
        builder.Add("PERCENTRANK.EXC", 2, 3, (c, a) => PercentRank(c, a, exclusive: true), wantsRawReferences: true);
        builder.Add("PROB", 3, 4, Probability, wantsRawReferences: true);
        builder.Add("MODE.MULT", 1, FunctionDefinition.Unlimited, ModeMultiple, wantsRawReferences: true);
        builder.Add("RANK.AVG", 2, 3, RankAverage, wantsRawReferences: true);
        builder.Add("STDEVA", 1, FunctionDefinition.Unlimited, (c, a) => CountingEverything(c, a, sample: true, root: true), wantsRawReferences: true);
        builder.Add("STDEVPA", 1, FunctionDefinition.Unlimited, (c, a) => CountingEverything(c, a, sample: false, root: true), wantsRawReferences: true);
        builder.Add("VARA", 1, FunctionDefinition.Unlimited, (c, a) => CountingEverything(c, a, sample: true, root: false), wantsRawReferences: true);
        builder.Add("VARPA", 1, FunctionDefinition.Unlimited, (c, a) => CountingEverything(c, a, sample: false, root: false), wantsRawReferences: true);
    }

    private enum MomentKind
    {
        AverageDeviation,
        SquaredDeviation,
        GeometricMean,
        HarmonicMean,
        Kurtosis,
        Skewness,
        SkewnessPopulation,
    }

    /// <summary>The single-sample statistics that reduce to moments around the mean.</summary>
    private static FormulaValue Moments(EvalContext context, ReadOnlySpan<FormulaValue> args, MomentKind kind)
    {
        List<double> values = [];
        foreach (ref readonly FormulaValue arg in args)
        {
            if (CollectNumbers(context, arg, values) is { IsError: true } error)
                return FormulaValue.Scalar(error);
        }

        int n = values.Count;
        if (n == 0)
        {
            return FormulaValue.Error(kind switch
            {
                MomentKind.HarmonicMean => ExcelError.NotAvailable,
                MomentKind.GeometricMean or MomentKind.AverageDeviation or MomentKind.SquaredDeviation => ExcelError.Number,
                _ => ExcelError.DivisionByZero,
            });
        }

        if (kind == MomentKind.GeometricMean)
        {
            double logSum = 0;
            foreach (double value in values)
            {
                if (value <= 0)
                    return FormulaValue.Error(ExcelError.Number);
                logSum += Math.Log(value);
            }

            return FormulaValue.Number(Math.Exp(logSum / n));
        }

        if (kind == MomentKind.HarmonicMean)
        {
            double reciprocals = 0;
            foreach (double value in values)
            {
                if (value <= 0)
                    return FormulaValue.Error(ExcelError.Number);
                reciprocals += 1 / value;
            }

            return FormulaValue.Number(n / reciprocals);
        }

        double mean = 0;
        foreach (double value in values)
            mean += value;
        mean /= n;

        double second = 0;
        double third = 0;
        double fourth = 0;
        double absolute = 0;
        foreach (double value in values)
        {
            double d = value - mean;
            absolute += Math.Abs(d);
            second += d * d;
            third += d * d * d;
            fourth += d * d * d * d;
        }

        switch (kind)
        {
            case MomentKind.AverageDeviation:
                return FormulaValue.Number(absolute / n);
            case MomentKind.SquaredDeviation:
                return FormulaValue.Number(second);
            case MomentKind.Skewness:
                {
                    if (n < 3 || second == 0)
                        return FormulaValue.Error(ExcelError.DivisionByZero);
                    double s = Math.Sqrt(second / (n - 1));
                    return FormulaValue.Number(n / ((n - 1.0) * (n - 2)) * (third / (s * s * s)));
                }

            case MomentKind.SkewnessPopulation:
                {
                    if (n < 3 || second == 0)
                        return FormulaValue.Error(ExcelError.DivisionByZero);
                    double sigma = Math.Sqrt(second / n);
                    return FormulaValue.Number(third / n / (sigma * sigma * sigma));
                }

            default:
                {
                    if (n < 4 || second == 0)
                        return FormulaValue.Error(ExcelError.DivisionByZero);
                    double s2 = second / (n - 1);
                    double a = (double)n * (n + 1) / ((n - 1.0) * (n - 2) * (n - 3));
                    double b = 3.0 * (n - 1) * (n - 1) / ((n - 2.0) * (n - 3));
                    return FormulaValue.Number((a * (fourth / (s2 * s2))) - b);
                }
        }
    }

    /// <summary>
    /// <c>TRIMMEAN(array, percent)</c> — the mean without the tails: <c>n·percent</c> points,
    /// rounded down to an even count, dropped half from each end.
    /// </summary>
    private static FormulaValue TrimMean(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[1], out double percent, out CellValue bad))
            return FormulaValue.Scalar(bad);

        List<double> values = [];
        if (CollectNumbers(context, args[0], values) is { IsError: true } error)
            return FormulaValue.Scalar(error);

        if (percent is < 0 or >= 1)
            return FormulaValue.Error(ExcelError.Number);
        if (values.Count == 0)
            return FormulaValue.Error(ExcelError.Number);

        values.Sort();
        int drop = (int)(values.Count * percent) / 2;
        double total = 0;
        int kept = 0;
        for (int i = drop; i < values.Count - drop; i++)
        {
            total += values[i];
            kept++;
        }

        return kept == 0 ? FormulaValue.Error(ExcelError.Number) : FormulaValue.Number(total / kept);
    }

    /// <summary>
    /// <c>PERCENTRANK</c> — where a value stands in its sample, interpolated between
    /// neighbours and cut (not rounded) to the asked number of digits.
    /// </summary>
    private static FormulaValue PercentRank(EvalContext context, ReadOnlySpan<FormulaValue> args, bool exclusive)
    {
        int significance = 3;
        if (!Args.TryNumber(context, args[1], out double x, out CellValue bad) ||
            (Args.IsGiven(args, 2) && !Args.TryInteger(context, args[2], out significance, out bad)))
        {
            return FormulaValue.Scalar(bad);
        }

        List<double> values = [];
        if (CollectNumbers(context, args[0], values) is { IsError: true } error)
            return FormulaValue.Scalar(error);

        int n = values.Count;
        values.Sort();
        if (n == 0 || x < values[0] || x > values[n - 1])
            return FormulaValue.Error(ExcelError.NotAvailable);
        if (significance < 1)
            return FormulaValue.Error(ExcelError.Number);

        int below = 0;
        while (below < n && values[below] < x)
            below++;

        double position;
        if (below < n && values[below] == x)
        {
            position = below;
        }
        else
        {
            double previous = values[below - 1];
            double next = values[below];
            position = below - 1 + ((x - previous) / (next - previous));
        }

        double rank = exclusive
            ? (position + 1) / (n + 1)
            : n == 1 ? 1 : position / (n - 1);

        double factor = Math.Pow(10, significance);
        return FormulaValue.Number(Math.Truncate(rank * factor) / factor);
    }

    /// <summary>
    /// <c>PROB(values, probabilities, lower, [upper])</c> — the probability mass between the
    /// two bounds. Pairs without two numbers are passed over, and the masses of the others have to
    /// add up to one, to fifteen digits. What each of them is does not matter: Excel takes a
    /// negative one and one above one as well, which its documentation rules out.
    /// </summary>
    private static FormulaValue Probability(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double? upper = null;
        if (!Args.TryNumber(context, args[2], out double lower, out CellValue bad))
            return FormulaValue.Scalar(bad);
        if (Args.IsGiven(args, 3))
        {
            if (!Args.TryNumber(context, args[3], out double given, out bad))
                return FormulaValue.Scalar(bad);
            upper = given;
        }

        if (!Operators.TryGetArrays(args[0], args[1], context, out ArrayValue values, out ArrayValue masses))
            return FormulaValue.Error(ExcelError.Value);
        if (values.FullCount != masses.FullCount)
            return FormulaValue.Error(ExcelError.NotAvailable);
        if ((values.FirstError ?? masses.FirstError) is { } error)
            return FormulaValue.Error(error);

        double total = 0;
        double included = 0;
        bool hasPair = false;
        for (int i = 0; i < values.Count; i++)
        {
            if (!Aggregates.TryNumeric(values.Values[i], fromRange: true, context, out double value, out _) ||
                !Aggregates.TryNumeric(masses.Values[i], fromRange: true, context, out double mass, out _))
            {
                continue;
            }

            hasPair = true;
            total += mass;
            if (value >= lower && value <= (upper ?? lower))
                included += mass;
        }

        if (!hasPair)
            return FormulaValue.Error(ExcelError.DivisionByZero);
        return Math.Abs(total - 1) > 5e-15
            ? FormulaValue.Error(ExcelError.Number)
            : FormulaValue.Number(included);
    }

    /// <summary>
    /// <c>MODE.MULT</c> — every value that reaches the highest repeat count, in the order first
    /// met. Nothing repeating at all is <c>#N/A</c>, like the single-answer MODE.
    /// </summary>
    private static FormulaValue ModeMultiple(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        List<double> values = [];
        foreach (ref readonly FormulaValue arg in args)
        {
            if (CollectNumbers(context, arg, values, fromRange: true) is { IsError: true } error)
                return FormulaValue.Scalar(error);
        }

        Dictionary<double, int> counts = [];
        List<double> order = [];
        int best = 1;
        foreach (double value in values)
        {
            System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrAddDefault(counts, value, out bool seen)++;
            if (!seen)
                order.Add(value);
            best = Math.Max(best, counts[value]);
        }

        if (best < 2)
            return FormulaValue.Error(ExcelError.NotAvailable);

        List<CellValue> modes = [];
        foreach (double value in order)
        {
            if (counts[value] == best)
                modes.Add(CellValue.Number(value));
        }

        return FormulaValue.Array(new ArrayValue(modes.Count, 1, [.. modes]));
    }

    /// <summary>
    /// <c>RANK.AVG</c> — like RANK, except a run of equal values shares the average of the
    /// ranks it spans.
    /// </summary>
    private static FormulaValue RankAverage(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        bool ascending = false;
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            (args.Length > 2 && !Args.TryBoolean(context, args[2], out ascending, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        List<double> values = [];
        if (CollectNumbers(context, args[1], values) is { IsError: true } bad)
            return FormulaValue.Scalar(bad);

        int better = 0;
        int ties = 0;
        foreach (double value in values)
        {
            if (value == x)
                ties++;
            else if (ascending ? value < x : value > x)
                better++;
        }

        if (ties == 0)
            return FormulaValue.Error(ExcelError.NotAvailable);

        return FormulaValue.Number(better + ((ties + 1) / 2.0));
    }

    /// <summary>
    /// The "A" spreads: text and logicals of a range count, as they do in MAXA, before the
    /// ordinary sample or population formulas apply.
    /// </summary>
    private static FormulaValue CountingEverything(
        EvalContext context, ReadOnlySpan<FormulaValue> args, bool sample, bool root)
    {
        List<double> values = [];
        foreach (ref readonly FormulaValue arg in args)
        {
            var items = new ArgumentValues(arg, context);
            while (items.MoveNext())
            {
                if (Aggregates.TryAnything(items.Current, arg, countsTextOfArrays: false, context, out double number, out CellValue error) &&
                    !values.TryAdd(number, items.Weight))
                {
                    return FormulaValue.Error(ExcelError.Number);
                }

                if (error.IsError)
                    return FormulaValue.Scalar(error);
            }
        }

        int n = values.Count;
        if (sample ? n < 2 : n < 1)
            return FormulaValue.Error(ExcelError.DivisionByZero);

        double mean = 0;
        foreach (double value in values)
            mean += value;
        mean /= n;

        double spread = 0;
        foreach (double value in values)
            spread += (value - mean) * (value - mean);

        double variance = spread / (sample ? n - 1 : n);
        return FormulaValue.Number(root ? Math.Sqrt(variance) : variance);
    }

    /// <summary>
    /// <c>FREQUENCY(data, bins)</c> — one count per bin plus an overflow row. Each value lands
    /// in the bin with the smallest bound not below it, wherever that bin sits in the range:
    /// Excel sorts the bounds internally but reports the counts in the bins' own order. Of equal
    /// bounds the first gets everything.
    /// </summary>
    private static FormulaValue Frequency(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        // Only numbers count, wherever they stand: text and logicals are passed over even when
        // they are written straight into the formula. An error among the data is the answer, but
        // one among the bounds is just no bound.
        List<double> data = [];
        if (CollectNumbers(context, args[0], data, fromRange: true) is { IsError: true } error)
            return FormulaValue.Scalar(error);

        List<double> bins = [];
        var bounds = new ArgumentValues(args[1], context);
        while (bounds.MoveNext())
        {
            if (Aggregates.TryNumeric(bounds.Current, fromRange: true, context, out double bound, out _) &&
                !bins.TryAdd(bound, bounds.Weight))
            {
                return FormulaValue.Error(ExcelError.Number);
            }
        }

        if (bins.Count == 0)
            bins.Add(0);

        // The bounds in sorted order, each remembering the row it reports at.
        var sorted = new (double Bound, int Index)[bins.Count];
        for (int i = 0; i < bins.Count; i++)
            sorted[i] = (bins[i], i);
        Array.Sort(sorted);

        var counts = new int[bins.Count + 1];
        foreach (double value in data)
        {
            int slot = FindBin(sorted, value);
            counts[slot < 0 ? bins.Count : sorted[slot].Index]++;
        }

        var values = new CellValue[counts.Length];
        for (int i = 0; i < counts.Length; i++)
            values[i] = CellValue.Number(counts[i]);
        return FormulaValue.Array(new ArrayValue(counts.Length, 1, values));
    }

    /// <summary>The sorted position of the smallest bound not below the value, or -1 past them all.</summary>
    private static int FindBin((double Bound, int Index)[] sorted, double value)
    {
        int low = 0;
        int high = sorted.Length - 1;
        int found = -1;
        while (low <= high)
        {
            int middle = (low + high) / 2;
            if (sorted[middle].Bound >= value)
            {
                found = middle;
                high = middle - 1;
            }
            else
            {
                low = middle + 1;
            }
        }

        return found;
    }

    /// <summary>
    /// Gathers the numbers of one argument, skipping what numeric aggregates skip. Returns the
    /// error that fails the whole function, or blank.
    /// </summary>
    internal static CellValue CollectNumbers(EvalContext context, in FormulaValue argument, List<double> into) =>
        CollectNumbers(context, argument, into, fromRange: !argument.IsScalar);

    /// <inheritdoc cref="CollectNumbers(EvalContext, in FormulaValue, List{double})"/>
    internal static CellValue CollectNumbers(
        EvalContext context, in FormulaValue argument, List<double> into, bool fromRange)
    {
        var values = new ArgumentValues(argument, context);
        while (values.MoveNext())
        {
            if (!Aggregates.TryNumeric(values.Current, fromRange, context, out double number, out CellValue error))
            {
                if (error.IsError)
                    return error;
                continue;
            }

            if (!into.TryAdd(number, values.Weight))
                return CellValue.Error(ExcelError.Number);
        }

        return CellValue.Blank;
    }
}
