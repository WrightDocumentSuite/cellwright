namespace Cellwright.Formulas.Functions;

/// <summary>
/// Exponential smoothing with an additive error, trend and season, the way Excel does it: from a
/// start computed once, with whichever of a fixed list of weights forecasts the series best.
/// </summary>
/// <remarks>
/// Microsoft names the method (AAA) and nothing else. The start, the weights and the forecasts were
/// worked out from Excel's answers for some 12,000 series, all of which they reproduce.
/// </remarks>
internal sealed class SmoothingModel
{
    /// <summary>What <c>FORECAST.ETS.STAT</c> gives as the weight of a season there is none of.</summary>
    private const double NoSeason = 2.220446049250313E-16;

    /// <summary>What it gives as the weight of a trend that is left as it began.</summary>
    private const double LeastTrend = 0.001;

    private static readonly Weights[] Plain =
    [
        // Of several that leave no error at all the first one is taken.
        new(0.9, 0.001), new(0.002, 0.001), new(0.1, 0.001), new(0.126, 0.001), new(0.25, 0.001), new(0.5, 0.001),
        new(0.75, 0.001), new(0.1, 0.099), new(0.126, 0.125), new(0.25, 0.249), new(0.5, 0.499), new(0.75, 0.749),
        new(0.9, 0.899), new(0.998, 0.099), new(0.998, 0.249), new(0.998, 0.499), new(0.998, 0.749),
        new(0.998, 0.899), new(0.166667, 0.0833333), new(0.333333, 0.166667), new(0.5, 0.25), new(0.666667, 0.166667),
        new(0.666667, 0.5), new(0.833333, 0.75), new(0.833333, 0.0833333),
    ];

    private static readonly Weights[] Seasonal =
    [
        new(0.751, 0.001, 0.001), new(0.126, 0.001, 0.001), new(0.251, 0.001, 0.001), new(0.501, 0.001, 0.001),
        new(0.126, 0.125, 0.001), new(0.251, 0.25, 0.001), new(0.501, 0.5, 0.001), new(0.751, 0.75, 0.001),
        new(0.002, 0.001, 0.125), new(0.002, 0.001, 0.25), new(0.002, 0.001, 0.5), new(0.002, 0.001, 0.75),
        new(0.1, 0.001, 0.899), new(0.25, 0.001, 0.749), new(0.5, 0.001, 0.499), new(0.75, 0.001, 0.249),
        new(0.9, 0.001, 0.099), new(0.1, 0.099, 0.899), new(0.25, 0.249, 0.749), new(0.5, 0.499, 0.499),
        new(0.75, 0.749, 0.249), new(0.9, 0.899, 0.099), new(0.998, 0.099, 0.001), new(0.998, 0.249, 0.001),
        new(0.998, 0.499, 0.001), new(0.998, 0.749, 0.001), new(0.998, 0.899, 0.001), new(0.251, 0.001, 0.25),
        new(0.5, 0.25, 0.001), new(0.166667, 0.0833333, 0.0833333), new(0.333333, 0.166667, 0.166667),
        new(0.333333, 0.166667, 0.5), new(0.666667, 0.5, 0.166667), new(0.666667, 0.166667, 0.166667),
        new(0.5, 0.25, 0.25), new(0.833333, 0.0833333, 0.0833333), new(0.833333, 0.75, 0.0833333),
        new(0.166667, 0.0833333, 0.75), new(0.251, 0.25, 0.25),
    ];

    private readonly double[] _values;
    private readonly bool _isSeasonal;
    private readonly Weights _weights;
    private readonly double[] _errors;
    private readonly double[] _seasons;
    private readonly double _level;
    private readonly double _trend;
    private readonly double _spread;

    private SmoothingModel(double[] values, bool isSeasonal, Weights weights, in Start start)
    {
        _values = values;
        _isSeasonal = isSeasonal;
        _errors = new double[values.Length];
        var trends = new double[values.Length];
        _seasons = [.. start.Seasons];
        (_level, _trend) = (start.Level, start.Trend);
        for (int i = 0; i < values.Length; i++)
        {
            ref double season = ref _seasons[i % _seasons.Length];
            _errors[i] = weights.Step(values[i], ref _level, ref _trend, ref season);
            trends[i] = _trend;
        }

        _spread = Root(_errors);
        if (!IsTrendSure(trends))
        {
            // The forecast goes on from the last value by the slope the series began with.
            _trend = start.Trend;
            _level = values[^1] - _seasons[(values.Length - 1) % _seasons.Length];
            weights = weights with { Trend = LeastTrend };
        }

        _weights = weights;
    }

    /// <summary>Fits a model to a series.</summary>
    /// <param name="values">The values, two at least.</param>
    /// <param name="season">After how many of them they repeat; less than two for never.</param>
    public static SmoothingModel Fit(double[] values, int season)
    {
        // A season has to leave three tenths of the values over.
        bool isSeasonal = season > 1 && values.Length * 7L >= (season + 1) * 10L;
        double[] padded;
        Start start;
        if (isSeasonal)
        {
            padded = Pad(values, season, ((7 * season) + 1) / 2, SlopeOfPhases(values, season));
            start = StartOf(padded, SeasonsOf(padded, season));
        }
        else
        {
            padded = Pad(values, 2, 7, values.Length < 7 ? Slope(values) : 0);
            start = StartOf(padded, [0]);
        }

        int held = Held(padded.Length, start.Seasons.Length);
        Weights best = default;
        double least = double.PositiveInfinity;
        foreach (Weights weights in isSeasonal ? Seasonal : Plain)
        {
            double sum = Misses(padded, held, weights, start, least);
            if (sum < least || best == default)
                (best, least) = (weights, sum);
        }

        return new SmoothingModel(values, isSeasonal, best, start);
    }

    /// <summary>The forecast some steps after the last value, or before it.</summary>
    public double Forecast(double steps)
    {
        double whole = Math.Truncate(steps);
        double value = At((long)whole);
        return steps == whole ? value : value + ((steps - whole) * (At((long)whole + 1) - value));

        double At(long step)
        {
            long place = (_values.Length - 1 + step) % _seasons.Length;
            return _level + (_trend * step) + _seasons[place < 0 ? place + _seasons.Length : place];
        }
    }

    /// <summary>
    /// How far to either side of a forecast the value will be with a given confidence. Between two
    /// steps, and up to the first one, the variance grows evenly.
    /// </summary>
    public double Interval(double steps, double confidence)
    {
        double whole = Math.Floor(steps);
        double variance = whole == 0 ? 0 : Variance(whole);
        if (steps != whole)
            variance += (steps - whole) * (Variance(whole + 1) - variance);
        return SpecialFunctions.NormalQuantile((1 + confidence) / 2) * _spread * Math.Sqrt(variance);
    }

    /// <summary>One of the numbers <c>FORECAST.ETS.STAT</c> gives about a model, but for the last.</summary>
    /// <param name="kind">Which one, from 1 to 7.</param>
    public double Statistic(int kind)
    {
        // The errors are those of the last part of the series, which the weights were tried on.
        int held = Held(_values.Length, _seasons.Length);
        ReadOnlySpan<double> errors = _errors.AsSpan(held == 0 ? 0 : _errors.Length - held);
        return kind switch
        {
            1 => _weights.Level,
            2 => _weights.Trend,
            3 => _isSeasonal ? _weights.Season : NoSeason,
            4 => Ratio(MeanSize(errors), MeanSize(Changes(held))),
            5 => Symmetric(errors, _values.AsSpan(_values.Length - errors.Length)),
            6 => MeanSize(errors),
            _ => Root(errors) is var root && double.IsFinite(root) ? root : 0,
        };

        static double Ratio(double value, double scale) => scale == 0 ? 0 : value / scale;

        static double Symmetric(ReadOnlySpan<double> errors, ReadOnlySpan<double> values)
        {
            double sum = 0;
            for (int i = 0; i < errors.Length; i++)
                sum += Ratio(2 * Math.Abs(errors[i]), Math.Abs(values[i]) + Math.Abs(values[i] - errors[i]));
            return sum / errors.Length;
        }
    }

    /// <summary>From one value to the next, without those that lead into the part held back.</summary>
    private double[] Changes(int held)
    {
        var changes = new double[_values.Length - 1 - held];
        for (int i = 0; i < changes.Length; i++)
            changes[i] = _values[i + 1] - _values[i];
        return changes;
    }

    /// <summary>The variance of a forecast some steps ahead, next to that of one step.</summary>
    private double Variance(double steps)
    {
        (double level, double trend, double season) = _weights;
        double rounds = Math.Floor((steps - 1) / _seasons.Length);
        double smooth = (steps - 1) *
            ((level * level) + (level * trend * steps) + (trend * trend * steps * ((2 * steps) - 1) / 6));
        double repeated = season * rounds *
            ((2 * level) + season + (trend * _seasons.Length * (rounds + 1)));
        return 1 + smooth + repeated;
    }

    /// <summary>
    /// How many values at the end of a series the weights are tried on, forecasting all of them at
    /// once. A series of ten is too short for that.
    /// </summary>
    private static int Held(int count, int season) =>
        count <= 10 ? 0 : Math.Max(Math.Min(Math.Max(10, season > 1 ? 2 * season : 0), 2 * count / 5), (count + 4) / 5);

    /// <summary>
    /// The sum of the squares by which weights miss a series: one step ahead at first, and all at
    /// once for the values held back. More than <paramref name="limit"/> is not summed to the end.
    /// </summary>
    private static double Misses(double[] values, int held, Weights weights, in Start start, double limit)
    {
        double[] seasons = [.. start.Seasons];
        (double level, double trend) = (start.Level, start.Trend);
        double sum = 0;
        int known = values.Length - held;
        for (int i = 0, phase = 0; i < known; i++)
        {
            double error = weights.Step(values[i], ref level, ref trend, ref seasons[phase]);
            sum += error * error;
            if (++phase == seasons.Length)
            {
                phase = 0;
                if (sum > limit)
                    return sum;
            }
        }

        for (int i = known; i < values.Length; i++)
        {
            double error = values[i] - (level + (trend * (i - known + 1)) + seasons[i % seasons.Length]);
            sum += error * error;
        }

        return sum;
    }

    /// <summary>
    /// Whether the second half of the trends the model went through is far enough from zero for
    /// how much they vary. Of a short series all but the first are looked at.
    /// </summary>
    private static bool IsTrendSure(double[] trends)
    {
        bool isShort = trends.Length <= 10;
        double count = isShort ? trends.Length : trends.Length / 2;
        double sum = 0;
        double squares = 0;
        foreach (double trend in trends.AsSpan(isShort ? 1 : (trends.Length / 2) + 1))
        {
            sum += trend;
            squares += trend * trend;
        }

        double mean = sum / (count - 1);
        return !((squares / (count - 1)) - (mean * mean) > sum / count * (sum / count));
    }

    /// <summary>Makes a series long enough by going on with its last known values and a slope.</summary>
    private static double[] Pad(double[] values, int season, int length, double slope)
    {
        if (values.Length >= length)
            return values;

        double[] padded = [.. values, .. new double[length - values.Length]];
        for (int i = values.Length; i < length; i++)
            padded[i] = padded[i % season] + ((i - (i % season)) * slope);
        return padded;
    }

    private static Start StartOf(double[] values, double[] seasons)
    {
        var level = new double[values.Length];
        for (int i = 0; i < level.Length; i++)
            level[i] = values[i] - seasons[i % seasons.Length];

        double trend = Slope(level);
        return new Start(values[0] - trend - seasons[0], trend, seasons);
    }

    /// <summary>
    /// By how much each value of a season is above the others: a value less the mean of the two
    /// seasons about it, averaged over the first three.
    /// </summary>
    private static double[] SeasonsOf(double[] values, int season)
    {
        var sums = new double[values.Length + 1];
        for (int i = 0; i < values.Length; i++)
            sums[i + 1] = sums[i] + values[i];

        var seasons = new double[season];
        var counts = new int[season];
        int offset = Math.Max(0, (season / 2) - 1);
        int windows = Math.Min(3 * season, values.Length - (2 * season));
        for (int i = 0; i < windows; i++)
        {
            int middle = i + offset;
            seasons[middle % season] += values[middle] - ((sums[i + (2 * season)] - sums[i]) / (2 * season));
            counts[middle % season]++;
        }

        for (int i = 0; i < season; i++)
            seasons[i] /= counts[i];
        return seasons;
    }

    /// <summary>The slope of each value of a season over the seasons, averaged. One known once has none.</summary>
    private static double SlopeOfPhases(double[] values, int season)
    {
        double sum = 0;
        for (int phase = 0; phase < season; phase++)
        {
            double[] same = [.. values.Where((_, i) => i % season == phase)];
            sum += same.Length > 1 ? Slope(same) / season : 0;
        }

        return sum / season;
    }

    /// <summary>The slope of the straight line through a series.</summary>
    public static double Slope(double[] values)
    {
        double middle = (values.Length - 1) / 2.0;
        double mean = values.Average();
        double product = 0;
        double squares = 0;
        for (int i = 0; i < values.Length; i++)
        {
            product += (i - middle) * (values[i] - mean);
            squares += (i - middle) * (i - middle);
        }

        return product / squares;
    }

    private static double MeanSize(ReadOnlySpan<double> values)
    {
        double sum = 0;
        foreach (double value in values)
            sum += Math.Abs(value);
        return sum / values.Length;
    }

    private static double Root(ReadOnlySpan<double> values)
    {
        double sum = 0;
        foreach (double value in values)
            sum += value * value;
        return Math.Sqrt(sum / values.Length);
    }

    /// <summary>Where a model begins, before the first value.</summary>
    private readonly record struct Start(double Level, double Trend, double[] Seasons);

    /// <summary>How much of an error goes into the level, the trend and the season.</summary>
    private readonly record struct Weights(double Level, double Trend, double Season = 0)
    {
        /// <summary>Takes one value in and answers by how much it was missed.</summary>
        public double Step(double value, ref double level, ref double trend, ref double season)
        {
            double error = value - (level + trend + season);
            level = level + trend + (Level * error);
            trend += Trend * error;
            season += Season * error;
            return error;
        }
    }
}
