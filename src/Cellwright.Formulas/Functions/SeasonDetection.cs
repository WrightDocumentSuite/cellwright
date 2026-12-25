namespace Cellwright.Formulas.Functions;

/// <summary>
/// Finds after how many values a series repeats, for <c>FORECAST.ETS.SEASONALITY</c>. A frequency
/// that stands out of the others proposes a season, and so does a hill in the correlation of the
/// series with itself at a distance one of the strong frequencies points to.
/// </summary>
/// <remarks>
/// Excel does not say how it does this. What is here gives its answer for all but two of 6,000
/// ordinary series, and for some ninety-six of a hundred long and noisy ones made to be difficult.
/// </remarks>
internal static class SeasonDetection
{
    /// <summary>How many values a series needs for its correlation to be looked at.</summary>
    private const int LeastForCorrelation = 11;

    /// <summary>How strong a correlation has to be.</summary>
    private const double LeastCorrelation = 0.45;

    /// <summary>How much of a series a season may take up.</summary>
    private const double LongestSeason = 0.4;

    /// <summary>How many of the strongest frequencies are followed.</summary>
    private const int MostHints = 3;

    /// <summary>The length of the season, zero without one.</summary>
    public static int Of(double[] values)
    {
        if (values.Length <= 4)
            return 0;

        double[] rest = WithoutTrend(values);
        if (Size(rest) <= 1e-12 * Size(values))
            return 0;

        double[] powers = PowerSpectrum.Of(Tapered(rest));
        int proposed = FromSpectrum(powers, values.Length);
        if (values.Length < LeastForCorrelation)
            return proposed;

        int found = new Correlation(rest).Find(HintsOf(powers, values.Length));
        if (found == 0)
            return proposed;

        // Between two short seasons the one the end of the series follows more closely is taken.
        return proposed == 0 || found > 5 || Amplitude(rest, found) >= Amplitude(rest, proposed) ? found : proposed;
    }

    private static double[] WithoutTrend(double[] values)
    {
        double slope = SmoothingModel.Slope(values);
        double mean = values.Average();
        double middle = (values.Length - 1) / 2.0;
        return [.. values.Select((value, i) => value - mean - ((i - middle) * slope))];
    }

    private static double Size(double[] values) => Math.Sqrt(values.Sum(static value => value * value));

    /// <summary>Lets a tenth of the series at either end fade in and out along a cosine.</summary>
    private static double[] Tapered(double[] values)
    {
        double[] tapered = [.. values];
        int length = values.Length / 10;
        for (int i = 0; i < length; i++)
        {
            double weight = 0.5 * (1 - Math.Cos(Math.PI * ((2 * i) + 1) / (2 * length)));
            tapered[i] *= weight;
            tapered[^(i + 1)] *= weight;
        }

        return tapered;
    }

    /// <summary>
    /// The season of the strongest frequency if it is strong enough: next to the second one for
    /// up to five values, and next to how much all of them vary for more.
    /// </summary>
    private static int FromSpectrum(double[] powers, int count)
    {
        double strongest = powers.Max();
        int cycles = Array.IndexOf(powers, strongest) + 1;
        if (cycles < 3 && (count, cycles) != (5, 2))
            return 0;

        int season = (int)Math.Ceiling(((double)count / cycles) - 0.5);
        if (season <= 5)
        {
            double second = powers.Where((_, i) => i != cycles - 1).Max();
            return strongest / second > 2 - (3.0 / count) ? season : 0;
        }

        double mean = powers.Average();
        double variance = (powers.Sum(power => (power - mean) * (power - mean)) + (mean * mean)) / (powers.Length - 1);
        return (strongest - mean) / Math.Sqrt(variance) > 2.5 ? season : 0;
    }

    /// <summary>The frequencies stronger than the average, the strongest first.</summary>
    private static Hint[] HintsOf(double[] powers, int count)
    {
        double mean = powers.Average();
        return
        [
            .. powers
                .Select((power, i) => (Power: power, Cycles: i + 1))
                .Where(frequency => frequency.Power > mean)
                .OrderByDescending(static frequency => frequency.Power)
                .Select(frequency => new Hint(frequency.Cycles, Rounded((double)count / frequency.Cycles))),
        ];
    }

    /// <summary>How strongly the last whole seasons of a series follow a wave of that length.</summary>
    private static double Amplitude(double[] values, int season)
    {
        int length = values.Length / season * season;
        double real = 0;
        double imaginary = 0;
        for (int i = values.Length - length; i < values.Length; i++)
        {
            (double sine, double cosine) = Math.SinCos(2 * Math.PI * (i % season) / season);
            real += values[i] * cosine;
            imaginary += values[i] * sine;
        }

        return Math.Sqrt((real * real) + (imaginary * imaginary)) / length;
    }

    private static int Rounded(double value) => (int)Math.Floor(value + 0.5 + 1e-12);

    /// <summary>A strong frequency: how often it goes through the series and how many values that takes.</summary>
    private readonly record struct Hint(int Cycles, int Length);

    /// <summary>The correlation of a series with itself at each distance.</summary>
    private sealed class Correlation
    {
        private readonly double[] _at;
        private readonly double[] _sums;
        private readonly double[] _products;
        private readonly double[] _squares;

        public Correlation(double[] values)
        {
            _at = PowerSpectrum.Correlation(values);
            _sums = new double[_at.Length + 1];
            _products = new double[_at.Length + 1];
            _squares = new double[_at.Length + 1];
            for (int i = 0; i < _at.Length; i++)
            {
                _sums[i + 1] = _sums[i] + _at[i];
                _products[i + 1] = _products[i] + (i * _at[i]);
                _squares[i + 1] = _squares[i] + (_at[i] * _at[i]);
            }
        }

        private int Count => _at.Length;

        /// <summary>
        /// The first season among the strongest hints, or among those that go through the series
        /// a half, a third or a quarter as often as one of them.
        /// </summary>
        public int Find(Hint[] hints)
        {
            Dictionary<int, int> lengths = hints.ToDictionary(static hint => hint.Cycles, static hint => hint.Length);
            List<int> tried = [];
            int left = MostHints;
            foreach (Hint hint in hints)
            {
                if (hint.Length >= 4 && --left < 0)
                    break;
                if (Test(hint) is > 0 and int season)
                    return season;
                tried.Add(hint.Cycles);
            }

            foreach (int cycles in tried)
            {
                for (int part = 2; part <= 4; part++)
                {
                    if (cycles % part == 0 && lengths.TryGetValue(cycles / part, out int length) &&
                        Test(new Hint(cycles / part, length)) is > 0 and int season)
                    {
                        return season;
                    }
                }
            }

            return 0;
        }

        private int Test(Hint hint)
        {
            int length = hint.Length;
            if (hint.Cycles == 1 || length >= Count)
                return 0;

            // Where the neighbours of the frequency would put the end of the season.
            double product = (double)Count * length;
            int low = Rounded((product / (Count + length)) - 1);
            int high = Rounded((product / (Count - length)) + 1);
            if (low >= 1 && high + 1 <= Count - 2 && Near(length, low, high) is > 0 and int near)
                return near;
            return length > 3 && 2 * high <= Count - 2 ? Doubled(low, high) : 0;
        }

        /// <summary>Looks for the season about the length of a hint.</summary>
        private int Near(int length, int low, int high)
        {
            int season = Highest(low, high);
            if (_at[season] < LeastCorrelation || season > LongestSeason * Count || season < 4 ||
                (length <= 3 && season > 4))
            {
                return 0;
            }

            bool isPeak = season switch
            {
                4 => _at[5] > _at[6],
                5 => Line(6, 9).Slope < 0,
                _ => IsHill(low, high),
            };
            return isPeak ? season : 0;
        }

        /// <summary>Looks for it about twice that length, where two seasons would end.</summary>
        private int Doubled(int low, int high)
        {
            int twice = Highest(high + 1, 2 * high);
            int season = twice / 2;
            if (_at[twice] <= 0 || _at[season] < LeastCorrelation || season > LongestSeason * Count)
                return 0;

            bool isPeak = season >= 6
                ? IsHill(2 * low, 2 * high)
                : twice + 2 < Count && _at[twice + 1] > _at[twice + 2];
            return isPeak ? season : 0;
        }

        private int Highest(int from, int to)
        {
            int highest = from;
            for (int i = from + 1; i <= to; i++)
            {
                if (_at[i] > _at[highest])
                    highest = i;
            }

            return highest;
        }

        /// <summary>
        /// Whether two straight lines that meet where they fit best go up more and down more than
        /// one through what is on both sides of them.
        /// </summary>
        private bool IsHill(int low, int high)
        {
            if (high + 1 >= Count)
                return false;

            double least = double.PositiveInfinity;
            (double up, double down) = (0, 0);
            for (int top = low + 2; top <= high - 2; top++)
            {
                (double rise, double missed) = Line(low, top);
                (double fall, double alsoMissed) = Line(top, high);
                double sum = (missed / (top - low + 1)) + (alsoMissed / (high - top + 1));
                if (sum < least)
                    (least, up, down) = (sum, rise, fall);
            }

            if (double.IsPositiveInfinity(least))
                return false;

            double around = SlopeAround(Math.Max(2, low - 3), low - 1, high - 1, high + 1);
            return up > around && down < around;
        }

        /// <summary>The slope of the line through two stretches.</summary>
        private double SlopeAround(int first, int last, int from, int to)
        {
            int[] places = [.. Enumerable.Range(first, Math.Max(0, last - first + 1)), .. Enumerable.Range(from, to - from + 1)];
            double middle = places.Average();
            return places.Sum(i => (i - middle) * _at[i]) / places.Sum(i => (i - middle) * (i - middle));
        }

        /// <summary>The slope of the line through a stretch and the squares by which it misses.</summary>
        private (double Slope, double Missed) Line(int from, int to)
        {
            double count = to - from + 1;
            double places = (from + to) * count / 2;
            double sum = _sums[to + 1] - _sums[from];
            double product = _products[to + 1] - _products[from] - (places * sum / count);
            double squares = _squares[to + 1] - _squares[from] - (sum * sum / count);
            double slope = product / (count * ((count * count) - 1) / 12);
            return (slope, Math.Max(0, squares - (slope * product)));
        }
    }
}
