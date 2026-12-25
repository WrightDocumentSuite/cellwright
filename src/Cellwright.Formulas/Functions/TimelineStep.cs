using System.Runtime.InteropServices;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// The step Excel finds in the dates of a forecast. It sorts the gaps between them into classes
/// four percent of the shortest gap wide and takes the class that explains most of the gaps, as a
/// single step or as several at once.
/// </summary>
/// <remarks>
/// None of this is documented. The rules were worked out from the steps Excel answers with for
/// some 20,000 timelines, and they agree with it wherever the single steps differ by no more than
/// sixteen percent, as those of any calendar do.
/// </remarks>
internal static class TimelineStep
{
    private const double ClassWidth = 0.04;

    /// <summary>How far a gap may be from a whole number of steps, as a share of the step.</summary>
    private const double Tolerance = 0.1 * (1 + 1e-12);

    /// <summary>How many classes are tried, which keeps dates without any order from taking forever.</summary>
    private const int MostCandidates = 1_000;

    /// <summary>The step of a timeline, or <see langword="null"/> when no class explains half of it.</summary>
    /// <param name="gaps">The time between each date and the next one, none of it zero.</param>
    public static double? Of(List<double> gaps)
    {
        double[] sorted = [.. gaps];
        Array.Sort(sorted);
        double shortest = sorted[0];
        if (sorted[^1] == shortest)
            return shortest;

        var classes = new Classes(sorted);
        Class fullest = classes.Fullest(static _ => true);
        if (classes.Last <= 3)
            return fullest.Step;
        if (gaps.Count < 3)
            return null;

        double? step = fullest.Count >= gaps.Count - 1 ? fullest.Step : Best(classes, sorted, fullest);
        return step is { } single ? Correct(classes, sorted, single) : null;
    }

    private static double? Best(Classes classes, double[] sorted, in Class fullest)
    {
        // Two classes equally full decide it between them when the single steps alone are further
        // apart than the tolerance reaches, but not by much.
        double[] single = [.. sorted.Where(gap => gap < 1.5 * sorted[0])];
        int most = fullest.Count;
        if (single.Length < sorted.Length && classes.Filled.Count(c => c.Count == most) > 1 &&
            (single[^1] / single[0]) - 1 < 0.12)
        {
            double chosen = fullest.Step;
            return Explained(sorted, fullest.Edge) >= (0.75 * sorted.Length) - 1e-9 ||
                Array.TrueForAll(single, gap => Explains(chosen, gap))
                    ? chosen
                    : null;
        }

        Class best = default;
        int explained = 0;
        foreach (Class candidate in classes.ByCount(MostCandidates))
        {
            int count = Explained(sorted, candidate.Edge);
            if (count > explained)
                (best, explained) = (candidate, count);
            if (count == sorted.Length)
                break;
        }

        return explained >= (0.501 * sorted.Length) - 1e-9 ? best.Step : null;
    }

    /// <summary>
    /// Takes a longer step when more of the gaps are that long than are a single one. As many of
    /// both leave the timeline without a step.
    /// </summary>
    private static double? Correct(Classes classes, double[] sorted, double step)
    {
        Dictionary<double, int> multiples = [];
        foreach (double gap in sorted)
            CollectionsMarshal.GetValueRefOrAddDefault(multiples, Multiple(step, gap), out _)++;

        multiples.Remove(1, out int single);
        if (multiples.Count == 0)
            return step;

        (double times, int longer) = multiples.MaxBy(static pair => pair.Value);
        if (longer == single)
            return null;
        return longer < single ? step : classes.Fullest(c => c.Has(sorted, gap => Multiple(step, gap) == times)).Step;
    }

    private static int Explained(double[] sorted, double step)
    {
        int count = 0;
        foreach (double gap in sorted)
        {
            if (Explains(step, gap))
                count++;
        }

        return count;
    }

    private static bool Explains(double step, double gap) =>
        Math.Abs((gap / Multiple(step, gap)) - step) <= Tolerance * step;

    /// <summary>How many steps a gap comes to, one at least.</summary>
    private static double Multiple(double step, double gap) => Math.Max(1, Math.Floor((gap / step) + 0.5));

    /// <summary>A class of gaps about as long as each other.</summary>
    /// <param name="Index">Its place among the classes.</param>
    /// <param name="First">Where its gaps begin among the sorted ones.</param>
    /// <param name="Count">How many there are.</param>
    /// <param name="Edge">The length it begins with.</param>
    /// <param name="Step">The length it stands for: that of its gaps if they are all alike.</param>
    private readonly record struct Class(double Index, int First, int Count, double Edge, double Step)
    {
        public bool Has(double[] sorted, Predicate<double> isWanted) => Array.FindIndex(sorted, First, Count, isWanted) >= 0;
    }

    private sealed class Classes
    {
        private readonly double _shortest;
        private readonly double _width;

        public Classes(double[] sorted)
        {
            _shortest = sorted[0];
            double range = sorted[^1] - _shortest;
            Last = Math.Floor((range / _shortest / ClassWidth) + 1e-9) + 1;
            _width = range / Last;
            for (int first = 0; first < sorted.Length;)
            {
                double index = IndexOf(sorted[first]);
                int end = first + 1;
                while (end < sorted.Length && IndexOf(sorted[end]) == index)
                    end++;

                double edge = EdgeOf(index);
                bool alike = sorted[end - 1] - sorted[first] <= 1e-9 * _shortest;
                Filled.Add(new Class(index, first, end - first, edge, alike ? sorted[first] : edge));
                first = end;
            }
        }

        /// <summary>The place of the last class, the one the longest gap is in.</summary>
        public double Last { get; }

        /// <summary>The classes that have a gap in them, the shortest first.</summary>
        public List<Class> Filled { get; } = [];

        /// <summary>The first of the fullest classes of a kind.</summary>
        public Class Fullest(Func<Class, bool> isWanted) => Filled.Where(isWanted).MaxBy(static c => c.Count);

        /// <summary>The classes from the fullest to the empty ones, those equally full by their length.</summary>
        public IEnumerable<Class> ByCount(int most)
        {
            IEnumerable<Class> filled = Filled.OrderByDescending(static c => c.Count);
            if (Last >= most)
                return filled.Take(most);

            HashSet<double> taken = [.. Filled.Select(static c => c.Index)];
            return filled.Concat(Enumerable.Range(0, (int)Last + 1)
                .Where(i => !taken.Contains(i))
                .Select(i => new Class(i, 0, 0, EdgeOf(i), EdgeOf(i))));
        }

        private double IndexOf(double gap) => Math.Min(Last, Math.Floor(((gap - _shortest) / _width) + 1e-9));

        private double EdgeOf(double index) => _shortest + (index * _width);
    }
}
