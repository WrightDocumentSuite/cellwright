using System.Diagnostics.CodeAnalysis;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>FORECAST.ETS</c> and what goes with it: the interval about a forecast, the season found in
/// a series and the numbers that describe how well it was followed.
/// </summary>
internal static class SmoothingFunctions
{
    /// <summary>The longest season Excel takes, the hours of a leap year.</summary>
    private const int LongestSeason = 8784;

    /// <summary>How far a date may be from a whole step and still count as one.</summary>
    private const double Snap = 0.001;

    private const double DefaultConfidence = 0.95;

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("FORECAST.ETS", 3, 6, Forecast, wantsRawReferences: true);
        builder.Add("FORECAST.ETS.CONFINT", 3, 7, Interval, wantsRawReferences: true);
        builder.Add("FORECAST.ETS.SEASONALITY", 2, 4, Season, wantsRawReferences: true);
        builder.Add("FORECAST.ETS.STAT", 3, 6, Statistic, wantsRawReferences: true);
    }

    /// <summary><c>FORECAST.ETS(date, values, timeline, [season], [completion], [aggregation])</c>.</summary>
    private static FormulaValue Forecast(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double date, out CellValue error) ||
            !Options.TryRead(context, args, 3, out Options options, out error) ||
            !TryReadSeries(context, args[1], args[2], options, out ForecastTimeline? timeline, out error))
        {
            return FormulaValue.Scalar(error);
        }

        double steps = StepsTo(timeline, date);
        return steps > -timeline.Values.Length && steps <= int.MaxValue
            ? Finite(FitTo(timeline, options).Forecast(steps))
            : FormulaValue.Error(ExcelError.Number);
    }

    /// <summary>
    /// <c>FORECAST.ETS.CONFINT(date, values, timeline, [confidence], [season], [completion], [aggregation])</c>.
    /// </summary>
    private static FormulaValue Interval(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double confidence = DefaultConfidence;
        if (!Args.TryNumber(context, args[0], out double date, out CellValue error) ||
            (Args.IsGiven(args, 3) && !Args.TryNumber(context, args[3], out confidence, out error)) ||
            !Options.TryRead(context, args, 4, out Options options, out error) ||
            !TryReadSeries(
                context, args[1], args[2], options with { IsWrong = options.IsWrong || confidence is not (>= 0 and < 1) },
                out ForecastTimeline? timeline, out error))
        {
            return FormulaValue.Scalar(error);
        }

        // Within the last step of the timeline there is nothing left to be unsure of.
        return StepsTo(timeline, date) switch
        {
            > -1 and < 0 => FormulaValue.Number(0),
            > 0 and <= int.MaxValue and double steps => Finite(FitTo(timeline, options).Interval(steps, confidence)),
            _ => FormulaValue.Error(ExcelError.Number),
        };
    }

    /// <summary><c>FORECAST.ETS.SEASONALITY(values, timeline, [completion], [aggregation])</c>.</summary>
    private static FormulaValue Season(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        Options.TryReadCompletion(context, args, 2, out Options options, out CellValue error) &&
        TryReadSeries(context, args[0], args[1], options, out ForecastTimeline? timeline, out error)
            ? FormulaValue.Number(SeasonDetection.Of(timeline.Values))
            : FormulaValue.Scalar(error);

    /// <summary><c>FORECAST.ETS.STAT(values, timeline, kind, [season], [completion], [aggregation])</c>.</summary>
    private static FormulaValue Statistic(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[2], out double kind, out CellValue error) ||
            !Options.TryRead(context, args, 3, out Options options, out error) ||
            !TryReadSeries(
                context, args[0], args[1], options with { IsWrong = options.IsWrong || !IsWhole(kind, 1, 8) },
                out ForecastTimeline? timeline, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return Finite(kind == 8 ? timeline.Step : FitTo(timeline, options).Statistic((int)kind));
    }

    private static FormulaValue Finite(double number) =>
        double.IsFinite(number) ? FormulaValue.Number(number) : FormulaValue.Error(ExcelError.Number);

    private static SmoothingModel FitTo(ForecastTimeline timeline, in Options options) =>
        SmoothingModel.Fit(timeline.Values, options.Season == 1 ? SeasonDetection.Of(timeline.Values) : options.Season);

    /// <summary>How many steps to go to a date. One next to a whole number of even steps counts as that.</summary>
    private static double StepsTo(ForecastTimeline timeline, double date)
    {
        double steps = timeline.PositionOf(date);
        double whole = Math.Round(steps);
        return timeline.IsEven && Math.Abs(steps - whole) <= Snap ? whole : steps;
    }

    private static bool IsWhole(double number, double least, double most) =>
        number >= least && number <= most && number == Math.Floor(number);

    /// <summary>
    /// Reads the observations and puts them on their grid. As many values as dates are asked for
    /// first, then the options are looked at and only then what is in the two ranges.
    /// </summary>
    private static bool TryReadSeries(
        EvalContext context, in FormulaValue values, in FormulaValue dates, in Options options,
        [NotNullWhen(true)] out ForecastTimeline? timeline, out CellValue error)
    {
        timeline = null;
        error = CellValue.Error(ExcelError.Value);
        if (values.IsOmitted || dates.IsOmitted ||
            !Operators.TryGetArrays(values, dates, context, out ArrayValue observed, out ArrayValue times))
        {
            return false;
        }

        error = CellValue.Error(observed.FullCount != times.FullCount ? ExcelError.NotAvailable : ExcelError.Number);
        if (options.IsWrong || observed.FullCount != times.FullCount)
            return false;

        List<double> known = [];
        List<double> when = [];
        for (int i = 0; i < observed.Count; i++)
        {
            CellValue value = observed.Values[i];
            bool isNumber = Aggregates.TryNumeric(value, fromRange: true, context, out double number, out CellValue wrong);
            if (!wrong.IsError && Aggregates.TryNumeric(times.Values[i], fromRange: true, context, out double date, out wrong) &&
                (isNumber || (options.CountsAll && !value.IsBlank)))
            {
                known.Add(number);
                when.Add(date);
            }

            if (wrong.IsError)
            {
                error = wrong;
                return false;
            }
        }

        if (known.Count < 2)
        {
            error = CellValue.Error(ExcelError.DivisionByZero);
            return false;
        }

        timeline = ForecastTimeline.Of(known, when, options.Interpolates, options.Aggregate, context.DateSystem);
        return timeline is not null;
    }

    /// <summary>The arguments the four functions share.</summary>
    /// <param name="Season">After how many steps the series repeats: one to have it found, zero for never.</param>
    /// <param name="Interpolates">Whether a missing value lies between its neighbours rather than being zero.</param>
    /// <param name="Aggregate">What stands for several values of one step.</param>
    /// <param name="CountsAll">Whether text and logicals are values as well, which they are to be counted.</param>
    /// <param name="IsWrong">Whether one of the numbers is none the function knows.</param>
    private readonly record struct Options(
        int Season, bool Interpolates, Func<ReadOnlySpan<double>, double> Aggregate, bool CountsAll, bool IsWrong)
    {
        /// <summary>The aggregation that is a <c>COUNTA</c>.</summary>
        private const int CountOfAll = 3;

        /// <summary>
        /// <c>AVERAGE</c>, <c>COUNT</c>, <c>COUNTA</c>, <c>MAX</c>, <c>MEDIAN</c>, <c>MIN</c> and <c>SUM</c>.
        /// </summary>
        private static readonly Func<ReadOnlySpan<double>, double>[] Aggregations =
        [
            static values => Sum(values) / values.Length,
            static values => values.Length,
            static values => values.Length,
            static values => Sorted(values)[^1],
            static values => Middle(Sorted(values)),
            static values => Sorted(values)[0],
            Sum,
        ];

        /// <summary>Reads the season and what follows it.</summary>
        public static bool TryRead(
            EvalContext context, ReadOnlySpan<FormulaValue> args, int index, out Options options, out CellValue error)
        {
            options = default;
            double season = 1;
            if ((Args.IsGiven(args, index) && !Args.TryNumber(context, args[index], out season, out error)) ||
                !TryReadCompletion(context, args, index + 1, out options, out error))
            {
                return false;
            }

            options = IsWhole(season, 0, LongestSeason)
                ? options with { Season = (int)season }
                : options with { IsWrong = true };
            return true;
        }

        /// <summary>Reads what is done about missing values and about several for one date.</summary>
        public static bool TryReadCompletion(
            EvalContext context, ReadOnlySpan<FormulaValue> args, int index, out Options options, out CellValue error)
        {
            options = default;
            error = CellValue.Blank;
            double completion = 1;
            double aggregation = 1;
            if ((Args.IsGiven(args, index) && !Args.TryNumber(context, args[index], out completion, out error)) ||
                (Args.IsGiven(args, index + 1) && !Args.TryNumber(context, args[index + 1], out aggregation, out error)))
            {
                return false;
            }

            bool isKnown = IsWhole(completion, 0, 1) && IsWhole(aggregation, 1, Aggregations.Length);
            options = new Options(
                1, completion == 1, Aggregations[isKnown ? (int)aggregation - 1 : 0], aggregation == CountOfAll, !isKnown);
            return true;
        }

        private static double Sum(ReadOnlySpan<double> values)
        {
            double sum = 0;
            foreach (double value in values)
                sum += value;
            return sum;
        }

        private static double[] Sorted(ReadOnlySpan<double> values)
        {
            double[] sorted = values.ToArray();
            Array.Sort(sorted);
            return sorted;
        }

        private static double Middle(double[] sorted) =>
            (sorted[(sorted.Length - 1) / 2] + sorted[sorted.Length / 2]) / 2;
    }
}
