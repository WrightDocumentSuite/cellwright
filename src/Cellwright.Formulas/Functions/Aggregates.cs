using System.Buffers;
using System.Numerics.Tensors;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// Shared numeric aggregation. Excel treats a value written straight into a formula
/// differently from the same value sitting in a range: <c>SUM(TRUE)</c> is 1, while a TRUE
/// inside a range is skipped. Every aggregate here follows that rule.
/// </summary>
internal static class Aggregates
{
    /// <summary>Number of values worth batching into the vectorized path.</summary>
    private const int VectorThreshold = 512;

    /// <summary>
    /// Converts one aggregated value. Returns false when the value should be skipped;
    /// <paramref name="error"/> is set only when the whole aggregate must fail.
    /// </summary>
    /// <remarks>
    /// An empty cell of a range is skipped, but an empty value is a zero: <c>AVERAGE(1,)</c> and
    /// <c>AVERAGE(1,VLOOKUP(…))</c> that found an empty cell are both a half.
    /// </remarks>
    public static bool TryNumeric(
        in CellValue value, bool fromRange, EvalContext context, out double number, out CellValue error)
    {
        number = 0;
        error = CellValue.Blank;
        switch (value.Kind)
        {
            case CellValueKind.Number:
                number = value.GetNumber();
                return true;

            case CellValueKind.DateTime or CellValueKind.TimeSpan:
                number = value.ToSerialNumber(context.DateSystem);
                return true;

            case CellValueKind.Error:
                error = value;
                return false;

            case CellValueKind.Blank:
                return !fromRange;

            case CellValueKind.Boolean:
                if (fromRange)
                    return false;
                number = value.GetBoolean() ? 1 : 0;
                return true;

            default:
                if (fromRange)
                    return false;
                CellValue parsed = Coercion.ToNumber(value, context.DateSystem);
                if (parsed.IsError)
                {
                    error = parsed;
                    return false;
                }

                number = parsed.GetNumber();
                return true;
        }
    }

    /// <summary>
    /// As <see cref="TryNumeric"/> for the functions with an A at the end of the name, which also
    /// count what the others skip in a range: text as zero, logicals as one and zero.
    /// </summary>
    /// <param name="value">The value.</param>
    /// <param name="source">The argument it comes from.</param>
    /// <param name="countsTextOfArrays">
    /// Whether text counts in an array as well. <c>AVERAGEA({1;2;4;"Text";TRUE})</c> divides by
    /// four, while <c>VARA</c> and the others pass over the text just as over the logical.
    /// </param>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="number">What the value counts for.</param>
    /// <param name="error">The error that fails the whole aggregate, if any.</param>
    public static bool TryAnything(
        in CellValue value, in FormulaValue source, bool countsTextOfArrays, EvalContext context,
        out double number, out CellValue error)
    {
        bool isRange = source.IsReference || (source.IsArray && source.AsArray.IsRange);
        bool isCounted = value.Kind switch
        {
            CellValueKind.Boolean => isRange,
            CellValueKind.Text => isRange || (source.IsArray && countsTextOfArrays),
            _ => false,
        };
        if (!isCounted)
            return TryNumeric(value, fromRange: !source.IsScalar, context, out number, out error);

        number = value.IsBoolean && value.GetBoolean() ? 1 : 0;
        error = CellValue.Blank;
        return true;
    }

    /// <summary>
    /// Converts one value for the functions that came from the Analysis ToolPak. They do not pass
    /// over what is no number, even in a range: text and logicals are an error there. An empty
    /// value is a zero.
    /// </summary>
    /// <param name="value">The value.</param>
    /// <param name="readsText">Whether text that reads as a number is taken for it.</param>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="number">What the value counts for.</param>
    /// <param name="error">The error that fails the function, if any.</param>
    public static bool TryToolPakNumber(
        in CellValue value, bool readsText, EvalContext context, out double number, out CellValue error)
    {
        CellValue converted = value.IsBoolean || (value.IsText && !readsText)
            ? CellValue.Error(ExcelError.Value)
            : Coercion.ToNumber(value, context.DateSystem);
        number = converted.IsError ? 0 : converted.GetNumber();
        error = converted.IsError ? converted : CellValue.Blank;
        return !converted.IsError;
    }

    /// <summary>Running statistics over the numeric values of a set of arguments.</summary>
    public struct Accumulator
    {
        public double Sum;
        private double _before;
        public double Min = double.MaxValue;
        public double Max = double.MinValue;
        public long Count;
        public CellValue Error = CellValue.Blank;

        public Accumulator()
        {
        }

        public readonly bool Failed => Error.IsError;

        /// <summary>
        /// The average as <c>AVERAGE</c> has it, which clears what cancelling left over in the last
        /// addition. The functions with conditions divide the plain sum.
        /// </summary>
        public readonly double Mean => Precision.Clear(_before, Sum) / Count;

        public void Add(double value, int times = 1)
        {
            _before = Sum;
            Sum = Precision.Add(Sum, value * times);
            Min = Math.Min(Min, value);
            Max = Math.Max(Max, value);
            Count += times;
        }
    }

    /// <summary>How many numbers a function will gather before it gives up, a few whole columns of them.</summary>
    private const int MaxNumbers = 4 * ArrayValue.MaxCells;

    /// <summary>
    /// Adds a number to a list as many times as there are elements with this value, unless that
    /// would be too many.
    /// </summary>
    public static bool TryAdd(this List<double> numbers, double number, int times)
    {
        if (times == 1)
        {
            numbers.Add(number);
            return true;
        }

        if (times > MaxNumbers - numbers.Count)
            return false;

        numbers.AddRange(Enumerable.Repeat(number, times));
        return true;
    }

    /// <summary>Accumulates every numeric value found in the arguments.</summary>
    public static Accumulator Collect(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        var accumulator = new Accumulator();
        foreach (ref readonly FormulaValue arg in args)
        {
            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                if (TryNumeric(values.Current, values.FromRange, context, out double number, out CellValue error))
                {
                    accumulator.Add(number, values.Weight);
                }
                else if (error.IsError)
                {
                    accumulator.Error = error;
                    return accumulator;
                }
            }
        }

        return accumulator;
    }

    /// <summary>As <see cref="Collect"/>, by the rules of <see cref="TryAnything"/>.</summary>
    public static Accumulator CollectAnything(EvalContext context, ReadOnlySpan<FormulaValue> args, bool countsTextOfArrays)
    {
        var accumulator = new Accumulator();
        foreach (ref readonly FormulaValue arg in args)
        {
            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                if (TryAnything(values.Current, arg, countsTextOfArrays, context, out double number, out CellValue error))
                {
                    accumulator.Add(number, values.Weight);
                }
                else if (error.IsError)
                {
                    accumulator.Error = error;
                    return accumulator;
                }
            }
        }

        return accumulator;
    }

    /// <summary>
    /// Sums the numbers of a single reference. Large ranges are copied into a pooled buffer
    /// and reduced with hardware vectors; smaller ones take the plain loop, which avoids the
    /// copy entirely.
    /// </summary>
    public static double SumReference(ReferenceValue reference, EvalContext context)
    {
        long cells = RangeReader.CountCells(reference);
        if (cells < VectorThreshold)
            return SumScalar(reference, context);

        double[] buffer = ArrayPool<double>.Shared.Rent((int)Math.Min(cells, VectorThreshold * 8));
        try
        {
            double total = 0;
            int count = 0;
            foreach (CellValue value in new ReferenceEnumerator(reference, context))
            {
                if (!value.IsNumber)
                {
                    if (value.IsError)
                        return double.NaN;
                    continue;
                }

                buffer[count++] = value.GetNumber();
                if (count == buffer.Length)
                {
                    total += TensorPrimitives.Sum<double>(buffer);
                    count = 0;
                }
            }

            return total + TensorPrimitives.Sum<double>(buffer.AsSpan(0, count));
        }
        finally
        {
            ArrayPool<double>.Shared.Return(buffer);
        }
    }

    private static double SumScalar(ReferenceValue reference, EvalContext context)
    {
        double total = 0;
        foreach (CellValue value in new ReferenceEnumerator(reference, context))
        {
            if (value.IsNumber)
                total += value.GetNumber();
            else if (value.IsError)
                return double.NaN;
        }

        return total;
    }
}
