using System.Globalization;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// Walks every scalar inside one argument, whether it is a literal, a reference or an array.
/// <see cref="FromRange"/> distinguishes the two cases that Excel treats differently: text and
/// logicals written directly in a formula are converted, while the same values inside a range
/// are skipped by numeric aggregates.
/// </summary>
internal ref struct ArgumentValues
{
    private readonly ArrayValue? _array;
    private ReferenceEnumerator _reference;
    private CellValue _scalar;
    private int _index;
    private readonly Source _source;

    public ArgumentValues(in FormulaValue value, EvalContext context)
    {
        switch (value.Kind)
        {
            case FormulaValueKind.Reference:
                _reference = new ReferenceEnumerator(value.AsReference, context);
                _source = Source.Reference;
                break;
            case FormulaValueKind.Array:
                _array = value.AsArray.Counted();
                _source = Source.Array;
                break;
            case FormulaValueKind.Lambda:
                _scalar = CellValue.Error(ExcelError.Value);
                _source = Source.Scalar;
                break;
            default:
                _scalar = value.AsScalar;
                _source = Source.Scalar;
                break;
        }

        _index = -1;
    }

    /// <summary>The value the enumerator stands on.</summary>
    public CellValue Current { get; private set; }

    /// <summary>Whether the current value came from a range or array rather than a literal.</summary>
    public readonly bool FromRange => _source != Source.Scalar;

    /// <summary>
    /// How many elements have the current value: many in the last row of whole columns or of what
    /// was computed from them, and one anywhere else.
    /// </summary>
    public readonly int Weight => _source switch
    {
        Source.Array => _array!.WeightAt(_index),
        Source.Reference when Current.IsBlank => _reference.Weight,
        _ => 1,
    };

    public ArgumentValues GetEnumerator() => this;

    public bool MoveNext()
    {
        switch (_source)
        {
            case Source.Scalar:
                if (_index >= 0)
                    return false;
                _index = 0;
                Current = _scalar;
                return true;

            case Source.Array:
                if (++_index >= _array!.Count)
                    return false;
                Current = _array.Values[_index];
                return true;

            default:
                if (!_reference.MoveNext())
                    return false;
                Current = _reference.Current;
                return true;
        }
    }

    private enum Source : byte
    {
        Scalar,
        Array,
        Reference,
    }
}

/// <summary>
/// Argument conversions shared by the function catalogs.
/// </summary>
internal static class Args
{
    /// <summary>Reads an argument as a number, reporting Excel's error instead of throwing.</summary>
    public static bool TryNumber(EvalContext context, in FormulaValue value, out double number, out CellValue error)
    {
        CellValue scalar = Operators.Dereference(value, context);
        CellValue converted = Coercion.ToNumber(scalar, context.DateSystem);
        if (converted.IsError)
        {
            number = 0;
            error = converted;
            return false;
        }

        number = converted.GetNumber();
        error = CellValue.Blank;
        return true;
    }

    /// <summary>Reads an argument as an integer, truncating toward zero the way Excel does.</summary>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="value">The argument.</param>
    /// <param name="result">The integer.</param>
    /// <param name="error">Why there is none.</param>
    /// <param name="tooLarge">What a number is that no function has a use for.</param>
    public static bool TryInteger(
        EvalContext context, in FormulaValue value, out int result, out CellValue error,
        ExcelError tooLarge = ExcelError.Number)
    {
        result = 0;
        if (!TryNumber(context, value, out double number, out error))
            return false;

        double truncated = Math.Truncate(number);
        if (truncated is > int.MaxValue or < int.MinValue)
        {
            error = CellValue.Error(tooLarge);
            return false;
        }

        result = (int)truncated;
        return true;
    }

    /// <summary>
    /// Reads an argument as a number of characters or a place among them. It is rounded down,
    /// and less than none is <c>#VALUE!</c>.
    /// </summary>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="value">The argument.</param>
    /// <param name="count">The number.</param>
    /// <param name="error">Why there is none.</param>
    /// <param name="atMost">What more than any text can have counts as, unless it is an error as well.</param>
    public static bool TryCount(
        EvalContext context, in FormulaValue value, out int count, out CellValue error, int? atMost = null)
    {
        count = 0;
        if (!TryNumber(context, value, out double number, out error))
            return false;

        double floor = Math.Floor(number);
        if (floor < 0 || (floor > int.MaxValue && atMost is null))
        {
            error = CellValue.Error(ExcelError.Value);
            return false;
        }

        count = (int)Math.Min(floor, atMost ?? int.MaxValue);
        return true;
    }

    /// <summary>Reads an argument as a place counted from one, by the rules of <see cref="ToPosition"/>.</summary>
    public static bool TryPosition(EvalContext context, in FormulaValue value, out double position, out CellValue error)
    {
        bool isNumber = TryNumber(context, value, out double number, out error);
        position = ToPosition(number);
        return isNumber;
    }

    /// <summary>
    /// The row <c>INDEX</c> or the column <c>VLOOKUP</c> takes a number for. It is rounded down,
    /// except that one which falls short of the next whole number by less than a quarter of a
    /// millionth counts as that one, and a negative one by less than an eighth.
    /// </summary>
    /// <remarks>
    /// Both limits were measured in Excel to the last bit. They let a place that was divided and
    /// multiplied back come out where it started.
    /// </remarks>
    public static double ToPosition(double number)
    {
        double shortfall = (number > 0 ? 4_196_352 : 2_098_176) / (double)(1L << 44);
        double floor = Math.Floor(number);
        return floor + 1 - number <= shortfall ? floor + 1 : floor;
    }

    /// <summary>Whether an argument is there at all. An empty cell is, and counts as a zero.</summary>
    public static bool IsGiven(ReadOnlySpan<FormulaValue> args, int index) =>
        index < args.Length && !args[index].IsOmitted;

    /// <summary>Reads an argument as text.</summary>
    public static string Text(EvalContext context, in FormulaValue value) =>
        Coercion.ToText(Operators.Dereference(value, context), context.DateSystem);

    /// <summary>Reads an argument as a logical value.</summary>
    public static bool TryBoolean(EvalContext context, in FormulaValue value, out bool result, out CellValue error)
    {
        CellValue converted = Coercion.ToBoolean(Operators.Dereference(value, context));
        if (converted.IsError)
        {
            result = false;
            error = converted;
            return false;
        }

        result = converted.GetBoolean();
        error = CellValue.Blank;
        return true;
    }

    /// <summary>
    /// Returns the argument at <paramref name="index"/>, or an omitted one when the call is shorter
    /// than that: handed on to another function, it has to stay what <see cref="IsGiven"/> tells
    /// apart from an empty cell.
    /// </summary>
    public static FormulaValue At(ReadOnlySpan<FormulaValue> args, int index) =>
        index < args.Length ? args[index] : FormulaValue.Omitted;

    /// <summary>Runs a numeric function over one argument, propagating conversion errors.</summary>
    public static FormulaValue Map(EvalContext context, in FormulaValue value, Func<double, double> map)
    {
        if (!TryNumber(context, value, out double number, out CellValue error))
            return FormulaValue.Scalar(error);

        double result = map(number);
        return double.IsNaN(result) || double.IsInfinity(result)
            ? FormulaValue.Error(ExcelError.Number)
            : FormulaValue.Number(result);
    }

    /// <summary>
    /// Round the quotient to Excel's fifteen significant digits before choosing a whole
    /// number of steps. For example, 3.8 / 0.2 is just below 19 in binary. Below half a
    /// step there is no nonzero boundary to cross. Keep tiny values and large integers
    /// out of the decimal conversion so they cannot underflow or lose whole steps.
    /// </summary>
    public static double NormalizeStepCount(double steps)
    {
        double magnitude = Math.Abs(steps);
        if (magnitude is < 0.5 or >= 1e15 || !double.IsFinite(steps))
            return steps;

        // Fifteen digits are the whole part here, and half of the last one counts as a whole one.
        if (magnitude >= 1e14)
            return Math.Round(steps, MidpointRounding.AwayFromZero);

        double nearest = Math.Round(steps);
        if (nearest == steps || Math.Abs(steps - nearest) > magnitude * 1e-14)
            return steps;
        (long digits, int power) = FifteenDigits.Split(magnitude, countsHalf: true);
        return FifteenDigits.Join(digits, power) == Math.Abs(nearest) ? nearest : steps;
    }

    /// <summary>
    /// How many steps a number is, for <c>CEILING</c> and <c>FLOOR</c> of all kinds. Unlike
    /// <c>INT</c> they see fifteen digits of more steps than that as well.
    /// </summary>
    public static double CountSteps(double number, double step)
    {
        double steps = number / step;
        return Math.Abs(steps) < 1e15 ? NormalizeStepCount(steps) : RoundAway(steps, 0, up: false);
    }

    /// <summary>
    /// <c>ROUND</c>. Excel rounds halves away from zero, unlike the banker's rounding .NET defaults
    /// to. It also rounds the fifteen-significant-digit view of the number, which is why
    /// <c>ROUND(1.005,2)</c> is 1.01 there but 1.00 with plain binary arithmetic.
    /// </summary>
    public static double Round(double value, int digits)
    {
        if (!HasPlaces(value, digits))
            return value;

        (long kept, long rest, long unit, int power) = CutOff(value, digits, countsHalf: false);
        double rounded = FifteenDigits.Join(rest >= unit - rest ? kept + 1 : kept, power);
        return value < 0 ? 0 - rounded : rounded;
    }

    /// <summary>
    /// <c>ROUNDUP</c> away from zero, and <c>ROUNDDOWN</c> and <c>TRUNC</c> towards it. The step up is
    /// an addition in binary, which may show in the last digit: <c>ROUNDUP(46/9,1)</c> is not
    /// quite 5.2.
    /// </summary>
    public static double RoundAway(double value, int digits, bool up)
    {
        if (!HasPlaces(value, digits))
            return value;

        (long kept, long rest, _, int power) = CutOff(value, digits, countsHalf: true);
        double rounded = FifteenDigits.Join(kept, power);
        if (up && rest > 0)
            rounded += FifteenDigits.Join(1, power);
        return value < 0 ? 0 - rounded : rounded;
    }

    /// <summary>
    /// Whether a number can be rounded at all. Below the smallest normal number Excel leaves every
    /// digit alone when the place asked for is behind the last power of ten there is.
    /// </summary>
    private static bool HasPlaces(double value, int digits) =>
        value != 0 && double.IsFinite(value) && !(digits > 308 && Precision.IsLost(value));

    /// <summary>
    /// Cuts the fifteen digits of a number off at a decimal place, into what is kept as a number
    /// of units of that place and the part <c>Left</c> of one more. A place behind the digits cuts
    /// nothing off.
    /// </summary>
    private static (long Kept, long Left, long Unit, int Power) CutOff(double value, int digits, bool countsHalf)
    {
        (long all, int power) = FifteenDigits.Split(Math.Abs(value), countsHalf);

        // No number reaches as far as a thousand places.
        int place = -Math.Clamp(digits, -1000, 1000);
        if (place <= power)
            return (all, 0, 1, power);

        // Far in front of the digits it is all the same how far.
        long unit = (long)Math.Pow(10, Math.Min(place - power, FifteenDigits.Count + 2));
        (long kept, long rest) = Math.DivRem(all, unit);
        return (kept, rest, unit, place);
    }
}
