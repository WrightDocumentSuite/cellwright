namespace Cellwright.Formulas.Functions;

/// <summary>
/// Arithmetic and rounding functions.
/// </summary>
internal static class MathFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("SUM", 1, FunctionDefinition.Unlimited, Sum, wantsRawReferences: true);
        builder.Add("PRODUCT", 1, FunctionDefinition.Unlimited, Product, wantsRawReferences: true);
        builder.Add("ABS", 1, 1, (c, a) => Args.Map(c, a[0], Math.Abs));
        builder.Add("SIGN", 1, 1, (c, a) => Args.Map(c, a[0], x => Math.Sign(x)));
        builder.Add("SQRT", 1, 1, (c, a) => Args.Map(c, a[0], x => x < 0 ? double.NaN : Math.Sqrt(x)));
        builder.Add("POWER", 2, 2, Power);
        builder.Add("EXP", 1, 1, (c, a) => Args.Map(c, a[0], Math.Exp));
        builder.Add("LN", 1, 1, (c, a) => Args.Map(c, a[0], x => x <= 0 ? double.NaN : Math.Log(x)));
        builder.Add("LOG10", 1, 1, (c, a) => Args.Map(c, a[0], x => x <= 0 ? double.NaN : Math.Log10(x)));
        builder.Add("LOG", 1, 2, Log);
        builder.Add("MOD", 2, 2, Mod);
        builder.Add("QUOTIENT", 2, 2, Quotient);
        builder.Add("INT", 1, 1, (c, a) => Args.Map(c, a[0], static x => Math.Floor(Args.NormalizeStepCount(x))));
        builder.Add("TRUNC", 1, 2, (c, a) => RoundLike(c, a, static (x, d) => Away(x, d, up: false)));
        builder.Add("ROUND", 1, 2, (c, a) => RoundLike(c, a, Args.Round));
        builder.Add("ROUNDUP", 1, 2, (c, a) => RoundLike(c, a, static (x, d) => Away(x, d, up: true)));
        builder.Add("ROUNDDOWN", 1, 2, (c, a) => RoundLike(c, a, static (x, d) => Away(x, d, up: false)));
        builder.Add("CEILING", 2, 2, (c, a) => Step(c, a, ceiling: true));
        builder.Add("FLOOR", 2, 2, (c, a) => Step(c, a, ceiling: false));
        builder.Add("PI", 0, 0, static (_, _) => FormulaValue.Number(Math.PI));
        builder.Add("RAND", 0, 0, static (_, _) => FormulaValue.Number(Random.Shared.NextDouble()), isVolatile: true);
        builder.Add("RANDBETWEEN", 2, 2, RandBetween, isVolatile: true);
        builder.Add("SIN", 1, 1, (c, a) => MapAngle(c, a[0], Math.Sin));
        builder.Add("COS", 1, 1, (c, a) => MapAngle(c, a[0], Math.Cos));
        builder.Add("TAN", 1, 1, (c, a) => MapAngle(c, a[0], Math.Tan));
        builder.Add("ASIN", 1, 1, (c, a) => Args.Map(c, a[0], Math.Asin));
        builder.Add("ACOS", 1, 1, (c, a) => Args.Map(c, a[0], Math.Acos));
        builder.Add("ATAN", 1, 1, (c, a) => Args.Map(c, a[0], Math.Atan));
        builder.Add("ATAN2", 2, 2, Atan2);
        builder.Add("DEGREES", 1, 1, (c, a) => Args.Map(c, a[0], x => x * 180 / Math.PI));
        builder.Add("RADIANS", 1, 1, (c, a) => Args.Map(c, a[0], x => x * Math.PI / 180));
        builder.Add("EVEN", 1, 1, (c, a) => Args.Map(c, a[0], x => Parity(x, even: true)));
        builder.Add("ODD", 1, 1, (c, a) => Args.Map(c, a[0], x => Parity(x, even: false)));
        builder.Add("FACT", 1, 1, Factorial);
        builder.Add("GCD", 1, FunctionDefinition.Unlimited, (c, a) => IntegerFold(c, a, Gcd), wantsRawReferences: true);
        builder.Add("LCM", 1, FunctionDefinition.Unlimited, (c, a) => IntegerFold(c, a, Lcm), wantsRawReferences: true);
    }

    private static FormulaValue Sum(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double total = 0;
        double before = 0;
        foreach (ref readonly FormulaValue arg in args)
        {
            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                if (!Aggregates.TryNumeric(values.Current, values.FromRange, context, out double number, out CellValue error))
                {
                    if (error.IsError)
                        return FormulaValue.Scalar(error);
                    continue;
                }

                before = total;
                total += number * values.Weight;
            }
        }

        return FormulaValue.Number(Precision.Clear(before, total));
    }

    private static FormulaValue Product(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double product = 1;
        bool any = false;
        foreach (ref readonly FormulaValue arg in args)
        {
            // An argument left out is no factor at all, while any other empty value is a zero.
            if (arg.IsOmitted)
                continue;

            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                if (!Aggregates.TryNumeric(values.Current, values.FromRange, context, out double number, out CellValue error))
                {
                    if (error.IsError)
                        return FormulaValue.Scalar(error);
                    continue;
                }

                product *= values.Weight == 1 ? number : Math.Pow(number, values.Weight);
                any = true;
            }
        }

        if (!double.IsFinite(product))
            return FormulaValue.Error(ExcelError.Number);
        return FormulaValue.Number(any ? product : 0);
    }

    private static FormulaValue Power(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double y, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return FormulaValue.Scalar(Precision.Power(x, y, isOperator: false));
    }

    private static FormulaValue Log(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error))
            return FormulaValue.Scalar(error);

        double logBase = 10;
        if (args.Length > 1 && !Args.TryNumber(context, args[1], out logBase, out error))
            return FormulaValue.Scalar(error);

        // A base of one has no logarithm because the division by log(1) is a division by zero,
        // and that is the error Excel reports rather than #NUM! (MS-OI29500 2.1.986).
        if (x <= 0 || logBase <= 0)
            return FormulaValue.Error(ExcelError.Number);
        if (logBase == 1)
            return FormulaValue.Error(ExcelError.DivisionByZero);

        return FormulaValue.Number(Math.Log(x, logBase));
    }

    private static FormulaValue Mod(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double y, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (y == 0)
            return FormulaValue.Error(ExcelError.DivisionByZero);

        // Excel's MOD takes the sign of the divisor, unlike the .NET remainder operator.
        double remainder = x - (y * Math.Floor(x / y));
        return FormulaValue.Number(remainder);
    }

    private static FormulaValue Quotient(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double y, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return y == 0 ? FormulaValue.Error(ExcelError.DivisionByZero) : FormulaValue.Number(Math.Truncate(x / y));
    }

    private static FormulaValue RoundLike(EvalContext context, ReadOnlySpan<FormulaValue> args, Func<double, int, double> round)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error))
            return FormulaValue.Scalar(error);

        double digits = 0;
        if (args.Length > 1 && !Args.TryNumber(context, args[1], out digits, out error))
            return FormulaValue.Scalar(error);

        return FormulaValue.Number(round(number, (int)Math.Truncate(digits)));
    }

    private static FormulaValue Step(EvalContext context, ReadOnlySpan<FormulaValue> args, bool ceiling)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double significance, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (significance == 0)
            return ceiling || number == 0 ? FormulaValue.Number(0) : FormulaValue.Error(ExcelError.DivisionByZero);

        // Excel refuses a positive number with a negative step (MS-OI29500 2.1.895 and
        // 2.1.954 both understate this as "different signs"; Excel's own documented examples
        // have CEILING(-2.5, 2) = -2). A negative number with a positive step computes: the
        // ratio arithmetic lands exactly where the documentation says — CEILING pulls toward
        // zero, FLOOR away, and a negative step mirrors both.
        if (number > 0 && significance < 0)
            return FormulaValue.Error(ExcelError.Number);

        double ratio = Args.NormalizeStepCount(number / significance);
        return FormulaValue.Number((ceiling ? Math.Ceiling(ratio) : Math.Floor(ratio)) * significance);
    }

    private static FormulaValue RandBetween(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        // The upper bound is read first.
        if (!Args.TryNumber(context, args[1], out double high, out CellValue error) ||
            !Args.TryNumber(context, args[0], out double low, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (low > high)
            return FormulaValue.Error(ExcelError.Number);

        // Between 2.2 and 2.8 there is no whole number, and Excel answers with the next one.
        low = Math.Ceiling(low);
        double count = Math.Max(Math.Floor(high) - low + 1, 1);
        return FormulaValue.Number(low + Math.Floor(Random.Shared.NextDouble() * count));
    }

    private static FormulaValue Atan2(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double y, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return x == 0 && y == 0 ? FormulaValue.Error(ExcelError.DivisionByZero) : FormulaValue.Number(Math.Atan2(y, x));
    }

    private static FormulaValue Factorial(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double n, out CellValue error))
            return FormulaValue.Scalar(error);
        if (n is < 0 or >= 171)
            return FormulaValue.Error(ExcelError.Number);

        double result = 1;
        for (int i = 2; i <= n; i++)
            result *= i;
        return FormulaValue.Number(result);
    }

    private const double LargestAngle = 1 << 27;

    /// <summary>
    /// Runs a trigonometric function. From 2^27 on an angle has no digits left to tell where in the
    /// turn it is, and Excel refuses it. The reciprocal of a zero is a division by it.
    /// </summary>
    internal static FormulaValue MapAngle(
        EvalContext context, in FormulaValue value, Func<double, double> map, bool isReciprocal = false)
    {
        if (!Args.TryNumber(context, value, out double angle, out CellValue error))
            return FormulaValue.Scalar(error);
        if (Math.Abs(angle) >= LargestAngle)
            return FormulaValue.Error(ExcelError.Number);

        double result = map(angle);
        if (!isReciprocal)
            return FormulaValue.Number(result);
        return result == 0 ? FormulaValue.Error(ExcelError.DivisionByZero) : FormulaValue.Number(1 / result);
    }

    /// <summary>Runs GCD or LCM over its numbers. A result no double holds exactly is refused.</summary>
    private static FormulaValue IntegerFold(EvalContext context, ReadOnlySpan<FormulaValue> args, Func<double, double, double> fold)
    {
        if (!TryWholeNumbers(context, args, out List<double> numbers, out CellValue error))
            return FormulaValue.Scalar(error);

        double result = numbers[0];
        foreach (double number in numbers)
            result = fold(result, number);
        return result <= WholeNumberLimit ? FormulaValue.Number(result) : FormulaValue.Error(ExcelError.Number);
    }

    /// <summary>The largest number GCD, LCM and MULTINOMIAL take, and the largest one the first two return.</summary>
    private const double WholeNumberLimit = 1L << 53;

    /// <summary>
    /// The numbers of GCD, LCM and MULTINOMIAL without their fractions. An empty cell of a range
    /// is a zero, which makes any LCM zero, but a reference to one empty cell counts for as little
    /// as an argument left out.
    /// </summary>
    internal static bool TryWholeNumbers(
        EvalContext context, ReadOnlySpan<FormulaValue> args, out List<double> numbers, out CellValue error)
    {
        numbers = [];
        bool isInRange = true;
        foreach (ref readonly FormulaValue arg in args)
        {
            if (arg.IsOmitted || (arg is { IsReference: true, AsReference.IsSingleCell: true } && Operators.Dereference(arg, context).IsBlank))
                continue;

            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                if (!Aggregates.TryToolPakNumber(values.Current, readsText: true, context, out double number, out error))
                    return false;

                // However many zeros there are, one of them does as much as all.
                isInRange &= number is >= 0 and <= WholeNumberLimit &&
                    numbers.TryAdd(Math.Truncate(number), number < 1 ? 1 : values.Weight);
            }
        }

        // What is no number anywhere among the arguments comes before one that is out of range.
        error = !isInRange ? CellValue.Error(ExcelError.Number)
            : numbers.Count == 0 ? CellValue.Error(ExcelError.Value)
            : CellValue.Blank;
        return !error.IsError;
    }

    private static double Away(double value, int digits, bool up)
    {
        // Beyond the last digit a double can have there is nothing to round. Before the first one
        // down is zero, and up is more than there are numbers for.
        double factor = Math.Pow(10, digits);
        double scaled = Args.NormalizeStepCount(value * factor);
        if (!double.IsFinite(scaled))
            return value;
        if (factor == 0)
            return up && value != 0 ? double.PositiveInfinity : 0;

        double rounded = up
            ? (scaled < 0 ? Math.Floor(scaled) : Math.Ceiling(scaled))
            : Math.Truncate(scaled);
        return rounded / factor;
    }

    private static double Parity(double value, bool even)
    {
        double sign = value < 0 ? -1 : 1;
        double magnitude = Math.Abs(value);
        double rounded = even
            ? Math.Ceiling(magnitude / 2) * 2
            : (Math.Ceiling((magnitude + 1) / 2) * 2) - 1;
        return sign * (magnitude == 0 && !even ? 1 : rounded);
    }

    private static double Gcd(double a, double b)
    {
        while (b != 0)
            (a, b) = (b, a % b);
        return a;
    }

    private static double Lcm(double a, double b) => a == 0 || b == 0 ? 0 : a / Gcd(a, b) * b;
}
