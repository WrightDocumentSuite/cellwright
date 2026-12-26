namespace Cellwright.Formulas.Functions;

/// <summary>
/// Arithmetic and rounding functions.
/// </summary>
internal static class MathFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("SUM", 1, FunctionDefinition.Unlimited, Sum, wantsRawReferences: true);
        builder.Add("PERCENTOF", 2, 2, PercentOf, wantsRawReferences: true);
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
        builder.Add("TRUNC", 1, 2, (c, a) => RoundLike(c, a, static (x, d) => Args.RoundAway(x, d, up: false)));
        builder.Add("ROUND", 1, 2, (c, a) => RoundLike(c, a, Args.Round));
        builder.Add("ROUNDUP", 1, 2, (c, a) => RoundLike(c, a, static (x, d) => Args.RoundAway(x, d, up: true)));
        builder.Add("ROUNDDOWN", 1, 2, (c, a) => RoundLike(c, a, static (x, d) => Args.RoundAway(x, d, up: false)));
        builder.Add("CEILING", 2, 2, (c, a) => Step(c, a, ceiling: true));
        builder.Add("FLOOR", 2, 2, (c, a) => Step(c, a, ceiling: false));
        builder.Add("PI", 0, 0, static (_, _) => FormulaValue.Number(Math.PI));
        builder.Add("RAND", 0, 0, static (_, _) => FormulaValue.Number(Random.Shared.NextDouble()), isVolatile: true);
        builder.Add("RANDBETWEEN", 2, 2, RandBetween, isVolatile: true);
        builder.Add("SIN", 1, 1, (c, a) => MapAngle(c, a[0], Angle.Sin));
        builder.Add("COS", 1, 1, (c, a) => MapAngle(c, a[0], Angle.Cos));
        builder.Add("TAN", 1, 1, (c, a) => MapAngle(c, a[0], Angle.Tan));
        builder.Add("ASIN", 1, 1, (c, a) => Args.Map(c, a[0], Math.Asin));
        builder.Add("ACOS", 1, 1, (c, a) => Args.Map(c, a[0], Math.Acos));
        builder.Add("ATAN", 1, 1, (c, a) => Args.Map(c, a[0], Math.Atan));
        builder.Add("ATAN2", 2, 2, Atan2);
        builder.Add("DEGREES", 1, 1, (c, a) => Args.Map(c, a[0], static x => x * (180 / Math.PI)));
        builder.Add("RADIANS", 1, 1, (c, a) => Args.Map(c, a[0], static x => x * (Math.PI / 180)));
        builder.Add("EVEN", 1, 1, (c, a) => Args.Map(c, a[0], x => Parity(x, even: true)));
        builder.Add("ODD", 1, 1, (c, a) => Args.Map(c, a[0], x => Parity(x, even: false)));
        builder.Add("FACT", 1, 1, Factorial);
        builder.Add("GCD", 1, FunctionDefinition.Unlimited, (c, a) => IntegerFold(c, a, Gcd), wantsRawReferences: true);
        builder.Add("LCM", 1, FunctionDefinition.Unlimited, (c, a) => IntegerFold(c, a, Lcm), wantsRawReferences: true);
    }

    /// <summary>
    /// <c>PERCENTOF(part, all)</c>: the sum of the one as a share of the sum of the other. An error
    /// among the values of either is <c>#NUM!</c>, whatever it was.
    /// </summary>
    private static FormulaValue PercentOf(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<double> sums = stackalloc double[2];
        for (int i = 0; i < sums.Length; i++)
        {
            FormulaValue sum = Sum(context, args.Slice(i, 1));
            if (sum.IsError)
                return args[i].IsScalar ? sum : FormulaValue.Error(ExcelError.Number);
            sums[i] = sum.AsScalar.GetNumber();
        }

        return Precision.IsLost(sums[1])
            ? FormulaValue.Error(ExcelError.DivisionByZero)
            : FormulaValue.Number(Precision.Settle(Precision.Divide(sums[0], sums[1])));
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
                total = Precision.Add(total, number * values.Weight);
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

                product = Precision.Multiply(product, values.Weight == 1 ? number : Precision.Raise(number, values.Weight));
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

        // Only without a base Excel uses the common logarithm. LOG(1000,10) is not quite 3.
        return FormulaValue.Number(args.Length > 1 ? Math.Log(x) / Math.Log(logBase) : Math.Log10(x));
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

        double ratio = Args.CountSteps(number, significance);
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

        x = Precision.Settle(x);
        y = Precision.Settle(y);
        if (x == 0)
        {
            return y == 0
                ? FormulaValue.Error(ExcelError.DivisionByZero)
                : FormulaValue.Number(Math.CopySign(Math.PI / 2, y));
        }

        // Excel divides first, and a quotient out of range is an error to it.
        double slope = y / x;
        if (double.IsInfinity(slope))
            return FormulaValue.Error(ExcelError.Number);
        return FormulaValue.Number(Math.Atan(slope) + (x > 0 ? 0 : y < 0 ? -Math.PI : Math.PI));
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

    /// <summary>Runs a trigonometric function. The reciprocal of a zero is a division by it.</summary>
    internal static FormulaValue MapAngle(
        EvalContext context, in FormulaValue value, Func<double, double> map, bool isReciprocal = false)
    {
        if (!Args.TryNumber(context, value, out double angle, out CellValue error))
            return FormulaValue.Scalar(error);
        if (Math.Abs(angle) >= Angle.TooLarge)
            return FormulaValue.Error(ExcelError.Number);

        double result = map(angle);
        if (!isReciprocal)
            return FormulaValue.Number(result);
        return result == 0 ? FormulaValue.Error(ExcelError.DivisionByZero) : FormulaValue.Number(Precision.Divide(1, result));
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
