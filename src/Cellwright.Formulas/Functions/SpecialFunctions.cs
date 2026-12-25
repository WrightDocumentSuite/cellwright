namespace Cellwright.Formulas.Functions;

/// <summary>
/// The handful of mathematical functions every statistical distribution is built out of: the
/// gamma function, the error function and the normal distribution, and the logarithms that keep
/// their digits beside one.
/// </summary>
/// <remarks>
/// Nothing here is a worksheet function. The incomplete gamma and beta, which cover every other
/// continuous distribution Excel offers, are in <see cref="Tail"/>.
/// </remarks>
internal static class SpecialFunctions
{
    /// <summary>
    /// <c>ln(1 + x)</c>. Forming <c>1 + x</c> first would cut the digits of a small
    /// <paramref name="x"/>.
    /// </summary>
    public static double LogOnePlus(double x) => Math.Abs(x) < 0.5 ? 2 * Math.Atanh(x / (2 + x)) : Math.Log(1 + x);

    /// <summary><c>e^x − 1</c>, with all its digits where the two nearly cancel.</summary>
    public static double ExpMinusOne(double x) => Math.Tanh(x / 2) * (Math.Exp(x) + 1);

    /// <summary>
    /// Natural logarithm of the gamma function. The logarithm rather than the value itself because
    /// the value overflows a double past about 170.
    /// </summary>
    public static double LogGamma(double x)
    {
        if (!(x > 0))
            return double.NaN;
        if (x > 16)
            return ((x - 0.5) * Math.Log(x)) - x + (0.5 * Math.Log(2 * Math.PI)) + StirlingError(x);
        if (x < 0.5)
            return LogGammaNearTwo(x) - LogOnePlus(x) - Math.Log(x);

        // Stepping down to between a half and two and a half keeps whole arguments exact: what
        // is multiplied up on the way is their factorial.
        double product = 1;
        while (x > 2.5)
        {
            x -= 1;
            product *= x;
        }

        return x >= 1.5
            ? Math.Log(product) + LogGammaNearTwo(x - 2)
            : LogGammaNearTwo(x - 1) - LogOnePlus(x - 1);
    }

    /// <summary>
    /// <c>ln Γ(2 + e)</c> for an <paramref name="e"/> within a half of zero, by its power series.
    /// The function passes through zero there, and only a series keeps the digits beside it.
    /// </summary>
    private static double LogGammaNearTwo(double e) => e * (0.42278433509846713939 + (e * Polynomial(e, ZetaSeries)));

    /// <summary><c>(−1)^k (ζ(k) − 1) / k</c> from the second on.</summary>
    private static readonly double[] ZetaSeries =
    [
        0.322467033424113218, -0.0673523010531980951, 0.0205808084277845479, -0.00738555102867398527,
        0.00289051033074152329, -0.00119275391170326098, 5.09669524743042422e-4, -2.2315475845357938e-4,
        9.94575127818085337e-5, -4.49262367381331417e-5, 2.05072127756706916e-5, -9.4394882752683959e-6,
        4.3748667899074878e-6, -2.03921575380136624e-6, 9.55141213040741983e-7, -4.49246919876456604e-7,
        2.12071848055546659e-7, -1.00432248239680996e-7, 4.76981016936398057e-8, -2.27110946089431649e-8,
        1.08386592148969541e-8, -5.18347504197004666e-9, 2.48367454380247832e-9, -1.19214014058609121e-9,
        5.73136724167886201e-10, -2.75952288512423315e-10,
    ];

    /// <summary>
    /// What Stirling's formula leaves of <c>ln Γ(n + 1)</c>: the difference between it and
    /// <c>(n + ½)ln n − n + ½ln 2π</c>. Small where the two are large, so it is worked out by itself.
    /// </summary>
    public static double StirlingError(double n)
    {
        // A distribution of a test statistic asks for halves and whole numbers over and over.
        double doubled = 2 * n;
        return doubled < StirlingErrorsOfHalves.Length && doubled == Math.Truncate(doubled) && doubled > 0
            ? StirlingErrorsOfHalves[(int)doubled]
            : ComputeStirlingError(n);
    }

    // Above the errors, which are worked out from it when the class is first used.
    private static readonly double[] StirlingSeries =
        [1 / 12.0, -1 / 360.0, 1 / 1260.0, -1 / 1680.0, 1 / 1188.0, -691 / 360360.0, 1 / 156.0];

    private static readonly double[] StirlingErrorsOfHalves =
        [0, .. Enumerable.Range(1, 40).Select(static doubled => ComputeStirlingError(doubled / 2.0))];

    private static double ComputeStirlingError(double n)
    {
        double sum = 0;
        for (; n < 12; n++)
        {
            // From one number to the next it falls by (n + ½)ln(1 + 1/n) − 1.
            double s = 1 / ((2 * n) + 1);
            if (s > 0.4)
            {
                sum += ((n + 0.5) * LogOnePlus(1 / n)) - 1;
                continue;
            }

            double square = s * s;
            double power = square;
            for (int k = 3; power > 1e-18; k += 2)
            {
                sum += power / k;
                power *= square;
            }
        }

        double inverse = 1 / n;
        return sum + (inverse * Polynomial(inverse * inverse, StirlingSeries));
    }

    /// <summary>Gamma itself, for the arguments small enough to have one.</summary>
    public static double Gamma(double x)
    {
        if (x <= 0 && x == Math.Floor(x))
            return double.NaN;
        if (x > 172)
            return double.PositiveInfinity;
        // So far below zero, what is left between two poles is smaller than any double.
        if (x < -185)
            return 0;

        // Whole arguments up to 23 come out exact: the factorial fits a double. Close to the largest
        // double the product alone would run over, and a quarter of it does not.
        double scale = x > 170 ? 0.25 : 1;
        double product = scale;
        double from = x;
        for (int i = 1; from > 2; i++)
        {
            from = x - i;
            product *= from;
        }

        double divisor = 1;
        for (int i = 1; from < 1; i++)
        {
            divisor *= from;
            from = x + i;
        }

        double rest = from <= 1.5 ? LogGammaNearTwo(from - 1) - LogOnePlus(from - 1) : LogGammaNearTwo(from - 2);
        return product * Math.Exp(rest) / divisor / scale;
    }

    /// <summary>The standard normal distribution below <paramref name="z"/>.</summary>
    public static double NormalBelow(double z)
    {
        double square = z * z;
        double tail = 0.5 * HalfTail(
            Math.Abs(z) / Math.Sqrt(2), square / 2, Math.FusedMultiplyAdd(z, z, -square) / 2);

        return z > 0 ? 1 - tail : tail;
    }

    /// <summary>
    /// The height of the standard normal curve at <paramref name="z"/>, and nothing where the
    /// square of it is out of range.
    /// </summary>
    public static double NormalDensity(double z)
    {
        double square = z * z;
        if (double.IsInfinity(square))
            return double.NaN;
        return Math.Exp(-0.5 * square) * (1 - Rest(Math.FusedMultiplyAdd(z, z, -square) / 2)) / Math.Sqrt(2 * Math.PI);
    }

    /// <summary>The error function, by its series near zero and from its complement elsewhere.</summary>
    public static double Erf(double x)
    {
        double square = x * x;
        return square < 1.5
            ? HalfSeries(x, square)
            : Math.CopySign(1 - HalfTail(Math.Abs(x), square, 0), x);
    }

    /// <summary>
    /// The complementary error function. The far tail is taken from its own expansion, where
    /// subtracting the error function from one would have left nothing but rounding.
    /// </summary>
    public static double Erfc(double x)
    {
        double square = x * x;
        double tail = HalfTail(Math.Abs(x), square, Math.FusedMultiplyAdd(x, x, -square));
        return x >= 0 ? tail : 2 - tail;
    }

    /// <summary>The share of a gamma distribution of shape one half that lies above <paramref name="z"/>.</summary>
    public static double UpperHalf(double z) => HalfTail(Math.Sqrt(z), z, 0);

    /// <summary>
    /// That share again, with the root of the point given beside it, and what the point lost when
    /// it was squared: at the far end the logarithm of the answer is as large as the point, and its
    /// last digit is worth several of the answer's.
    /// </summary>
    private static double HalfTail(double root, double square, double lost)
    {
        if (square < 1.5)
            return 1 - HalfSeries(root, square);
        double height = Math.Exp(-square);
        return height == 0 ? 0 : root / Math.Sqrt(Math.PI) * height * (1 - Rest(lost)) * Tail.GammaFraction(0.5, square);
    }

    private static double HalfSeries(double root, double square) =>
        2 / Math.Sqrt(Math.PI) * root * Math.Exp(-square) * Tail.GammaSeries(0.5, square);

    /// <summary>What a square lost, unless it was too large to be squared at all.</summary>
    private static double Rest(double lost) => double.IsFinite(lost) ? lost : 0;

    /// <summary>
    /// The point below which a given share of a standard normal distribution lies, by the
    /// rational approximation of Wichura's AS 241 — accurate to about sixteen digits, which is
    /// as much as a double holds.
    /// </summary>
    public static double NormalQuantile(double probability)
    {
        if (probability is <= 0 or >= 1)
            return double.NaN;

        double q = probability - 0.5;
        if (Math.Abs(q) <= 0.425)
        {
            double r = 0.180625 - (q * q);
            return q * Polynomial(r, CentreNumerator) / Polynomial(r, CentreDenominator);
        }

        double tail = q < 0 ? probability : 1 - probability;
        double s = Math.Sqrt(-Math.Log(tail));
        double value = s <= 5
            ? Polynomial(s - 1.6, NearNumerator) / Polynomial(s - 1.6, NearDenominator)
            : Polynomial(s - 5, FarNumerator) / Polynomial(s - 5, FarDenominator);

        return q < 0 ? -value : value;
    }

    /// <summary>A polynomial whose coefficients run from the constant term upwards.</summary>
    public static double Polynomial(double x, double[] coefficients)
    {
        double result = coefficients[^1];
        for (int i = coefficients.Length - 2; i >= 0; i--)
            result = (result * x) + coefficients[i];

        return result;
    }

    // Every array below runs from the constant term upwards, which is the order Polynomial
    // reads them in.
    private static readonly double[] CentreNumerator =
    [
        3.387132872796366608, 133.14166789178437745, 1971.5909503065514427, 13731.693765509461125,
        45921.953931549871457, 67265.770927008700853, 33430.575583588128105, 2509.0809287301226727,
    ];

    private static readonly double[] CentreDenominator =
    [
        1.0, 42.313330701600911252, 687.1870074920579083, 5394.1960214247511077,
        21213.794301586595867, 39307.89580009271061, 28729.085735721942674, 5226.495278852545925,
    ];

    private static readonly double[] NearNumerator =
    [
        1.42343711074968357734, 4.6303378461565452959, 5.7694972214606914055,
        3.64784832476320460504, 1.27045825245236838258, 0.24178072517745061177,
        0.0227238449892691845833, 7.7454501427834140764e-4,
    ];

    private static readonly double[] NearDenominator =
    [
        1.0, 2.05319162663775882187, 1.6763848301838038494, 0.68976733498510000455,
        0.14810397642748007459, 0.0151986665636164571966, 5.475938084995344946e-4,
        1.05075007164441684324e-9,
    ];

    private static readonly double[] FarNumerator =
    [
        6.6579046435011037772, 5.4637849111641143699, 1.7848265399172913358,
        0.29656057182850489123, 0.026532189526576123093, 0.0012426609473880784386,
        2.71155556874348757815e-5, 2.01033439929228813265e-7,
    ];

    private static readonly double[] FarDenominator =
    [
        1.0, 0.59983220655588793769, 0.13692988092273580531, 0.0148753612908506148525,
        7.868691311456132591e-4, 1.8463183175100546818e-5, 1.4215117583164458887e-7,
        2.04426310338993978564e-15,
    ];
}
