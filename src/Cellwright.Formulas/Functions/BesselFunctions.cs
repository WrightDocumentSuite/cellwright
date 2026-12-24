namespace Cellwright.Formulas.Functions;

/// <summary>
/// The four Bessel families. Orders 0 and 1 come from a series, an integral or Hankel's
/// expansion, whichever is exact for the argument, and the other orders from the recurrence that
/// ties three neighbours together. Going up it keeps its digits only while the values grow or
/// swing, so J is taken from above for orders beyond its argument.
/// </summary>
internal static class BesselFunctions
{
    private const double EulerGamma = 0.57721566490153286;

    /// <summary>
    /// Where the series of J and Y hands over to Hankel's expansion. Both give eleven digits
    /// there and more on their own side of it.
    /// </summary>
    private const double Crossover = 12;

    /// <summary>
    /// The largest phase of the wave that J and Y take in Excel. The phase of order 0 is a quarter
    /// of π behind the argument and that of order 1 three quarters; the other orders are worked out
    /// from these two.
    /// </summary>
    private const double LargestPhase = 134_217_727;

    /// <summary>The logarithm below which a double is zero, with some room.</summary>
    private const double Vanishing = -750;

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("BESSELJ", 2, 2, (c, a) => Bessel(c, a, Kind.J));
        builder.Add("BESSELY", 2, 2, (c, a) => Bessel(c, a, Kind.Y));
        builder.Add("BESSELI", 2, 2, (c, a) => Bessel(c, a, Kind.I));
        builder.Add("BESSELK", 2, 2, (c, a) => Bessel(c, a, Kind.K));
    }

    private enum Kind
    {
        J,
        Y,
        I,
        K,
    }

    private static FormulaValue Bessel(EvalContext context, ReadOnlySpan<FormulaValue> args, Kind kind)
    {
        if (!Args.TryNumber(context, args[0], out double x, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double orderRaw, out error))
        {
            return FormulaValue.Scalar(error);
        }

        // An order just below zero is refused as well, not cut to zero.
        int order = (int)Math.Truncate(orderRaw);
        if (orderRaw < 0 || order == int.MaxValue)
            return FormulaValue.Error(ExcelError.Number);

        // J and I take a negative argument by symmetry, turned over where the order is odd; the
        // second-kind pair does not exist there.
        double sign = 1;
        if (x < 0)
        {
            if (kind is Kind.Y or Kind.K)
                return FormulaValue.Error(ExcelError.Number);
            x = -x;
            sign = order % 2 == 0 ? 1 : -1;
        }

        double result = kind switch
        {
            Kind.J => J(order, x),
            Kind.Y => Y(order, x),
            Kind.I => I(order, x),
            _ => K(order, x),
        };

        result *= sign;
        return double.IsFinite(result) ? FormulaValue.Number(result) : FormulaValue.Error(ExcelError.Number);
    }

    private static double J(int n, double x)
    {
        if (x == 0)
            return n == 0 ? 1 : 0;
        if (IsBeyondSwinging(n, x))
            return double.NaN;
        if (x <= Crossover)
            return JSeries(n, x);

        return n < x
            ? Upward(n, x, Hankel(0, x).J, Hankel(1, x).J, sign: -1)
            : Downward(n, x);
    }

    private static double Y(int n, double x)
    {
        if (x == 0 || IsBeyondSwinging(n, x))
            return double.NaN;

        return x <= Crossover
            ? Upward(n, x, YSeries(0, x), YSeries(1, x), sign: -1)
            : Upward(n, x, Hankel(0, x).Y, Hankel(1, x).Y, sign: -1);
    }

    private static bool IsBeyondSwinging(int n, double x) =>
        x > LargestPhase + (Math.PI * (n == 1 ? 0.75 : 0.25));

    private static double I(int n, double x)
    {
        if (x == 0)
            return n == 0 ? 1 : 0;

        // Excel gives up on every order as soon as the exponential overflows.
        if (double.IsInfinity(Math.Exp(x)))
            return double.PositiveInfinity;

        // The series of J with every sign positive: it never cancels and converges for any argument.
        double quarter = x * x / 4;
        double term = 1;
        double sum = 1;
        for (int k = 1; term > sum * 1e-17; k++)
        {
            term *= quarter / (k * ((double)n + k));
            sum += term;
        }

        return Scale(FirstTerm(n, x), sum);
    }

    private static double K(int n, double x)
    {
        if (x == 0)
            return double.PositiveInfinity;

        // From an argument of 745 on order 0 is zero to a double, and in Excel so are all the others.
        double first = KIntegral(0, x);
        return first == 0 ? 0 : Upward(n, x, first, KIntegral(1, x), sign: 1);
    }

    /// <summary>
    /// Goes up from orders 0 and 1 to <paramref name="n"/> by f(k+1) = 2k/x·f(k) ± f(k−1), or until
    /// the values leave the range of a double.
    /// </summary>
    private static double Upward(int n, double x, double first, double second, int sign)
    {
        if (n == 0)
            return first;

        double step = 2 / x;
        for (int k = 1; k < n && double.IsFinite(second); k++)
            (first, second) = (second, (k * step * second) + (sign * first));
        return second;
    }

    /// <summary>
    /// J for an order at or beyond its argument, where going up would only collect rounding errors:
    /// Miller's way down from an order far enough above for any start to do. The scale comes out
    /// at the end, from J₀ + 2·(J₂ + J₄ + …) = 1.
    /// </summary>
    private static double Downward(int n, double x)
    {
        // An upper bound of the logarithm. Without it the way down could begin at any order.
        double ratio = n / x;
        if (Math.Sqrt(((double)n * n) - (x * x)) - (n * Math.Acosh(ratio)) < Vanishing)
            return 0;

        const double Large = 1e250;
        double step = 2 / x;
        double above = 0;
        double current = 1;
        double sum = 0;
        double result = 0;
        for (int k = 2 * ((n + (int)Math.Sqrt(160.0 * n)) / 2); k > 0; k--)
        {
            (above, current) = (current, (k * step * current) - above);
            if (Math.Abs(current) > Large)
            {
                current /= Large;
                above /= Large;
                sum /= Large;
                result /= Large;
            }

            if (k - 1 == n)
                result = current;
            if (k % 2 == 1 && k > 1)
                sum += current;
        }

        return result / ((2 * sum) + current);
    }

    /// <summary>The logarithm of (x/2)ⁿ/n!, which every series begins with.</summary>
    private static double FirstTerm(int n, double x) =>
        n == 0 ? 0 : (n * Math.Log(x / 2)) - SpecialFunctions.LogGamma(n + 1.0);

    /// <summary>A sum times a power of e that may be too small for a double where the product is not.</summary>
    private static double Scale(double logarithm, double sum) => logarithm > -700
        ? Math.Exp(logarithm) * sum
        : Math.Exp(logarithm + Math.Log(sum));

    /// <summary>Σ (−1)ᵏ(x/2)^(n+2k)/(k!(n+k)!)</summary>
    private static double JSeries(int n, double x)
    {
        double quarter = x * x / 4;
        double term = 1;
        double sum = 1;
        for (int k = 1; Math.Abs(term) > Math.Abs(sum) * 1e-17; k++)
        {
            term *= -quarter / (k * ((double)n + k));
            sum += term;
        }

        return Math.Exp(FirstTerm(n, x)) * sum;
    }

    /// <summary>
    /// Y of order 0 or 1: (2/π)(ln(x/2)+γ)·Jₙ − (1/π)·Σ(−1)ᵏ(Hₖ+Hₙ₊ₖ)(x/2)^(n+2k)/(k!(n+k)!), less
    /// 2/(πx) for order 1.
    /// </summary>
    private static double YSeries(int n, double x)
    {
        double half = x / 2;
        double result = 2 / Math.PI * (Math.Log(half) + EulerGamma) * JSeries(n, x);
        if (n == 1)
            result -= 2 / Math.PI / x;

        double lower = 0;
        double upper = n;
        double term = n == 0 ? 1 : half;
        double sum = term * upper;
        double piece = 1;
        for (int k = 1; Math.Abs(piece) > (Math.Abs(sum) + Math.Abs(result)) * 1e-17; k++)
        {
            term *= -half * half / (k * ((double)n + k));
            lower += 1.0 / k;
            upper += 1.0 / (n + k);
            piece = term * (lower + upper);
            sum += piece;
        }

        return result - (sum / Math.PI);
    }

    /// <summary>
    /// K of order 0 or 1 as ∫₀^∞ e^(−x·cosh t)·cosh(nt) dt. On this integrand the trapezoidal rule
    /// is as good as exact while a step stays below its width.
    /// </summary>
    private static double KIntegral(int n, double x)
    {
        double step = Math.Min(1.0 / 16, 0.5 / Math.Sqrt(x));
        double term = 1;
        double sum = 0.5;
        for (int i = 1; term > sum * 1e-17; i++)
        {
            double t = i * step;
            double sinh = Math.Sinh(t / 2);
            term = Math.Exp(-2 * x * sinh * sinh) * Math.Cosh(n * t);
            sum += term;
        }

        return sum * step * Math.Exp(-x);
    }

    /// <summary>
    /// Hankel's expansion of J and Y of order 0 or 1: J is A·(P·cos ω − Q·sin ω) and Y is
    /// A·(P·sin ω + Q·cos ω) with ω = x − nπ/2 − π/4. The sums stop at their smallest term, which
    /// is how an asymptotic series is meant to be read.
    /// </summary>
    private static (double J, double Y) Hankel(int n, double x)
    {
        double mu = 4.0 * n * n;
        double p = 1;
        double q = 0;
        double term = 1;
        double previous = double.MaxValue;
        for (int k = 1; Math.Abs(term) > 1e-17; k++)
        {
            double odd = (2.0 * k) - 1;
            term *= (mu - (odd * odd)) / (k * 8 * x);
            if (Math.Abs(term) >= previous)
                break;

            previous = Math.Abs(term);
            switch (k % 4)
            {
                case 0: p += term; break;
                case 1: q += term; break;
                case 2: p -= term; break;
                default: q -= term; break;
            }
        }

        // Taking the phase apart keeps the digits of a large argument. Both parts lack a factor of
        // 1/√2, which has gone into the amplitude.
        (double sin, double cos) = Math.SinCos(x);
        (double cosine, double sine) = n == 0 ? (cos + sin, sin - cos) : (sin - cos, -(sin + cos));
        double amplitude = 1 / Math.Sqrt(Math.PI * x);
        return (amplitude * ((p * cosine) - (q * sine)), amplitude * ((p * sine) + (q * cosine)));
    }
}
