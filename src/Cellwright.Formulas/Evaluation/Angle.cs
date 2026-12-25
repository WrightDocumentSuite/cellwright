namespace Cellwright.Formulas;

/// <summary>
/// Sine, cosine and tangent as Excel has them. It takes whole quarter turns off an angle with a pi
/// of 64 binary digits, which is a little more than pi: <c>=SIN(PI())</c> is 1.22514845490862E-16
/// there, where the sine of that number is 1.22464679914735E-16. Close to a multiple of pi, and for
/// large angles, this shows in the first digits.
/// </summary>
/// <remarks>
/// What is left of the angle is exact, and its sine is worked out to some twenty digits and rounded
/// once, which gives Excel's answer to the last bit. <see cref="Math.Sin"/> is off by one now and
/// then, and not for the same angles on every system.
/// </remarks>
internal static class Angle
{
    /// <summary>From here on an angle has no digits left to tell where in the turn it is, and Excel refuses it.</summary>
    public const double TooLarge = 1 << 27;

    /// <summary>A quarter turn, of which <see cref="QuarterRest"/> are the last eleven binary digits.</summary>
    private const double Quarter = Math.PI / 2;
    private const double QuarterRest = 565.0 / (1L << 62) / 2;

    /// <summary>The first factors of the series are taken with all their digits.</summary>
    private static readonly Pair s_sixth = Pair.Reciprocal(-6);
    private static readonly Pair s_hundredTwentieth = Pair.Reciprocal(120);
    private static readonly Pair s_twentyFourth = Pair.Reciprocal(24);

    public static double Sin(double angle)
    {
        Pair rest = TakeQuarters(angle, out int quarters);
        double sine = ((quarters & 1) == 0 ? SineOf(rest) : CosineOf(rest)).Sum;
        return (quarters & 2) == 0 ? sine : -sine;
    }

    public static double Cos(double angle)
    {
        Pair rest = TakeQuarters(angle, out int quarters);
        double cosine = ((quarters & 1) == 0 ? CosineOf(rest) : SineOf(rest)).Sum;
        return ((quarters + 1) & 2) == 0 ? cosine : -cosine;
    }

    public static double Tan(double angle)
    {
        Pair rest = TakeQuarters(angle, out int quarters);
        return (quarters & 1) == 0
            ? Pair.Divide(SineOf(rest), CosineOf(rest))
            : -Pair.Divide(CosineOf(rest), SineOf(rest));
    }

    /// <summary>
    /// Takes quarter turns off an angle until less than half of one is left. No digit gets lost:
    /// there are fewer than 2^27 quarters, and their product with either part of one is exact.
    /// </summary>
    private static Pair TakeQuarters(double angle, out int quarters)
    {
        double count = Math.Round(angle / Quarter);
        quarters = (int)count;
        if (quarters == 0)
            return new Pair(angle, 0);

        double taken = count * Quarter;
        double lost = Math.FusedMultiplyAdd(count, Quarter, -taken);
        return Pair.Add(angle - taken - lost, -count * QuarterRest);
    }

    /// <summary><c>x − x³/3! + x⁵/5! − …</c></summary>
    private static Pair SineOf(Pair x)
    {
        Pair square = x * x;
        double z = square.High;
        double tail = z * (-1.0 / 5040 + (z * (1.0 / 362880 + (z * (-1.0 / 39916800 + (z * (1.0 / 6227020800 +
            (z * (-1.0 / 1307674368000 + (z * (1.0 / 355687428096000 - (z / 121645100408832000))))))))))));
        return x + (x * (square * (s_sixth + (square * (s_hundredTwentieth + new Pair(tail, 0))))));
    }

    /// <summary><c>1 − x²/2! + x⁴/4! − …</c></summary>
    private static Pair CosineOf(Pair x)
    {
        Pair square = x * x;
        double z = square.High;
        double tail = z * (-1.0 / 720 + (z * (1.0 / 40320 + (z * (-1.0 / 3628800 + (z * (1.0 / 479001600 +
            (z * (-1.0 / 87178291200 + (z * (1.0 / 20922789888000 - (z / 6402373705728000))))))))))));
        return Pair.One + (square * (new Pair(-0.5, 0) + (square * (s_twentyFourth + new Pair(tail, 0)))));
    }

    /// <summary>A number of twice the digits: a double, and another one for what it leaves over.</summary>
    private readonly record struct Pair(double High, double Low)
    {
        public static Pair One => new(1, 0);

        public double Sum => High + Low;

        public static Pair operator +(Pair left, Pair right)
        {
            Pair sum = Add(left.High, right.High);
            return Add(sum.High, sum.Low + left.Low + right.Low);
        }

        public static Pair operator *(Pair left, Pair right)
        {
            double product = left.High * right.High;
            double lost = Math.FusedMultiplyAdd(left.High, right.High, -product);
            return Add(product, lost + (left.High * right.Low) + (left.Low * right.High));
        }

        /// <summary>The sum of two numbers with nothing lost.</summary>
        public static Pair Add(double left, double right)
        {
            double sum = left + right;
            double added = sum - left;
            return new Pair(sum, left - (sum - added) + (right - added));
        }

        public static Pair Reciprocal(double number)
        {
            double high = 1 / number;
            return new Pair(high, Math.FusedMultiplyAdd(-high, number, 1) / number);
        }

        public static double Divide(Pair left, Pair right)
        {
            double quotient = left.High / right.High;
            double rest = Math.FusedMultiplyAdd(-quotient, right.High, left.High);
            return quotient + ((rest + left.Low - (quotient * right.Low)) / right.High);
        }
    }
}
