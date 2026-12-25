namespace Cellwright.Formulas.Functions;

/// <summary>
/// One side of a gamma or a beta distribution, whichever of the two the point leaves small enough
/// to be worked out directly. The other side is what is missing to one.
/// </summary>
/// <remarks>
/// <para>
/// Every continuous distribution in the catalog is one of these two in disguise, and a test
/// nearly always asks about a far tail. A tail taken as one minus the rest keeps no digits at
/// all below 1E-16, so both functions here say which side they have worked out.
/// </para>
/// <para>
/// The front factor <c>x^a e^-x / Γ(a)</c>, and its counterpart for the beta, is not formed from
/// logarithms of gamma functions: with ten thousand degrees of freedom those are numbers near
/// 100 000 that nearly cancel, and take five digits with them. Following C. Loader (<i>Fast and
/// Accurate Computation of Binomial Probabilities</i>, 2000), it is written with how far the point
/// lies from the middle, which is small when the factor is not.
/// </para>
/// </remarks>
internal readonly struct Tail
{
    private const double Tolerance = 1e-16;

    /// <summary>Past this, the expansion for large shapes is exact to the last digit and far shorter.</summary>
    private const double LargeGammaShape = 1e6;

    private const double LargeBetaShape = 1e9;

    /// <summary>
    /// The expansions below need about as many terms as the square root of the shape, so this is
    /// only what keeps a number that is not one from running for ever.
    /// </summary>
    private const int MostTerms = 1_000_000;

    private readonly double _scale;
    private readonly double _exponent;
    private readonly double _ratio;
    private readonly bool _isUpper;

    private Tail(double scale, double exponent, double ratio, bool isUpper)
    {
        _scale = scale;
        _exponent = exponent;
        _ratio = ratio;
        _isUpper = isUpper;
    }

    /// <summary>The share of the distribution below the point.</summary>
    public double Lower => _isUpper ? 1 - Known : Known;

    /// <summary>The share of the distribution above the point.</summary>
    public double Upper => _isUpper ? Known : 1 - Known;

    private double Known => Math.Min(1, _scale * _ratio * Math.Exp(_exponent));

    /// <summary>
    /// The gamma distribution with the given shape at <paramref name="x"/>, both above zero.
    /// </summary>
    public static Tail Gamma(double shape, double x)
    {
        (double scale, double exponent, double distance) = GammaFactor(shape, x);
        if (!double.IsFinite(distance))
            return new Tail(0, 0, 0, x > shape);
        if (shape >= LargeGammaShape)
            return LargeGamma(shape, x, scale, exponent, distance);

        // The series is short while x sits below the shape and long beyond it; the fraction for
        // the upper tail behaves the other way round.
        return x < shape + 1
            ? new Tail(scale, exponent, GammaSeries(shape, x) / shape, isUpper: false)
            : new Tail(scale, exponent, GammaFraction(shape, x), isUpper: true);
    }

    /// <summary>
    /// The height of a gamma curve, <c>x^a e^-x / Γ(a)</c> over a divisor, which for the height at
    /// the point is the point itself.
    /// </summary>
    public static double GammaHeight(double shape, double x, double divisor)
    {
        (double scale, double exponent, double distance) = GammaFactor(shape, x);
        return Height(scale, exponent, distance, divisor);
    }

    /// <summary>Beside zero the factor can be too small for a double where the height is not.</summary>
    private static double Height(double scale, double exponent, double distance, double divisor)
    {
        if (!double.IsFinite(distance))
            return 0;

        return exponent > -600
            ? scale * Math.Exp(exponent) / divisor
            : scale * Math.Exp(exponent - Math.Log(divisor));
    }

    private static (double Scale, double Exponent, double Distance) GammaFactor(double shape, double x)
    {
        double distance = shape * Deviation((x - shape) / shape, x / shape);
        return (Math.Sqrt(shape / (2 * Math.PI)), -SpecialFunctions.StirlingError(shape) - distance, distance);
    }

    /// <summary>
    /// The beta distribution at <paramref name="x"/>. The caller says what is missing to one and
    /// how far the point lies from the middle, because either, worked out here, could have lost
    /// the digits that matter.
    /// </summary>
    /// <param name="a">The first shape, above zero.</param>
    /// <param name="b">The second shape, above zero.</param>
    /// <param name="x">The point, above zero.</param>
    /// <param name="y"><c>1 − x</c>, above zero.</param>
    /// <param name="gap"><c>(a + b)x − a</c>, which is also <c>bx − ay</c>.</param>
    public static Tail Beta(double a, double b, double x, double y, double gap)
    {
        (double scale, double exponent, double distance) = BetaFactor(a, b, x, y, gap);
        if (!double.IsFinite(distance))
            return new Tail(0, 0, 0, gap > 0);
        if (Math.Min(a, b) >= LargeBetaShape)
            return LargeBeta(a, b, gap, scale, exponent, distance);

        // The fraction is quick on one side of the middle only, so the other side is reached by
        // looking at the distribution from its other end. With a shape below one that point is not
        // where the smaller side changes, and the smaller side is the one to have directly.
        bool isBelow = x < (a + 1) / (a + b + 2);
        if (b < 1 && gap < 0 && y > 0.01)
            isBelow = true;
        else if (a < 1 && gap > 0 && x > 0.01)
            isBelow = false;

        return isBelow
            ? new Tail(scale, exponent, BetaFraction(a, b, x, y, gap), isUpper: false)
            : new Tail(scale, exponent, BetaFraction(b, a, y, x, -gap), isUpper: true);
    }

    /// <summary>
    /// The height of a beta curve, <c>x^a y^b / B(a, b)</c> over a divisor, which for the height at
    /// the point is <c>xy</c>.
    /// </summary>
    public static double BetaHeight(double a, double b, double x, double y, double gap, double divisor)
    {
        (double scale, double exponent, double distance) = BetaFactor(a, b, x, y, gap);
        return Height(scale, exponent, distance, divisor);
    }

    /// <summary><c>bx − ay</c>, for a point that is only known by itself.</summary>
    public static double Gap(double a, double b, double x, double y)
    {
        double product = a * y;
        return Math.FusedMultiplyAdd(b, x, -product) - Math.FusedMultiplyAdd(a, y, -product);
    }

    private static (double Scale, double Exponent, double Distance) BetaFactor(
        double a, double b, double x, double y, double gap)
    {
        double all = a + b;
        double distance = (a * Deviation(gap / a, x * (all / a))) + (b * Deviation(-gap / b, y * (all / b)));
        double exponent = SpecialFunctions.StirlingError(all) - SpecialFunctions.StirlingError(a) -
            SpecialFunctions.StirlingError(b) - distance;
        return (Math.Sqrt(a / all * b / (2 * Math.PI)), exponent, distance);
    }

    /// <summary>
    /// The point of a gamma distribution that leaves <paramref name="share"/> on the side asked
    /// for. Zero where the point is too small for a double.
    /// </summary>
    public static double GammaPoint(double shape, double share, bool isUpper)
    {
        if (share > 0.5)
            (share, isUpper) = (1 - share, !isUpper);

        // Close to zero the share grows as a power of the point, and nowhere faster.
        double target = Math.Log(share);
        double least = isUpper ? 0 : Math.Exp((target + SpecialFunctions.LogGamma(shape + 1)) / shape);
        double x;
        if (shape >= 1)
            x = shape * Math.Exp((isUpper ? -1 : 1) * SpecialFunctions.NormalQuantile(share) / Math.Sqrt(shape));
        else
            x = isUpper ? 1 - target : least;

        for (int i = 0; i < MostSteps && x > 0; i++)
        {
            if (Gamma(shape, x).Approach(ref x, target, isUpper))
                break;
            x = Math.Max(x, least);
        }

        return x;
    }

    /// <summary>
    /// The point of a beta distribution that leaves <paramref name="share"/> on the side asked
    /// for, as the odds <c>x / (1 − x)</c>. Odds have room for a point beside either end.
    /// </summary>
    public static double BetaOdds(double a, double b, double share, bool isUpper)
    {
        if (share > 0.5)
            (share, isUpper) = (1 - share, !isUpper);
        // Seen from its other end the distribution has its shapes exchanged and its odds inverted.
        if (isUpper)
            return 1 / BetaOdds(b, a, share, isUpper: false);

        // Close to zero the share grows as a power of the odds, and nowhere faster.
        double target = Math.Log(share);
        double least = Math.Exp((target + SpecialFunctions.LogGamma(a + 1) + SpecialFunctions.LogGamma(b) -
            SpecialFunctions.LogGamma(a + b)) / a);
        double odds = a / b;
        if (a >= 1 && b >= 1)
            odds *= Math.Exp(SpecialFunctions.NormalQuantile(share) * Math.Sqrt((1 / a) + (1 / b)));

        for (int i = 0; i < MostSteps && odds > 0; i++)
        {
            double x = odds / (1 + odds);
            double y = 1 / (1 + odds);
            if (Beta(a, b, x, y, Gap(a, b, x, y)).Approach(ref odds, target, isUpper: false))
                break;
            odds = Math.Max(odds, least);
        }

        return odds;
    }

    private const int MostSteps = 200;

    /// <summary>
    /// One step of Newton's method over logarithms of both the point and the share, and whether it
    /// was the last. Seen so, either tail bends one way all along, which is why the method cannot
    /// miss: a step from the wrong side lands on the right one, and from there every step comes
    /// closer. What it can do is overshoot past the least number there is, so whoever takes the steps
    /// holds them above a point known to lie short of the answer.
    /// </summary>
    private bool Approach(ref double point, double target, bool isUpper)
    {
        double slope = 1 / _ratio;
        double logarithm = Math.Log(_scale * _ratio) + _exponent;
        if (isUpper != _isUpper)
        {
            double other = 1 - Known;
            slope = _scale * Math.Exp(_exponent) / other;
            logarithm = Math.Log(other);
        }

        double missing = target - logarithm;
        point *= Math.Exp((isUpper ? -missing : missing) / slope);

        // The next step would be about the square of this one.
        return !(Math.Abs(missing) > 1e-8);
    }

    /// <summary>
    /// <c>u − ln(1 + u)</c>, with all its digits where the two nearly cancel.
    /// </summary>
    /// <param name="u">How far a value lies from what was expected, against what was expected.</param>
    /// <param name="ratio"><c>1 + u</c>, which close to zero cannot be had from <paramref name="u"/>.</param>
    private static double Deviation(double u, double ratio)
    {
        if (!(Math.Abs(u) <= 0.4))
            return u - Math.Log(ratio);

        // The logarithm is 2(s + s³/3 + s⁵/5 + …), and u − 2s is us.
        double s = u / (2 + u);
        double square = s * s;
        double power = 2 * s * square;
        double sum = u * s;
        for (int k = 3; ; k += 2)
        {
            double next = sum - (power / k);
            if (next == sum)
                return sum;
            sum = next;
            power *= square;
        }
    }

    internal static double GammaSeries(double shape, double x)
    {
        double term = 1;
        double sum = 1;
        for (int i = 1; i < MostTerms; i++)
        {
            term *= x / (shape + i);
            sum += term;
            if (!(term > sum * Tolerance))
                break;
        }

        return sum;
    }

    /// <summary>The upper tail by the modified Lentz method, which evaluates the fraction forwards.</summary>
    internal static double GammaFraction(double shape, double x)
    {
        const double Tiny = 1e-300;
        double b = x - shape + 1;
        double c = 1 / Tiny;
        double d = 1 / b;
        double result = d;

        for (int i = 1; i < MostTerms; i++)
        {
            double a = -i * (i - shape);
            b += 2;
            d = (a * d) + b;
            if (Math.Abs(d) < Tiny)
                d = Tiny;
            c = b + (a / c);
            if (Math.Abs(c) < Tiny)
                c = Tiny;
            d = 1 / d;

            double step = d * c;
            result *= step;
            if (!(Math.Abs(step - 1) > Tolerance))
                break;
        }

        return result;
    }

    /// <summary>
    /// The lower tail of a beta distribution over its front factor, in the form A. R. DiDonato and
    /// A. H. Morris gave the fraction (1992). The textbook form begins with one minus a number that
    /// is all but one when a shape is large; this one asks for the gap instead.
    /// </summary>
    private static double BetaFraction(double a, double b, double x, double y, double gap)
    {
        const double Tiny = 1e-300;
        double first = a * (1 - gap) / (a + 1);
        double c = first;
        double d = 0;
        double result = first;

        for (double i = 1; i < MostTerms; i++)
        {
            double twice = a + (2 * i);
            double weight = i * (b - i) * x / (twice - 1);
            double above = (a + i - 1) * (a + b + i - 1) * x / (twice - 1) * weight;
            double below = i + weight + ((a + i) * (1 - gap + (i * (1 + y))) / (twice + 1));

            d = below + (above * d);
            if (Math.Abs(d) < Tiny)
                d = Tiny;
            d = 1 / d;
            c = below + (above / c);
            if (Math.Abs(c) < Tiny)
                c = Tiny;

            double step = c * d;
            result *= step;
            if (!(Math.Abs(step - 1) > Tolerance))
                break;
        }

        return 1 / result;
    }

    /// <summary>
    /// The gamma distribution with a large shape: a normal one and what separates the two, by the
    /// uniform expansion of N. M. Temme (1979). The coefficients are those of its first three
    /// terms, in powers of the distance <c>η</c> with <c>η²/2 = u − ln(1 + u)</c>.
    /// </summary>
    private static Tail LargeGamma(double shape, double x, double scale, double exponent, double distance)
    {
        double eta = Math.CopySign(Math.Sqrt(2 * distance / shape), x - shape);
        double first = SpecialFunctions.Polynomial(eta, GammaFirst);
        double second = SpecialFunctions.Polynomial(eta, GammaSecond);
        double third = SpecialFunctions.Polynomial(eta, GammaThird);
        return NearNormal(
            x > shape, first + ((second + (third / shape)) / shape), 1 / Math.Sqrt(2 * Math.PI * shape),
            scale, exponent, distance);
    }

    private static readonly double[] GammaFirst =
    [
        -1 / 3.0, 1 / 12.0, -2 / 135.0, 1 / 864.0, 3.527336860670194e-4, -1.787551440329218e-4,
        3.919263178522438e-5, -2.185448510679992e-6, -1.85406221071516e-6,
    ];

    private static readonly double[] GammaSecond =
        [-1 / 540.0, -1 / 288.0, 2.6455026455026454e-3, -9.902263374485596e-4, 2.0576131687242798e-4];

    private static readonly double[] GammaThird = [4.133597883597883e-3, -2.6813271604938273e-3];

    /// <summary>
    /// The beta distribution with both shapes large, by the same expansion. One term of it is
    /// enough: the next is smaller by the lesser of the shapes.
    /// </summary>
    private static Tail LargeBeta(double a, double b, double gap, double scale, double exponent, double distance)
    {
        double all = a + b;
        double p = a / all;
        double q = b / all;
        double spread = Math.Sqrt(p * q);
        double offset = gap / all / spread;
        double difference;
        if (Math.Abs(offset) < 1e-5)
        {
            // Both terms of the difference below grow without bound here, and their difference does not.
            double skew = 2 * (q - p) / (3 * spread);
            double flatness = (1 - (3 * p * q)) / (2 * p * q);
            difference = (skew / 2) + (offset * ((3 * skew * skew / 8) - (flatness / 2)));
        }
        else
        {
            difference = Math.CopySign(1 / Math.Sqrt(2 * distance / all), gap) - (1 / offset);
        }

        return NearNormal(gap > 0, -difference, 1 / Math.Sqrt(2 * Math.PI * all), scale, exponent, distance);
    }

    /// <summary>
    /// A distribution close to a normal one: its tail, and <paramref name="difference"/> times the
    /// height of the normal curve, which the upper tail has more and the lower one less.
    /// </summary>
    private static Tail NearNormal(
        bool isUpper, double difference, double height, double scale, double exponent, double distance)
    {
        if (distance > 800)
            return new Tail(0, 0, 0, isUpper);

        // Both are taken without the factor e^-distance they share, which may be too small to hold.
        double normal = distance < 1.5
            ? 0.5 * SpecialFunctions.UpperHalf(distance) * Math.Exp(distance)
            : 0.5 * Math.Sqrt(distance / Math.PI) * GammaFraction(0.5, distance);
        double share = normal + ((isUpper ? difference : -difference) * height);
        return new Tail(scale, exponent, share * Math.Exp(-distance - exponent) / scale, isUpper);
    }
}
