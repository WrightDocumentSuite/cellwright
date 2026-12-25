namespace Cellwright.Formulas;

/// <summary>
/// The hyperbolic functions and their inverses by the formulas Excel uses, which were found by
/// comparing the last binary digit. They are the ones of a textbook and lose digits next to zero
/// and one, so <c>=ASINH(1E-10)</c> is 1.00000008269037E-10. Where Excel takes care of this,
/// .NET does here.
/// </summary>
internal static class Hyperbolic
{
    /// <summary>Below one Excel sums up a series.</summary>
    private const double SmallAngle = 1;
    private const double SmallTangent = 1e-4;

    /// <summary>From here on the smaller power of e is nothing to the larger one, and that is soon too large.</summary>
    private const double LargeAngle = 100;

    /// <summary>
    /// Excel puts the two powers of e together. Either of them is out of range a little before the
    /// function itself is, and then so is the sum.
    /// </summary>
    public static double Sinh(double x) =>
        Math.Abs(x) < SmallAngle ? Math.Sinh(x) : (Math.Exp(x) - Math.Exp(-x)) / 2;

    /// <inheritdoc cref="Sinh"/>
    public static double Cosh(double x) => (Math.Exp(x) + Math.Exp(-x)) / 2;

    public static double Tanh(double x) =>
        Math.Abs(x) is < SmallAngle or > LargeAngle ? Math.Tanh(x) : (Math.Exp(x) - Math.Exp(-x)) / (Math.Exp(x) + Math.Exp(-x));

    /// <summary>Out of range from where the square of <paramref name="x"/> is, as <see cref="Acosh"/> is too.</summary>
    public static double Asinh(double x)
    {
        double size = Math.Abs(x);
        return Math.CopySign(Math.Log(size + Math.Sqrt((size * size) + 1)), x);
    }

    public static double Acosh(double x) => Math.Log(x + Math.Sqrt((x * x) - 1));

    public static double Atanh(double x) => Math.Abs(x) < SmallTangent ? Math.Atanh(x) : Fisher(x);

    /// <summary><c>FISHER</c>, which is the same function without the care for small numbers.</summary>
    public static double Fisher(double x) => Math.Log((1 + x) / (1 - x)) / 2;

    /// <summary><c>FISHERINV</c>.</summary>
    public static double FisherInverse(double x)
    {
        double power = Math.Exp(2 * x);
        return double.IsInfinity(power) ? 1 : (power - 1) / (power + 1);
    }
}
