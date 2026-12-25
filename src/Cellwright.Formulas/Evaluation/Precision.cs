using System.Globalization;
using Cellwright.Formulas.Functions;

namespace Cellwright.Formulas;

/// <summary>
/// What Excel does to a double besides computing with it. Measured with Excel 16.0 (build 20326);
/// docs/formulas.md says where each rule holds and where it does not.
/// </summary>
internal static class Precision
{
    private const double SmallestNormal = 2.2250738585072014E-308;

    /// <summary>How many binary places a sum has to lie below what it was taken from to count as nothing.</summary>
    private const int LostPlaces = 50;

    /// <summary>
    /// The first exponent that is no whole number to Excel. A power of it is not multiplied out, and
    /// one of a negative number is an error.
    /// </summary>
    private const double TooLargeExponent = uint.MaxValue;

    /// <summary>
    /// The outcome of a multiplication or a division, which Excel gives no digits below the smallest
    /// normal number. Other functions keep them: <c>=EXP(-710)</c> is shown as 0 and is more than 0.
    /// </summary>
    public static double Settle(double value) => IsLost(value) ? 0 : value;

    /// <summary>Whether a number is too small to divide by.</summary>
    public static bool IsLost(double value) => Math.Abs(value) < SmallestNormal;

    /// <summary>
    /// The outcome of the last addition or subtraction, which is zero when all but the last two or
    /// three binary digits cancelled: <c>=0.1+0.2-0.3</c> leaves 5.55E-17 in binary and 0 in a cell.
    /// </summary>
    /// <param name="left">What stood on the left of the operator: everything summed up before.</param>
    /// <param name="result">What came out.</param>
    public static double Clear(double left, double result) =>
        ExponentOf(left) - ExponentOf(result) >= LostPlaces ? 0 : result;

    // A zero has the lowest exponent there is, so nothing is ever cleared after one.
    private static int ExponentOf(double value) => (int)(BitConverter.DoubleToInt64Bits(value) >> 52) & 0x7FF;

    /// <summary>A sum as Excel rounds it, see <see cref="RoundTwice"/>.</summary>
    public static double Add(double x, double y)
    {
        double sum = x + y;
        double added = sum - x;
        return RoundTwice(sum, x - (sum - added) + (y - added));
    }

    /// <summary>A product as Excel rounds it, see <see cref="RoundTwice"/>.</summary>
    public static double Multiply(double x, double y)
    {
        double product = x * y;
        return RoundTwice(product, Math.FusedMultiplyAdd(x, y, -product));
    }

    /// <summary>A quotient as Excel rounds it, see <see cref="RoundTwice"/>.</summary>
    public static double Divide(double x, double y)
    {
        double quotient = x / y;
        return RoundTwice(quotient, Math.FusedMultiplyAdd(-quotient, y, x) / y);
    }

    /// <summary>
    /// Excel calculates with 64 binary digits and then rounds to the 53 of a double. The two make a
    /// difference where the first rounding ends in the middle between two numbers, of which the
    /// second takes the even one. One operation in some four thousand is like that, and among
    /// simple numbers more: <c>=1/SIN(PI()/6)</c> is 2, and rounded once it is 2.0000000000000004.
    /// </summary>
    /// <param name="rounded">The outcome rounded once.</param>
    /// <param name="rest">What the exact one is above that.</param>
    private static double RoundTwice(double rounded, double rest)
    {
        // A little more than the rest gets as far as the next number only from close to the middle.
        return rounded + (rest * (1 + (1.0 / 1024))) == rounded ? rounded : ToEven(rounded, rest);
    }

    private static double ToEven(double rounded, double rest)
    {
        // What is not finite counts as even too.
        if ((BitConverter.DoubleToInt64Bits(rounded) & 1) == 0)
            return rounded;

        double even = rest > 0 ? Math.BitIncrement(rounded) : Math.BitDecrement(rounded);
        double half = (even - rounded) / 2;
        return Math.Abs(rest - half) <= Math.Abs(half) / 2048 ? even : rounded;
    }

    /// <summary>
    /// <c>POWER</c> and the operator <c>^</c>. A negative base has a root where one over the exponent
    /// is an odd whole number in fifteen digits, as in <c>(-8)^(1/3)</c>. A square written with the
    /// operator keeps the smallest numbers, which every other whole power loses.
    /// </summary>
    public static CellValue Power(double x, double y, bool isOperator)
    {
        if (x == 0 && y <= 0)
            return CellValue.Error(y == 0 ? ExcelError.Number : ExcelError.DivisionByZero);

        double power;
        if (x < 0 && y != Math.Floor(y))
        {
            double root = Args.NormalizeStepCount(1 / y);
            if (Math.Abs(root) >= int.MaxValue || Math.Abs(root % 2) != 1)
                return CellValue.Error(ExcelError.Number);
            power = -Raise(-x, y);
        }
        else if (x < 0 && Math.Abs(y) >= TooLargeExponent)
        {
            return CellValue.Error(ExcelError.Number);
        }
        else
        {
            power = Raise(x, y);
        }

        if (double.IsInfinity(power))
            return CellValue.Error(y < 0 ? ExcelError.DivisionByZero : ExcelError.Number);
        return CellValue.Number(y == Math.Floor(y) && !(isOperator && y == 2) ? Settle(power) : power);
    }

    /// <summary>
    /// A power with the digits Excel gives it: a square root, a whole power multiplied out by
    /// squaring, and otherwise by way of the logarithm, each of the positive exponent. This is less
    /// exact than <see cref="Math.Pow"/>: in the last digits of an ordinary power, and in the
    /// eighth of <c>1.000000000815^8589934592</c>.
    /// </summary>
    /// <param name="x">The base. Below zero it has a power only where the exponent is a whole number.</param>
    /// <param name="y">The exponent.</param>
    public static double Raise(double x, double y)
    {
        double exponent = Math.Abs(y);
        double power = exponent == 0.5 ? Math.Sqrt(x)
            : exponent < TooLargeExponent && exponent == Math.Floor(exponent) ? MultiplyOut(x, (uint)exponent)
            : Math.Exp(Multiply(exponent, Math.Log(x)));
        return y < 0 ? Divide(1, power) : power;
    }

    private static double MultiplyOut(double x, uint exponent)
    {
        if (x == 10 && exponent < Tens.Powers.Length)
            return Tens.Powers[exponent];

        double power = 1;
        for (double square = x; ; square = Multiply(square, square))
        {
            if ((exponent & 1) != 0)
                power = Multiply(power, square);
            exponent >>= 1;
            if (exponent == 0)
                return power;
        }
    }

    /// <summary>The powers of ten, which Excel knows by heart. Those of minus ten it does not.</summary>
    private static class Tens
    {
        public static readonly double[] Powers =
            [.. Enumerable.Range(0, 309).Select(static n => double.Parse($"1E{n}", CultureInfo.InvariantCulture))];
    }
}
