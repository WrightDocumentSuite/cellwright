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

    /// <summary>From this exponent on Excel no longer tells whether a power of a negative number is positive.</summary>
    private const double MaxExponentOfNegative = 4294967296;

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

    /// <summary>
    /// <c>POWER</c> and the operator <c>^</c>. A negative base has a root where one over the exponent
    /// is an odd whole number in fifteen digits, as in <c>(-8)^(1/3)</c>. A whole power is multiplied
    /// out, except for a square written with the operator, which shows only in the smallest numbers.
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
            power = -Math.Pow(-x, y);
        }
        else if (x < 0 && Math.Abs(y) >= MaxExponentOfNegative)
        {
            return CellValue.Error(ExcelError.Number);
        }
        else
        {
            power = Math.Pow(x, y);
        }

        if (double.IsInfinity(power))
            return CellValue.Error(y < 0 ? ExcelError.DivisionByZero : ExcelError.Number);
        return CellValue.Number(y == Math.Floor(y) && !(isOperator && y == 2) ? Settle(power) : power);
    }
}
