using System.Numerics;

namespace Cellwright.Formulas.Functions;

/// <summary>How strong each frequency of a series is, by the fast Fourier transform.</summary>
internal static class PowerSpectrum
{
    /// <summary>The power of the frequencies that go through the series once, twice and so on to every other value.</summary>
    public static double[] Of(double[] values)
    {
        Complex[] transformed = Transform([.. values.Select(static value => new Complex(value, 0))]);
        return [.. Enumerable.Range(1, values.Length / 2).Select(i => Power(transformed[i]))];
    }

    /// <summary>
    /// The mean product of the values some distance apart, next to that at no distance, for each
    /// distance there is.
    /// </summary>
    public static double[] Correlation(double[] values)
    {
        // With as many zeros behind it the series does not meet itself again.
        var padded = new Complex[BitOperations.RoundUpToPowerOf2((uint)values.Length * 2)];
        for (int i = 0; i < values.Length; i++)
            padded[i] = values[i];

        TransformPowerOfTwo(padded);
        for (int i = 0; i < padded.Length; i++)
            padded[i] = Power(padded[i]);

        // A series and its mirror image have the same power, so going back is going on.
        TransformPowerOfTwo(padded);
        double own = padded[0].Real / values.Length;
        var correlation = new double[values.Length];
        for (int i = 0; i < correlation.Length; i++)
            correlation[i] = padded[i].Real / (values.Length - i) / own;
        return correlation;
    }

    private static double Power(Complex value) => (value.Real * value.Real) + (value.Imaginary * value.Imaginary);

    /// <summary>
    /// The transform of a series of any length. By Bluestein's identity it is a convolution, which
    /// can be done at a length that is a power of two.
    /// </summary>
    private static Complex[] Transform(Complex[] values)
    {
        int count = values.Length;
        int size = (int)BitOperations.RoundUpToPowerOf2((uint)count * 2);
        var chirp = new Complex[count];
        var kernel = new Complex[size];
        var product = new Complex[size];
        for (int i = 0; i < count; i++)
        {
            chirp[i] = Complex.FromPolarCoordinates(1, -Math.PI * ((long)i * i % (2L * count)) / count);
            product[i] = values[i] * chirp[i];
            kernel[i] = kernel[(size - i) % size] = Complex.Conjugate(chirp[i]);
        }

        TransformPowerOfTwo(product);
        TransformPowerOfTwo(kernel);
        for (int i = 0; i < size; i++)
            product[i] = Complex.Conjugate(product[i] * kernel[i]);
        TransformPowerOfTwo(product);

        var result = new Complex[count];
        for (int i = 0; i < count; i++)
            result[i] = Complex.Conjugate(product[i]) / size * chirp[i];
        return result;
    }

    private static void TransformPowerOfTwo(Complex[] values)
    {
        int count = values.Length;
        for (int i = 1, reversed = 0; i < count; i++)
        {
            int bit = count >> 1;
            for (; (reversed & bit) != 0; bit >>= 1)
                reversed ^= bit;
            reversed ^= bit;
            if (i < reversed)
                (values[i], values[reversed]) = (values[reversed], values[i]);
        }

        var turns = new Complex[count / 2];
        for (int i = 0; i < turns.Length; i++)
            turns[i] = Complex.FromPolarCoordinates(1, -2 * Math.PI * i / count);

        for (int half = 1; half < count; half *= 2)
        {
            int step = count / (2 * half);
            for (int start = 0; start < count; start += 2 * half)
            {
                for (int i = 0; i < half; i++)
                {
                    Complex odd = values[start + half + i] * turns[i * step];
                    Complex even = values[start + i];
                    values[start + i] = even + odd;
                    values[start + half + i] = even - odd;
                }
            }
        }
    }
}
