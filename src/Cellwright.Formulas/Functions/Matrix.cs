namespace Cellwright.Formulas.Functions;

/// <summary>
/// The square matrices of <c>MINVERSE</c> and <c>MDETERM</c>, both by way of the same
/// factorization into a lower and an upper triangle.
/// </summary>
/// <remarks>
/// The order of the operations is Excel's own, down to the last digit: of a matrix that is all but
/// singular the answer is nothing but rounding, and workbooks show it. That is also why nothing
/// here asks whether a matrix is singular enough. Excel inverts <c>{1,2,3;4,5,6;7,8,9}</c> into
/// numbers near 10¹⁶, and refuses only where a pivot comes out as zero.
/// </remarks>
internal static class Matrix
{
    /// <summary>Inverts a matrix, one column of the result at a time.</summary>
    /// <returns>False when a pivot comes out as zero.</returns>
    public static bool TryInvert(double[,] matrix, out double[,] inverse)
    {
        int size = matrix.GetLength(0);
        inverse = new double[size, size];
        var factors = (double[,])matrix.Clone();
        var rows = new int[size];
        if (Factor(factors, rows) == 0)
            return false;

        for (int column = 0; column < size; column++)
        {
            for (int i = 0; i < size; i++)
            {
                double sum = rows[i] == column ? 1 : 0;
                for (int j = 0; j < i; j++)
                    sum -= factors[i, j] * inverse[j, column];
                inverse[i, column] = sum;
            }

            for (int i = size - 1; i >= 0; i--)
            {
                double sum = inverse[i, column];
                for (int j = i + 1; j < size; j++)
                    sum -= factors[i, j] * inverse[j, column];
                inverse[i, column] = sum / factors[i, i];
            }
        }

        return true;
    }

    /// <summary>The product of the pivots, with the sign flipping on every row exchange.</summary>
    public static double Determinant(double[,] matrix)
    {
        var factors = (double[,])matrix.Clone();
        double result = Factor(factors, new int[matrix.GetLength(0)]);
        for (int i = 0; i < factors.GetLength(0) && result != 0; i++)
            result *= factors[i, i];

        return result;
    }

    /// <summary>
    /// Replaces a matrix by its two triangles, by Gaussian elimination with partial pivoting. The
    /// ones on the diagonal of the lower triangle are not stored.
    /// </summary>
    /// <param name="work">The matrix, and then its triangles.</param>
    /// <param name="rows">Which row of the matrix ended up where.</param>
    /// <returns>One or minus one by whether the rows were exchanged an even number of times, or zero at a zero pivot.</returns>
    private static int Factor(double[,] work, int[] rows)
    {
        int size = rows.Length;
        for (int i = 0; i < size; i++)
            rows[i] = i;

        int sign = 1;
        for (int column = 0; column < size; column++)
        {
            int pivot = column;
            for (int row = column + 1; row < size; row++)
            {
                if (Math.Abs(work[row, column]) > Math.Abs(work[pivot, column]))
                    pivot = row;
            }

            double lead = work[pivot, column];
            if (lead == 0)
                return 0;

            if (pivot != column)
            {
                for (int j = 0; j < size; j++)
                    (work[column, j], work[pivot, j]) = (work[pivot, j], work[column, j]);
                (rows[column], rows[pivot]) = (rows[pivot], rows[column]);
                sign = -sign;
            }

            for (int row = column + 1; row < size; row++)
            {
                double factor = work[row, column] / lead;
                work[row, column] = factor;
                if (factor == 0)
                    continue;

                for (int j = column + 1; j < size; j++)
                    work[row, j] -= factor * work[column, j];
            }
        }

        return sign;
    }
}
