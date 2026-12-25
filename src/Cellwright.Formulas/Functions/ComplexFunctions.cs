using System.Globalization;
using System.Numerics;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// Complex numbers the way the format sees them: pieces of text like <c>3+4i</c>. Every
/// function parses its arguments, computes on <see cref="Complex"/>, and renders back with
/// the suffix the input used — <c>i</c> and <c>j</c> never mix inside one call.
/// </summary>
internal static class ComplexFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("COMPLEX", 2, 3, Construct);
        builder.Add("IMREAL", 1, 1, (c, a) => Part(c, a, static z => z.Real));
        builder.Add("IMAGINARY", 1, 1, (c, a) => Part(c, a, static z => z.Imaginary));
        builder.Add("IMABS", 1, 1, (c, a) => Part(c, a, static z => z.Magnitude));
        builder.Add("IMARGUMENT", 1, 1, Argument);
        builder.Add("IMCONJUGATE", 1, 1, (c, a) => Map(c, a, Complex.Conjugate));
        builder.Add("IMSUM", 1, FunctionDefinition.Unlimited, (c, a) => Fold(c, a, static (x, y) => x + y));
        builder.Add("IMPRODUCT", 1, FunctionDefinition.Unlimited, (c, a) => Fold(c, a, static (x, y) => x * y));
        builder.Add("IMSUB", 2, 2, (c, a) => Combine(c, a, static (x, y) => x - y));
        builder.Add("IMDIV", 2, 2, Divide);
        builder.Add("IMPOWER", 2, 2, Power);
        builder.Add("IMSQRT", 1, 1, (c, a) => Map(c, a, Complex.Sqrt));
        builder.Add("IMEXP", 1, 1, (c, a) => Map(c, a, Exp));
        builder.Add("IMLN", 1, 1, (c, a) => MapNonZero(c, a, Complex.Log));
        builder.Add("IMLOG10", 1, 1, (c, a) => MapNonZero(c, a, static z => Complex.Log(z) / Math.Log(10)));
        builder.Add("IMLOG2", 1, 1, (c, a) => MapNonZero(c, a, static z => Complex.Log(z) / Math.Log(2)));
        builder.Add("IMSIN", 1, 1, (c, a) => Map(c, a, Sin));
        builder.Add("IMCOS", 1, 1, (c, a) => Map(c, a, Cos));
        builder.Add("IMTAN", 1, 1, (c, a) => Map(c, a, Tan));
        builder.Add("IMCOT", 1, 1, (c, a) => Map(c, a, Cot));
        builder.Add("IMSEC", 1, 1, (c, a) => Map(c, a, static z => Reciprocal(Cos(z), z.Imaginary)));
        builder.Add("IMCSC", 1, 1, (c, a) => Map(c, a, static z => Reciprocal(Sin(z), z.Imaginary)));
        builder.Add("IMSINH", 1, 1, (c, a) => Map(c, a, Sinh));
        builder.Add("IMCOSH", 1, 1, (c, a) => Map(c, a, Cosh));
        builder.Add("IMSECH", 1, 1, (c, a) => Map(c, a, static z => Reciprocal(Cosh(z), z.Real)));
        builder.Add("IMCSCH", 1, 1, (c, a) => Map(c, a, static z => Reciprocal(Sinh(z), z.Real)));
    }

    private static FormulaValue Construct(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double real, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double imaginary, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (args.Length > 2 && args[2].IsError)
            return args[2];

        string suffix = Args.Text(context, Args.At(args, 2));
        return suffix is "" or "i" or "j"
            ? FormulaValue.Text(Render(new Complex(real, imaginary), suffix.Length > 0 ? suffix[0] : 'i'))
            : FormulaValue.Error(ExcelError.Value);
    }

    private static FormulaValue Part(EvalContext context, ReadOnlySpan<FormulaValue> args, Func<Complex, double> part)
    {
        if (!TryParse(context, args[0], out Complex z, out _, out CellValue error))
            return FormulaValue.Scalar(error);

        return FormulaValue.Number(part(z));
    }

    private static FormulaValue Argument(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryParse(context, args[0], out Complex z, out _, out CellValue error))
            return FormulaValue.Scalar(error);
        if (z == Complex.Zero)
            return FormulaValue.Error(ExcelError.DivisionByZero);

        return FormulaValue.Number(z.Phase);
    }

    private static FormulaValue Map(EvalContext context, ReadOnlySpan<FormulaValue> args, Func<Complex, Complex> map)
    {
        if (!TryParse(context, args[0], out Complex z, out char suffix, out CellValue error))
            return FormulaValue.Scalar(error);

        return Wrap(map(z), suffix);
    }

    private static FormulaValue MapNonZero(EvalContext context, ReadOnlySpan<FormulaValue> args, Func<Complex, Complex> map)
    {
        if (!TryParse(context, args[0], out Complex z, out char suffix, out CellValue error))
            return FormulaValue.Scalar(error);
        if (z == Complex.Zero)
            return FormulaValue.Error(ExcelError.Number);

        return Wrap(map(z), suffix);
    }

    /// <summary><c>IMSUM</c> and <c>IMPRODUCT</c>. An empty cell is a zero, an argument left out is nothing.</summary>
    private static FormulaValue Fold(
        EvalContext context, ReadOnlySpan<FormulaValue> args, Func<Complex, Complex, Complex> fold)
    {
        Complex? accumulated = null;
        char suffix = '\0';
        foreach (ref readonly FormulaValue arg in args)
        {
            if (arg.IsOmitted)
                continue;

            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                CellValue value = values.Current;
                if (value.IsError)
                    return FormulaValue.Scalar(value);
                if (value.IsBoolean)
                    return FormulaValue.Error(ExcelError.Value);
                if (!TryParseValue(value, out Complex z, out char seen))
                    return FormulaValue.Error(ExcelError.Number);
                if (!Blend(ref suffix, seen))
                    return FormulaValue.Error(ExcelError.Value);

                for (int left = z == Complex.Zero ? 1 : values.Weight; left > 0; left--)
                    accumulated = accumulated is { } sum ? fold(sum, z) : z;
            }
        }

        return accumulated is { } result ? Wrap(result, suffix) : FormulaValue.Error(ExcelError.Value);
    }

    private static FormulaValue Combine(
        EvalContext context, ReadOnlySpan<FormulaValue> args, Func<Complex, Complex, Complex> combine)
    {
        if (!TryParse(context, args[0], out Complex x, out char first, out CellValue error) ||
            !TryParse(context, args[1], out Complex y, out char second, out error))
        {
            return FormulaValue.Scalar(error);
        }

        char suffix = '\0';
        if (!Blend(ref suffix, first) || !Blend(ref suffix, second))
            return FormulaValue.Error(ExcelError.Number);

        return Wrap(combine(x, y), suffix);
    }

    private static FormulaValue Divide(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryParse(context, args[0], out Complex x, out char first, out CellValue error) ||
            !TryParse(context, args[1], out Complex y, out char second, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (y == Complex.Zero)
            return FormulaValue.Error(ExcelError.Number);

        char suffix = '\0';
        if (!Blend(ref suffix, first) || !Blend(ref suffix, second))
            return FormulaValue.Error(ExcelError.Value);

        return Wrap(x / y, suffix);
    }

    private static FormulaValue Power(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryParse(context, args[0], out Complex z, out char suffix, out CellValue error))
            return FormulaValue.Scalar(error);
        if (!Args.TryNumber(context, args[1], out double exponent, out CellValue bad))
            return FormulaValue.Scalar(bad);
        if (z == Complex.Zero && exponent <= 0)
            return FormulaValue.Error(ExcelError.Number);

        return Wrap(Complex.Pow(z, exponent), suffix);
    }

    // The functions of an angle are put together from those of its two parts, so that they have the
    // sine and the cosine of Excel, and an angle that is too large for these is refused here as well.
    private static Complex Exp(Complex z)
    {
        (double sin, double cos) = Turn(z.Imaginary);
        double size = Math.Exp(z.Real);
        return new Complex(size * cos, size * sin);
    }

    private static Complex Sin(Complex z)
    {
        (double sin, double cos) = Turn(z.Real);
        (double sinh, double cosh) = Grow(z.Imaginary);
        return new Complex(sin * cosh, cos * sinh);
    }

    private static Complex Cos(Complex z)
    {
        (double sin, double cos) = Turn(z.Real);
        (double sinh, double cosh) = Grow(z.Imaginary);
        return new Complex(cos * cosh, -sin * sinh);
    }

    private static Complex Sinh(Complex z)
    {
        (double sin, double cos) = Turn(z.Imaginary);
        (double sinh, double cosh) = Grow(z.Real);
        return new Complex(sinh * cos, cosh * sin);
    }

    private static Complex Cosh(Complex z)
    {
        (double sin, double cos) = Turn(z.Imaginary);
        (double sinh, double cosh) = Grow(z.Real);
        return new Complex(cosh * cos, sinh * sin);
    }

    private static Complex Tan(Complex z)
    {
        if (Math.Abs(z.Imaginary) > LargestExponent / 2)
            return new Complex(0, Math.Sign(z.Imaginary));

        (double sin, double cos) = Turn(z.Real);
        double height = Math.Sinh(z.Imaginary);
        double divisor = (cos * cos) + (height * height);
        return new Complex(sin * cos / divisor, height * Math.Cosh(z.Imaginary) / divisor);
    }

    private static Complex Cot(Complex z)
    {
        if (z.Imaginary == 0)
            return new Complex(1 / Tan(z).Real, 0);
        if (Math.Abs(z.Imaginary) > LargestExponent / 2)
            return new Complex(0, -Math.Sign(z.Imaginary));

        (double sin, double cos) = Turn(z.Real);
        double height = Math.Sinh(z.Imaginary);
        double divisor = (sin * sin) + (height * height);
        return new Complex(sin * cos / divisor, -height * Math.Cosh(z.Imaginary) / divisor);
    }

    /// <summary>One divided by a sine or a cosine, which is nothing where that is out of range.</summary>
    /// <param name="value">What to divide by.</param>
    /// <param name="exponent">The part of the argument the value grows with exponentially.</param>
    private static Complex Reciprocal(Complex value, double exponent) =>
        Math.Abs(exponent) > LargestExponent ? Complex.Zero : 1 / value;

    private static (double Sin, double Cos) Turn(double angle) => Math.Abs(angle) < Angle.TooLarge
        ? (Angle.Sin(angle), Angle.Cos(angle))
        : (double.NaN, double.NaN);

    private static (double Sinh, double Cosh) Grow(double exponent) => Math.Abs(exponent) <= LargestExponent
        ? (Math.Sinh(exponent), Math.Cosh(exponent))
        : (double.NaN, double.NaN);

    /// <summary>The largest power of e that is a number.</summary>
    private const double LargestExponent = 709.78;

    /// <summary>
    /// Two suffixes agree when equal or when one side never named one — a bare real number
    /// takes whichever letter its neighbours use. Naming both letters in one call refuses.
    /// </summary>
    private static bool Blend(ref char suffix, char seen)
    {
        if (seen == '\0')
            return true;
        if (suffix == '\0')
        {
            suffix = seen;
            return true;
        }

        return suffix == seen;
    }

    private static FormulaValue Wrap(Complex z, char suffix)
    {
        if (double.IsNaN(z.Real) || double.IsInfinity(z.Real) ||
            double.IsNaN(z.Imaginary) || double.IsInfinity(z.Imaginary))
        {
            return FormulaValue.Error(ExcelError.Number);
        }

        return FormulaValue.Text(Render(z, suffix == '\0' ? 'i' : suffix));
    }

    private static bool TryParse(
        EvalContext context, in FormulaValue argument, out Complex value, out char suffix, out CellValue error)
    {
        CellValue scalar = Operators.Dereference(argument, context);
        if (scalar.IsError)
        {
            value = default;
            suffix = '\0';
            error = scalar;
            return false;
        }

        if (TryParseValue(scalar, out value, out suffix))
        {
            error = CellValue.Blank;
            return true;
        }

        error = CellValue.Error(scalar.IsBoolean ? ExcelError.Value : ExcelError.Number);
        return false;
    }

    /// <summary>Reads a complex value from a cell: a plain number, or text like <c>-3.5+2e2j</c>.</summary>
    private static bool TryParseValue(in CellValue scalar, out Complex value, out char suffix)
    {
        value = default;
        suffix = '\0';
        if (scalar.Kind == CellValueKind.Number)
        {
            value = new Complex(scalar.GetNumber(), 0);
            return true;
        }

        if (scalar.IsBlank)
            return true;
        if (!scalar.IsText)
            return false;

        string text = scalar.GetText().Trim();
        if (text.Length == 0)
            return false;

        char last = text[^1];
        bool isReal = last is not ('i' or 'j');
        string body = isReal ? text : text[..^1];

        // The split between the real and the imaginary part is the first sign that neither
        // starts the text nor follows an exponent marker. The imaginary part may have another.
        int split = -1;
        for (int i = 1; i < body.Length && split < 0; i++)
        {
            if (body[i] is '+' or '-' && body[i - 1] is not ('e' or 'E'))
                split = i;
        }

        // Where such a sign separates two parts, the second has to be imaginary: 1-2 is no date here.
        if (isReal)
        {
            if (split > 0 || !TryParsePart(text, out double real))
                return false;
            value = new Complex(real, 0);
            return true;
        }

        suffix = last;
        double realPart = 0;
        if (split > 0 && !TryParsePart(body[..split], out realPart))
            return false;

        string imaginaryText = split < 0 ? body : body[split..];
        double imaginary = imaginaryText is "" or "+" ? 1 : -1;
        if (imaginaryText is not ("" or "+" or "-"))
        {
            // Behind the sign between the parts stands a number with or without its own.
            bool isNegative = split > 0 && body[split] == '-';
            if (!TryParsePart(split > 0 ? imaginaryText[1..] : imaginaryText, out imaginary))
                return false;
            imaginary = isNegative ? -imaginary : imaginary;
        }

        value = new Complex(realPart, imaginary);
        return true;
    }

    // Each part is read like any other text that stands for a number, 3% and (3) included.
    private static bool TryParsePart(string text, out double part) =>
        NumberText.TryRead(text, ExcelDateSystem.Date1900, out part);

    /// <summary>Writes a complex value the way Excel spells one: <c>3-4i</c>, <c>i</c>, <c>0</c>.</summary>
    internal static string Render(Complex z, char suffix)
    {
        string real = Number(z.Real);
        if (z.Imaginary == 0)
            return real;

        string imaginary = z.Imaginary switch
        {
            1 => "",
            -1 => "-",
            _ => Number(z.Imaginary),
        };

        if (z.Real == 0)
            return imaginary + suffix;

        string sign = z.Imaginary > 0 && imaginary.Length > 0 && imaginary[0] != '-' ? "+" : imaginary.Length == 0 ? "+" : "";
        return real + sign + imaginary + suffix;
    }

    /// <summary>One part of a complex number. Adding zero takes off the sign a product can leave on one.</summary>
    private static string Number(double value) => Coercion.FormatNumber(value + 0.0, room: 21);
}
