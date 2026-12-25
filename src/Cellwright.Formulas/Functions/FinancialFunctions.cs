namespace Cellwright.Formulas.Functions;

/// <summary>
/// The annuity family and the two discounted cash flow functions.
/// </summary>
/// <remarks>
/// Seven of the nine are rearrangements of a single identity — see <see cref="Balance"/> — so
/// they share its wording rather than each spelling out its own compounding. The two that
/// cannot be rearranged, <c>RATE</c> and <c>IRR</c>, hand the same identity to
/// <see cref="RateSolver"/> and let it search.
/// </remarks>
internal static class FinancialFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("PMT", 3, 5, Pmt);
        builder.Add("PV", 3, 5, Pv);
        builder.Add("FV", 3, 5, Fv);
        builder.Add("NPER", 3, 5, Nper);
        builder.Add("IPMT", 4, 6, (c, a) => Part(c, a, principal: false));
        builder.Add("PPMT", 4, 6, (c, a) => Part(c, a, principal: true));
        builder.Add("RATE", 3, 6, Rate);
        builder.Add("NPV", 2, FunctionDefinition.Unlimited, Npv, wantsRawReferences: true);
        builder.Add("IRR", 1, 2, Irr, wantsRawReferences: true);
        builder.Add("RRI", 3, 3, GrowthRate);
        builder.Add("PDURATION", 3, 3, GrowthPeriods);
    }

    /// <summary><c>RRI(periods, pv, fv)</c>: the rate at which one amount grows into another.</summary>
    private static FormulaValue GrowthRate(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double nper, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double pv, out error) ||
            !Args.TryNumber(context, args[2], out double fv, out error))
        {
            return FormulaValue.Scalar(error);
        }

        // Fewer periods than a number has digits for are none to divide by.
        if (nper != 0 && Precision.IsLost(nper))
            return FormulaValue.Error(ExcelError.DivisionByZero);
        if (nper <= 0 || (fv != 0 && (pv == 0 || pv < 0 != fv < 0)))
            return FormulaValue.Error(ExcelError.Number);
        return pv == 0 ? FormulaValue.Number(0) : Finite(Precision.Raise(fv / pv, 1 / nper) - 1);
    }

    /// <summary><c>PDURATION(rate, pv, fv)</c>: how many periods one amount takes to grow into another.</summary>
    private static FormulaValue GrowthPeriods(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double rate, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double pv, out error) ||
            !Args.TryNumber(context, args[2], out double fv, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if ((rate <= 0 && (rate == 0 || !Precision.IsLost(rate))) || pv <= 0 || fv <= 0)
            return FormulaValue.Error(ExcelError.Number);

        double growth = Math.Log(1 + rate);
        return growth == 0
            ? FormulaValue.Error(ExcelError.DivisionByZero)
            : Finite((Math.Log(fv) - Math.Log(pv)) / growth);
    }

    /// <summary>
    /// What the account holds after <paramref name="nper"/> periods, before the sign is flipped
    /// to the answer's point of view: <c>pv·(1+r)^n + pmt·(1+r·type)·((1+r)^n − 1)/r</c>. At a
    /// rate of zero the compounding vanishes and the money simply piles up. A
    /// <paramref name="type"/> of 1 says each payment falls at the start of its period rather
    /// than the end.
    /// </summary>
    private static double Balance(double rate, double nper, double pmt, double pv, double type)
    {
        if (rate == 0)
            return pv + (pmt * nper);

        double growth = Precision.Raise(1 + rate, nper);
        return (pv * growth) + (pmt * Annuity(rate, growth, type));
    }

    /// <summary>Worth of a stream of one-unit payments over the same periods.</summary>
    private static double Annuity(double rate, double growth, double type) =>
        (1 + (rate * type)) * (growth - 1) / rate;

    private static FormulaValue Pmt(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<double> a = stackalloc double[5];
        if (!ReadNumbers(context, args, a, out CellValue error))
            return FormulaValue.Scalar(error);

        return Finite(Payment(a[0], a[1], a[2], a[3], a[4]));
    }

    /// <summary>
    /// Solves the identity for the payment: <c>PMT(rate, nper, pv, fv, type)</c>. Not a number
    /// where there is none.
    /// </summary>
    public static double Payment(double rate, double nper, double pv, double fv, double type) =>
        rate == 0 ? -(pv + fv) / nper : new Loan(rate, nper, pv, fv, type).Payment;

    /// <summary>The identity solved for one payment and for the two parts it splits into.</summary>
    /// <remarks>
    /// Over a long term the growth leaves the range of a number, and at a rate close to zero its
    /// difference to one is all there is. So each power comes from the logarithm of the growth and
    /// is written to stay below one: counted back from the last payment while money grows, on from
    /// the first one while a rate below zero makes it shrink. Neither part is taken as the
    /// difference of two amounts: far below zero these agree in all of their digits.
    /// </remarks>
    private readonly struct Loan
    {
        private readonly double _nper;
        private readonly double _total;
        private readonly double _near;
        private readonly double _far;
        private readonly double _share;
        private readonly double _decay;
        private readonly bool _shrinks;

        public Loan(double rate, double nper, double pv, double fv, double type)
        {
            double growth = rate > -1 ? SpecialFunctions.LogOnePlus(rate) : double.NaN;
            _nper = nper;
            _total = pv + fv;
            _shrinks = nper * growth < 0;
            _decay = _shrinks ? growth : -growth;
            (_near, _far) = _shrinks ? (fv, pv) : (pv, fv);
            _share = (_shrinks ? -rate : rate) / (SpecialFunctions.ExpMinusOne(nper * _decay) * (1 + (rate * type)));

            // Excel divides by the growth and starts with the sum of both amounts. Where one of
            // them is no number any more, it has no answer.
            if (double.IsInfinity(Math.Exp(-nper * growth)) || double.IsInfinity(_total))
                _share = double.NaN;
        }

        /// <summary>Whether there is a payment at all.</summary>
        public bool HasPayment => !double.IsNaN(_share);

        /// <summary>One payment.</summary>
        public double Payment => _share * (_near + (_far * Math.Exp(_nper * _decay)));

        /// <summary>What the payment of a period takes off the debt.</summary>
        public double Principal(double period) =>
            _share * _total * Math.Exp((_shrinks ? period - 1 : _nper - period + 1) * _decay);

        /// <summary>What the payment of a period leaves to the interest.</summary>
        public double Interest(double period)
        {
            double before = (period - 1) * _decay;
            double after = (_nper - period + 1) * _decay;
            (double near, double far) = _shrinks ? (before, after) : (after, before);
            return _share * ((_far * Math.Exp(near) * SpecialFunctions.ExpMinusOne(far)) - (_near * SpecialFunctions.ExpMinusOne(near)));
        }
    }

    private static FormulaValue Pv(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<double> a = stackalloc double[5];
        if (!ReadNumbers(context, args, a, out CellValue error))
            return FormulaValue.Scalar(error);

        double rate = a[0], nper = a[1], pmt = a[2], fv = a[3], type = a[4];
        if (rate == 0)
            return Finite(-(fv + (pmt * nper)));

        double growth = Precision.Raise(1 + rate, nper);
        return growth == 0
            ? FormulaValue.Error(ExcelError.DivisionByZero)
            : Finite(-(fv + (pmt * Annuity(rate, growth, type))) / growth);
    }

    private static FormulaValue Fv(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<double> a = stackalloc double[5];
        if (!ReadNumbers(context, args, a, out CellValue error))
            return FormulaValue.Scalar(error);

        return Finite(-Balance(a[0], a[1], a[2], a[3], a[4]));
    }

    /// <summary>
    /// <c>NPER(rate, pmt, pv, fv, type)</c>. Collecting the compounding on one side turns the
    /// identity into <c>(1+r)^n = (a − fv)/(pv + a)</c>, which a logarithm undoes; a ratio at or
    /// below zero means the payments never reach the target and there is no such term.
    /// </summary>
    private static FormulaValue Nper(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<double> a = stackalloc double[5];
        if (!ReadNumbers(context, args, a, out CellValue error))
            return FormulaValue.Scalar(error);

        double rate = a[0], pmt = a[1], pv = a[2], fv = a[3], type = a[4];
        if (rate == 0)
            return pmt == 0 ? FormulaValue.Error(ExcelError.Number) : Finite(-(pv + fv) / pmt);

        double annuity = pmt * (1 + (rate * type)) / rate;
        double denominator = pv + annuity;
        if (denominator == 0)
            return FormulaValue.Error(ExcelError.Number);

        double ratio = (annuity - fv) / denominator;
        return ratio <= 0 ? FormulaValue.Error(ExcelError.Number) : Finite(Math.Log(ratio) / Math.Log(1 + rate));
    }

    /// <summary>
    /// <c>IPMT</c> and <c>PPMT</c>: how one payment splits between interest and principal.
    /// </summary>
    private static FormulaValue Part(EvalContext context, ReadOnlySpan<FormulaValue> args, bool principal)
    {
        Span<double> a = stackalloc double[6];
        if (!ReadNumbers(context, args, a, out CellValue error))
            return FormulaValue.Scalar(error);

        double rate = a[0], per = a[1], nper = a[2], pv = a[3], fv = a[4], type = a[5];
        if (rate <= -1 || per < 1 || per >= nper + 1)
            return FormulaValue.Error(ExcelError.Number);

        // Paid at the start, the first payment is all principal: nothing has earned interest yet.
        if (per == 1 && type == 1)
            return principal ? Finite(Payment(rate, nper, pv, fv, type)) : FormulaValue.Number(0);
        if (double.IsInfinity(pv + fv))
            return FormulaValue.Error(ExcelError.Number);
        if (rate == 0)
            return principal ? Finite(Payment(rate, nper, pv, fv, type)) : FormulaValue.Number(0);

        var loan = new Loan(rate, nper, pv, fv, type);
        if (principal || !loan.HasPayment)
            return Finite(loan.Principal(per));

        // The first interest is known without the rest: all that was borrowed earns it.
        return Finite(per == 1 ? -pv * rate : loan.Interest(per));
    }

    private static FormulaValue Rate(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Span<double> a = stackalloc double[5];
        if (!ReadNumbers(context, args, a, out CellValue error))
            return FormulaValue.Scalar(error);

        double guess = 0.1;
        if (Args.IsGiven(args, 5) && !Args.TryNumber(context, args[5], out guess, out error))
            return FormulaValue.Scalar(error);

        double nper = a[0], pmt = a[1], pv = a[2], fv = a[3], type = a[4];
        if (guess <= -1)
            return FormulaValue.Error(ExcelError.Value);
        if (nper <= 0)
            return FormulaValue.Error(ExcelError.Number);

        return RateSolver.Solve(rate => Balance(rate, nper, pmt, pv, type) + fv, guess);
    }

    /// <summary>
    /// <c>NPV(rate, …)</c> discounts each amount by the period it falls in, counting from one.
    /// Values a range cannot offer a number for are passed over rather than counted as zero, so
    /// a gap in the column does not silently push every later amount a period further out.
    /// </summary>
    private static FormulaValue Npv(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double rate, out CellValue error))
            return FormulaValue.Scalar(error);
        if (rate == -1)
            return FormulaValue.Error(ExcelError.DivisionByZero);

        // The discount may leave the numbers behind at the last amount, but not before one more:
        // over that many years there is nothing to divide by.
        double total = 0;
        double discount = 1;
        bool isLost = false;
        foreach (ref readonly FormulaValue arg in args[1..])
        {
            var values = new ArgumentValues(arg, context);
            while (values.MoveNext())
            {
                if (!Aggregates.TryNumeric(values.Current, values.FromRange, context, out double amount, out error))
                {
                    if (error.IsError)
                        return FormulaValue.Scalar(error);
                    continue;
                }

                for (int left = values.Weight; left > 0 && !isLost; left--)
                {
                    isLost = double.IsInfinity(discount);
                    discount *= 1 + rate;
                    isLost |= discount == 0;
                    total += amount / discount;
                }
            }
        }

        return isLost ? FormulaValue.Error(ExcelError.DivisionByZero) : Finite(total);
    }

    /// <summary>
    /// <c>IRR(values, [guess])</c>: the rate at which the flows come to nothing. Unlike
    /// <c>NPV</c> the first amount sits at period zero, which is why an outlay belongs in the
    /// range rather than in front of it. Whatever error stands among the flows, the answer is
    /// <c>#VALUE!</c>. Without money going both ways there is no such rate.
    /// </summary>
    private static FormulaValue Irr(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double guess = 0.1;
        if (Args.IsGiven(args, 1) && !Args.TryNumber(context, args[1], out guess, out CellValue error))
            return FormulaValue.Scalar(error);
        if (guess <= -1)
            return FormulaValue.Error(ExcelError.Value);

        var flows = new List<double>();
        foreach (CellValue value in new ArgumentValues(args[0], context))
        {
            if (value.IsError)
                return FormulaValue.Error(ExcelError.Value);
            if (Aggregates.TryNumeric(value, fromRange: true, context, out double amount, out _))
                flows.Add(amount);
        }

        if (!flows.Exists(static flow => flow > 0) || !flows.Exists(static flow => flow < 0))
            return FormulaValue.Error(ExcelError.Number);

        // Periods before the first amount change no root, but with them any rate that is large
        // enough brings the flows to nearly nothing.
        double[] amounts = [.. flows.SkipWhile(static flow => flow == 0)];
        return RateSolver.Solve(rate => PresentValue(amounts, rate), guess);
    }

    /// <summary>Worth of a series whose first amount falls at period zero.</summary>
    private static double PresentValue(double[] flows, double rate)
    {
        if (rate <= -1)
            return double.NaN;

        double total = 0;
        double discount = 1;
        foreach (double flow in flows)
        {
            total += flow / discount;
            discount *= 1 + rate;
        }

        return total;
    }

    /// <summary>
    /// Reads the arguments as numbers, defaulting the optional trailing ones to zero. The last
    /// is the type, and to Excel whatever is not zero means the start of the period.
    /// </summary>
    private static bool ReadNumbers(
        EvalContext context, ReadOnlySpan<FormulaValue> args, Span<double> numbers, out CellValue error)
    {
        error = CellValue.Blank;
        for (int i = 0; i < numbers.Length; i++)
        {
            if (i >= args.Length || args[i].IsBlank)
            {
                numbers[i] = 0;
                continue;
            }

            if (!Args.TryNumber(context, args[i], out double number, out error))
                return false;

            numbers[i] = number;
        }

        numbers[^1] = numbers[^1] == 0 ? 0 : 1;
        return true;
    }

    /// <summary>A result that ran off the end of the number line is <c>#NUM!</c>, not infinity.</summary>
    internal static FormulaValue Finite(double value) =>
        double.IsNaN(value) || double.IsInfinity(value)
            ? FormulaValue.Error(ExcelError.Number)
            : FormulaValue.Number(value);
}
