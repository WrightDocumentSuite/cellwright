namespace Cellwright.Formulas.Functions;

/// <summary>
/// The financial functions that need no coupon calendar: rate conversions, the cumulative
/// halves of an annuity, the dollar-fraction pair, a variable declining balance and the two
/// French depreciations.
/// </summary>
internal static class AnnualRateFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("EFFECT", 2, 2, Effect);
        builder.Add("NOMINAL", 2, 2, Nominal);
        builder.Add("CUMIPMT", 6, 6, (c, a) => Cumulative(c, a, interest: true));
        builder.Add("CUMPRINC", 6, 6, (c, a) => Cumulative(c, a, interest: false));
        builder.Add("ISPMT", 4, 4, IsPmt);
        builder.Add("FVSCHEDULE", 2, 2, FvSchedule, wantsRawReferences: true);
        builder.Add("DOLLARDE", 2, 2, (c, a) => DollarFraction(c, a, toDecimal: true));
        builder.Add("DOLLARFR", 2, 2, (c, a) => DollarFraction(c, a, toDecimal: false));
        builder.Add("VDB", 5, 7, VariableDecliningBalance);
        builder.Add("AMORLINC", 6, 7, (c, a) => Amortization(c, a, degressive: false));
        builder.Add("AMORDEGRC", 6, 7, (c, a) => Amortization(c, a, degressive: true));
    }

    private static FormulaValue Effect(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double nominal, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double periodsRaw, out error))
        {
            return FormulaValue.Scalar(error);
        }

        double periods = Math.Truncate(periodsRaw);
        if (nominal <= 0 || periods < 1)
            return FormulaValue.Error(ExcelError.Number);

        return FormulaValue.Number(Precision.Raise(1 + (nominal / periods), periods) - 1);
    }

    private static FormulaValue Nominal(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double effective, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double periodsRaw, out error))
        {
            return FormulaValue.Scalar(error);
        }

        double periods = Math.Truncate(periodsRaw);
        if (effective <= 0 || periods < 1)
            return FormulaValue.Error(ExcelError.Number);

        return FormulaValue.Number((Precision.Raise(1 + effective, 1 / periods) - 1) * periods);
    }

    /// <summary>
    /// <c>CUMIPMT</c> and <c>CUMPRINC</c> — the interest or principal halves of the annuity
    /// payment, added up over the whole periods of a span. The principal halves grow by the rate
    /// from one period to the next, which makes them a geometric series; the interest is what
    /// they leave of the payments.
    /// </summary>
    private static FormulaValue Cumulative(EvalContext context, ReadOnlySpan<FormulaValue> args, bool interest)
    {
        if (!Args.TryNumber(context, args[0], out double rate, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double nper, out error) ||
            !Args.TryNumber(context, args[2], out double pv, out error) ||
            !Args.TryNumber(context, args[3], out double start, out error) ||
            !Args.TryNumber(context, args[4], out double end, out error) ||
            !Args.TryNumber(context, args[5], out double type, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (rate <= 0 || nper <= 0 || pv <= 0 || start < 1 || end < start || end > nper || type is not (0 or 1))
            return FormulaValue.Error(ExcelError.Number);

        start = Math.Ceiling(start);
        end = Math.Floor(end);
        if (end < start)
            return FormulaValue.Number(0);

        double payment = FinancialFunctions.Payment(rate, nper, pv, 0, type);
        double payments = end - start + 1;

        // A payment at the start of the first period is principal and nothing else.
        double principal = 0;
        if (type == 1 && start == 1)
        {
            principal = payment;
            start = 2;
        }

        double growth = SpecialFunctions.LogOnePlus(rate);
        principal -= payment * Math.Exp((end - nper) * growth) *
            SpecialFunctions.ExpMinusOne((start - end - 1) * growth) / rate;

        return FinancialFunctions.Finite(interest ? (payment * payments) - principal : principal);
    }

    /// <summary>The even-principal loan's interest for one period (§18.17.7.181).</summary>
    private static FormulaValue IsPmt(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double rate, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double period, out error) ||
            !Args.TryNumber(context, args[2], out double nper, out error) ||
            !Args.TryNumber(context, args[3], out double pv, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (nper == 0)
            return FormulaValue.Error(ExcelError.DivisionByZero);

        return FormulaValue.Number(-pv * rate * (1 - (period / nper)));
    }

    private static FormulaValue FvSchedule(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double principal, out CellValue error))
            return FormulaValue.Scalar(error);

        var rates = new ArgumentValues(args[1], context);
        while (rates.MoveNext())
        {
            if (!Aggregates.TryToolPakNumber(rates.Current, readsText: !rates.FromRange, context, out double rate, out error))
                return FormulaValue.Scalar(error);

            principal *= rates.Weight == 1 ? 1 + rate : Precision.Raise(1 + rate, rates.Weight);
        }

        return FinancialFunctions.Finite(principal);
    }

    /// <summary>
    /// <c>DOLLARDE</c> reads <c>1.02</c> as one and two thirty-seconds when the base is 32;
    /// <c>DOLLARFR</c> writes it back. The fraction digits scale by the base's width.
    /// </summary>
    private static FormulaValue DollarFraction(EvalContext context, ReadOnlySpan<FormulaValue> args, bool toDecimal)
    {
        if (!Args.TryNumber(context, args[0], out double amount, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double baseRaw, out error))
        {
            return FormulaValue.Scalar(error);
        }

        double fraction = Math.Floor(baseRaw);
        if (fraction < 0)
            return FormulaValue.Error(ExcelError.Number);
        if (fraction == 0)
            return FormulaValue.Error(ExcelError.DivisionByZero);

        double digits = Precision.Raise(10, Math.Ceiling(Math.Log10(fraction)));
        double whole = Math.Truncate(amount);
        double part = amount - whole;
        double converted = toDecimal
            ? whole + (part * digits / fraction)
            : whole + (part * fraction / digits);
        return FormulaValue.Number(converted);
    }

    /// <summary>
    /// <c>VDB</c> — declining balance over any span, including fractional edges, switching to
    /// straight line the moment straight line depreciates faster (unless told not to).
    /// </summary>
    private static FormulaValue VariableDecliningBalance(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double cost, out CellValue error) ||
            !Args.TryNumber(context, args[1], out double salvage, out error) ||
            !Args.TryNumber(context, args[2], out double life, out error) ||
            !Args.TryNumber(context, args[3], out double start, out error) ||
            !Args.TryNumber(context, args[4], out double end, out error))
        {
            return FormulaValue.Scalar(error);
        }

        double factor = 2;
        if (args.Length > 5 && !Args.TryNumber(context, args[5], out factor, out error))
            return FormulaValue.Scalar(error);

        bool noSwitch = false;
        if (args.Length > 6 && !Args.TryBoolean(context, args[6], out noSwitch, out error))
            return FormulaValue.Scalar(error);

        if (cost < 0 || salvage < 0 || life < 0 || start < 0 || end < start || end > life || factor < 0)
            return FormulaValue.Error(ExcelError.Number);
        if (life == 0)
            return FormulaValue.Error(ExcelError.DivisionByZero);

        return FormulaValue.Number(noSwitch
            ? WrittenDown(cost, salvage, factor / life, start, end)
            : WrittenDownWithSwitch(cost, salvage, life, factor / life, start, end));
    }

    /// <summary>
    /// What a declining balance loses between two moments. The periods are those of the life, and
    /// the first and the last count for as much of them as lies between.
    /// </summary>
    private static double WrittenDown(double cost, double salvage, double rate, double start, double end)
    {
        double first = Math.Floor(start);
        double last = Math.Ceiling(end) - 1;
        return last <= first
            ? During(first) * (end - start)
            : (During(first) * (first + 1 - start)) + (After(first + 1) - After(last)) + (During(last) * (end - last));

        double After(double periods) => Math.Max(cost * Precision.Raise(Math.Max(1 - rate, 0), periods), salvage);

        double During(double period)
        {
            double book = After(period);
            return Math.Max(Math.Min(book * rate, book - salvage), 0);
        }
    }

    /// <summary>
    /// The same for a balance that goes over to equal shares of what is left once those are the
    /// larger ones. Excel then has a period begin at the start: 3.2 is reached in a fifth of a
    /// period and three whole ones.
    /// </summary>
    private static double WrittenDownWithSwitch(
        double cost, double salvage, double life, double rate, double start, double end)
    {
        // A life stated in seconds would be a long walk, so that long stretches are taken at once.
        const double LongStretch = 1_000;

        double whole = Math.Floor(start);

        // A salvage value above the cost is gained within the first period. In Excel the fraction
        // of a period in front of the start leaves it alone, any whole period takes all of it.
        if (cost < salvage)
            return whole > 0 ? 0 : (cost - salvage) * Math.Min(end - start, 1);

        double book = cost;
        double time = 0;
        bool inEqualShares = false;
        Pass(start - whole);
        Pass(whole);
        return Pass(end - start);

        double Pass(double length)
        {
            double lost = 0;
            while (length > 0 && book > salvage)
            {
                double left = book - salvage;
                double declining = book * rate;
                double even = left / Math.Max(life - time, length);
                double step = Math.Min(length, 1);
                double charge = Math.Min(declining, left) * step;

                // Where the balance would lose more than there is, a period takes what is left, and
                // no equal share is larger, though less than a period may remain. Only a life
                // shorter than a period begins with equal shares. Beyond 2⁵³ one period more is the
                // same number: what is left goes in equal shares there as well.
                inEqualShares |= time + 1 == time ||
                    (even > Math.Min(declining, left) && (time == 0 || declining <= left));
                if (inEqualShares)
                {
                    step = length;
                    charge = even * step;
                }
                else if (length > LongStretch && DecliningPeriods(Math.Min(length, life - time - 1)) is > 1 and var periods)
                {
                    step = periods;
                    charge = book * (1 - Precision.Raise(1 - rate, periods));
                }

                book -= charge;
                time += step;
                length -= step;
                lost += charge;
            }

            return lost;
        }

        // How many whole periods from now on take the constant share. Once one does not, none does.
        double DecliningPeriods(double most)
        {
            double sure = 0;
            double over = Math.Floor(most) + 1;
            while (over - sure > 1)
            {
                double middle = Math.Floor(sure + ((over - sure) / 2));
                if (middle <= sure || middle >= over)
                    break;

                // Whether the last of that many periods still does.
                double then = book * Precision.Raise(1 - rate, middle - 1);
                double left = then - salvage;
                if (then * rate < left && left / (life - time - middle + 1) <= then * rate)
                    sure = middle;
                else
                    over = middle;
            }

            return sure;
        }
    }

    /// <summary>
    /// The French accounting depreciations, <c>AMORLINC</c> and <c>AMORDEGRC</c>. Period zero is
    /// the part of a year between the purchase and the end of the first period; with no day
    /// between the two it is a whole year.
    /// </summary>
    private static FormulaValue Amortization(EvalContext context, ReadOnlySpan<FormulaValue> args, bool degressive)
    {
        if (!Args.TryNumber(context, args[0], out double cost, out CellValue error) ||
            !DateTimeFunctions.TryDay(context, args[1], out int purchased, out error) ||
            !DateTimeFunctions.TryDay(context, args[2], out int firstPeriod, out error) ||
            !Args.TryNumber(context, args[3], out double salvage, out error) ||
            !Args.TryNumber(context, args[4], out double period, out error) ||
            !Args.TryNumber(context, args[5], out double rate, out error))
        {
            return FormulaValue.Scalar(error);
        }

        double basis = 0;
        if (args.Length > 6 && !args[6].IsBlank && !Args.TryNumber(context, args[6], out basis, out error))
            return FormulaValue.Scalar(error);

        if (cost <= 0 || salvage < 0 || salvage > cost || rate <= 0 || period < 0 || purchased > firstPeriod ||
            basis < 0 || Math.Truncate(basis) is not (0 or 1 or 3 or 4))
        {
            return FormulaValue.Error(ExcelError.Number);
        }

        double part = DayCountFunctions.AmortizedYear(purchased, firstPeriod, (int)basis, context.DateSystem);
        double? firstYear = part == 0 ? null : part;
        return FinancialFunctions.Finite(degressive
            ? DegressiveAmortization(cost, salvage, rate, firstYear, period)
            : LinearAmortization(cost, salvage, rate, firstYear ?? 1, period));
    }

    /// <summary>The same amount every year until nothing is left above the salvage value.</summary>
    private static double LinearAmortization(double cost, double salvage, double rate, double firstYear, double period)
    {
        double yearly = cost * rate;
        double first = Math.Min(yearly * firstYear, cost - salvage);
        if (period == 0)
            return first;

        double left = cost - salvage - first - ((Math.Truncate(period) - 1) * yearly);
        return Math.Min(yearly, Math.Max(left, 0));
    }

    /// <summary>
    /// The rate, multiplied by a coefficient that grows with the life of the asset, is taken off
    /// what is left of the cost; the last period but one takes half of it and the last one the
    /// rest. Nothing is written off once the salvage value is passed. The first period is given
    /// as a part of a year, or as <see langword="null"/> when the whole year counts.
    /// </summary>
    /// <remarks>
    /// Taken from Excel, whose documentation says less and partly something else: a life between
    /// two and three years has an answer, the coefficients change at four and at six years, and
    /// of all amounts only the first is rounded before it is taken off.
    /// </remarks>
    private static double DegressiveAmortization(
        double cost, double salvage, double rate, double? firstYear, double period)
    {
        double life = 1 / rate;
        if (life <= 2)
            return double.NaN;

        rate *= life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5;
        double first = Args.Round(Math.Min(cost * rate * (firstYear ?? 1), cost - salvage), 0);
        if (period == 0)
            return first;

        // A whole first year counts as one of the periods. When that leaves only two, the one
        // that would take the half is over already, and the rate stays for three periods more.
        period = Math.Truncate(period);
        double periods = Math.Ceiling(life) - (firstYear is null ? 1 : 0);
        double halving = periods - 2;
        if (period == 0 || period > periods + 1 || salvage == cost)
            return 0;

        double left = cost - first;
        double before = (halving > 0 ? Math.Min(period, halving) : period) - 1;
        if (before > 100_000)
        {
            // More periods than any asset lives through: the power in place of the walk.
            left *= Math.Exp(before * SpecialFunctions.LogOnePlus(-rate));
        }
        else
        {
            for (int i = 0; i < before; i++)
                left -= left * rate;
        }

        if (halving > 0 && period >= halving)
        {
            rate = 0.5;
            for (double i = halving; i < period; i++)
            {
                left -= left * rate;
                rate = 1;
            }
        }

        return left < salvage ? 0 : Args.Round(left * rate, 0);
    }
}
