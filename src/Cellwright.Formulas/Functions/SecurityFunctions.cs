namespace Cellwright.Formulas.Functions;

/// <summary>
/// Securities priced per 100 of face value: the coupon bond pair PRICE and YIELD, the
/// discounted family, bills, accrued interest and Macaulay's duration. The day arithmetic all
/// comes from <see cref="CouponSchedule"/> and <see cref="DayCountFunctions"/>.
/// </summary>
internal static class SecurityFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("PRICE", 6, 7, Price);
        builder.Add("YIELD", 6, 7, Yield);
        builder.Add("DURATION", 5, 6, (c, a) => Duration(c, a, modified: false));
        builder.Add("MDURATION", 5, 6, (c, a) => Duration(c, a, modified: true));
        builder.Add("DISC", 4, 5, Disc);
        builder.Add("PRICEDISC", 4, 5, PriceDisc);
        builder.Add("YIELDDISC", 4, 5, YieldDisc);
        builder.Add("INTRATE", 4, 5, IntRate);
        builder.Add("RECEIVED", 4, 5, Received);
        builder.Add("PRICEMAT", 5, 6, PriceMat);
        builder.Add("YIELDMAT", 5, 6, YieldMat);
        builder.Add("TBILLPRICE", 3, 3, (c, a) => Bill(c, a, BillKind.Price));
        builder.Add("TBILLYIELD", 3, 3, (c, a) => Bill(c, a, BillKind.Yield));
        builder.Add("TBILLEQ", 3, 3, (c, a) => Bill(c, a, BillKind.Equivalent));
        builder.Add("ACCRINT", 6, 8, AccruedPeriodic);
        builder.Add("ACCRINTM", 4, 5, AccruedAtMaturity);
    }

    /// <summary>The bond price for a known yield (§18.17.7.257).</summary>
    internal static double BondPrice(in CouponSchedule schedule, double rate, double yield, double redemption)
    {
        int frequency = schedule.Frequency;
        double coupon = 100 * rate / frequency;
        double periodYield = 1 + (yield / frequency);
        double toNext = schedule.PartToNext;
        int count = schedule.Count;

        if (count == 1)
        {
            return ((redemption + coupon) / (1 + (toNext * yield / frequency))) -
                (coupon * schedule.DaysAccrued / schedule.PeriodLength);
        }

        double price = redemption / Precision.Raise(periodYield, schedule.PeriodsToMaturity);
        for (int k = 1; k <= count; k++)
            price += coupon / Precision.Raise(periodYield, k - 1 + toNext);
        return price - (coupon * schedule.DaysAccrued / schedule.PeriodLength);
    }

    private static FormulaValue Price(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadBond(context, args, out CouponSchedule schedule, out double rate, out double second,
                out double redemption, out CellValue error))
        {
            return FormulaValue.Scalar(error);
        }

        if (rate < 0 || second < 0 || redemption <= 0 ||
            (schedule.Count > 1 && !CanDiscount(second / schedule.Frequency, schedule.PeriodsToMaturity)))
        {
            return FormulaValue.Error(ExcelError.Number);
        }

        return FormulaValue.Number(BondPrice(schedule, rate, second, redemption));
    }

    /// <summary>
    /// Whether what a yield grows to over a number of periods is still a number. Excel does not take
    /// what is paid back after them for nothing when it is not.
    /// </summary>
    internal static bool CanDiscount(double periodYield, double periods) =>
        double.IsFinite(Precision.Raise(1 + periodYield, periods));

    private static FormulaValue Yield(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadBond(context, args, out CouponSchedule schedule, out double rate, out double price,
                out double redemption, out CellValue error))
        {
            return FormulaValue.Scalar(error);
        }

        if (rate < 0 || price <= 0 || redemption <= 0)
            return FormulaValue.Error(ExcelError.Number);

        if (schedule.Count == 1)
            return FormulaValue.Number(LastPeriodYield(schedule, rate, price, redemption));

        return YieldAt(price, schedule.Frequency, yield => BondPrice(schedule, rate, yield, redemption));
    }

    /// <summary>
    /// Finds the yield a price belongs to. The price falls as the yield grows, so the root is
    /// bracketed and bisection cannot miss it. Excel searches in another way and stops at six to ten
    /// right digits, or finds nothing for a yield far from the usual ones.
    /// </summary>
    internal static FormulaValue YieldAt(double price, int frequency, Func<double, double> priceAt)
    {
        // The lower bound stops short of where 1+y/f crosses zero.
        double low = (-0.9999) * frequency;
        double high = 100;
        while (priceAt(high) > price && high < 1e15)
            high *= 10;
        if (priceAt(low) < price || priceAt(high) > price)
            return FormulaValue.Error(ExcelError.Number);

        for (int i = 0; i < 200; i++)
        {
            double middle = (low + high) / 2;
            if (priceAt(middle) > price)
                low = middle;
            else
                high = middle;
        }

        return FormulaValue.Number((low + high) / 2);
    }

    /// <summary>
    /// The yield within the last coupon period, where no equation is left to solve. Excel counts
    /// real days here under bases 2 and 3 as well, unlike <c>PRICE</c>, so the two are not each
    /// other's inverse.
    /// </summary>
    private static double LastPeriodYield(in CouponSchedule schedule, double rate, double price, double redemption)
    {
        int basis = schedule.Basis is 2 or 3 ? 1 : schedule.Basis;
        double length = CouponSchedule.LengthOf(
            schedule.PreviousCoupon, schedule.NextCoupon, schedule.Frequency, basis);
        double days = DayCountFunctions.CountDays(schedule.Settlement, schedule.Maturity, basis);
        if (days == 0)
            return 0;

        double coupon = 100 * rate / schedule.Frequency;
        double invested = price +
            (coupon * DayCountFunctions.CountDays(schedule.PreviousCoupon, schedule.Settlement, basis) / length);
        return (redemption + coupon - invested) / invested * schedule.Frequency * length / days;
    }

    /// <summary>Macaulay's duration in years, or its modified form (§18.17.7.101, .220).</summary>
    private static FormulaValue Duration(EvalContext context, ReadOnlySpan<FormulaValue> args, bool modified)
    {
        if (!DayCountFunctions.TryDay(context, args[0], out DateTime settlement, out CellValue error) ||
            !DayCountFunctions.TryDay(context, args[1], out DateTime maturity, out error) ||
            !Args.TryNumber(context, args[2], out double rate, out error) ||
            !Args.TryNumber(context, args[3], out double yield, out error) ||
            !Args.TryInteger(context, args[4], out int frequency, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (!DayCountFunctions.TryBasis(context, args, 5, out int basis, out error))
            return FormulaValue.Scalar(error);

        if (rate < 0 || yield < 0 ||
            !CouponSchedule.TryCreate(settlement, maturity, frequency, basis, out CouponSchedule schedule) ||
            CouponSchedule.IsBeforeCalendar(schedule.PreviousCoupon, context.DateSystem) ||
            !CanDiscount(yield / frequency, schedule.PeriodsToMaturity))
        {
            return FormulaValue.Error(ExcelError.Number);
        }

        double coupon = 100 * rate / frequency;
        double periodYield = 1 + (yield / frequency);
        double toNext = schedule.PartToNext;

        double weighted = 0;
        double total = 0;
        for (int k = 1; k <= schedule.Count; k++)
        {
            double time = k - 1 + toNext;
            double flow = coupon / Precision.Raise(periodYield, time);
            if (k == schedule.Count)
                flow += 100 / Precision.Raise(periodYield, time);

            weighted += time * flow;
            total += flow;
        }

        if (total == 0)
            return FormulaValue.Error(ExcelError.Number);

        double duration = weighted / total / frequency;
        return FormulaValue.Number(modified ? duration / periodYield : duration);
    }

    private static FormulaValue Disc(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        Discounted(context, args, static (price, redemption, fraction) =>
            (1 - (price / redemption)) / fraction);

    private static FormulaValue PriceDisc(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        Discounted(context, args, static (discount, redemption, fraction) =>
            redemption * (1 - (discount * fraction)));

    private static FormulaValue YieldDisc(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        Discounted(context, args, static (price, redemption, fraction) =>
            ((redemption / price) - 1) / fraction);

    private static FormulaValue IntRate(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        Discounted(context, args, static (investment, redemption, fraction) =>
            ((redemption / investment) - 1) / fraction);

    /// <summary>Nothing is received for a discount that eats up the whole, which is an error.</summary>
    private static FormulaValue Received(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        Discounted(context, args, static (investment, discount, fraction) =>
            discount * fraction < 1 ? investment / (1 - (discount * fraction)) : double.NaN);

    /// <summary>
    /// The shared shape of the discounted family: settlement, maturity, two numbers and a
    /// basis, combined over the year fraction between the dates. The result may be below zero, for a
    /// security that costs more than it pays back.
    /// </summary>
    private static FormulaValue Discounted(
        EvalContext context, ReadOnlySpan<FormulaValue> args, Func<double, double, double, double> combine)
    {
        if (!DateTimeFunctions.TryDay(context, args[0], out int settlement, out CellValue error) ||
            !DateTimeFunctions.TryDay(context, args[1], out int maturity, out error) ||
            !Args.TryNumber(context, args[2], out double first, out error) ||
            !Args.TryNumber(context, args[3], out double second, out error) ||
            !DayCountFunctions.TryBasis(context, args, 4, out int basis, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (settlement >= maturity || first <= 0 || second <= 0)
            return FormulaValue.Error(ExcelError.Number);

        double fraction = DayCountFunctions.YearFraction(settlement, maturity, basis, context.DateSystem);
        double result = combine(first, second, fraction);
        return double.IsFinite(result) ? FormulaValue.Number(result) : FormulaValue.Error(ExcelError.Number);
    }

    /// <summary>Price of a security paying all its interest at maturity (§18.17.7.259).</summary>
    private static FormulaValue PriceMat(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadMaturityInterest(context, args, out int settlement, out int maturity,
                out int issue, out double rate, out double second, out int basis, out CellValue error))
        {
            return FormulaValue.Scalar(error);
        }

        if (second < 0)
            return FormulaValue.Error(ExcelError.Number);

        (double run, double accrued) = InterestYears(issue, settlement, maturity, basis, context.DateSystem);
        double price = ((100 + (run * rate * 100)) / (1 + ((run - accrued) * second))) - (accrued * rate * 100);
        return FormulaValue.Number(price);
    }

    /// <summary>
    /// The years from the issue to the maturity and from the issue to the settlement. Under basis 1
    /// both are taken in years as long as those between issue and settlement, which is why this is
    /// not two calls of <c>YEARFRAC</c>; what is left to run is the difference.
    /// </summary>
    private static (double Run, double Accrued) InterestYears(
        int issue, int settlement, int maturity, int basis, ExcelDateSystem system)
    {
        if (basis != 1)
        {
            return (DayCountFunctions.YearFraction(issue, maturity, basis, system),
                DayCountFunctions.YearFraction(issue, settlement, basis, system));
        }

        double year = DayCountFunctions.ActualYearLength(issue, settlement, system);
        return ((maturity - issue) / year, (settlement - issue) / year);
    }

    /// <summary>Yield of the same security, the closed inversion of the price (§18.17.7.353).</summary>
    private static FormulaValue YieldMat(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadMaturityInterest(context, args, out int settlement, out int maturity,
                out int issue, out double rate, out double price, out int basis, out CellValue error))
        {
            return FormulaValue.Scalar(error);
        }

        if (price <= 0)
            return FormulaValue.Error(ExcelError.Number);

        (double run, double accrued) = InterestYears(issue, settlement, maturity, basis, context.DateSystem);
        if (run == accrued)
            return FormulaValue.Number(0);

        double invested = (price / 100) + (accrued * rate);
        double yield = ((1 + (run * rate)) - invested) / invested / (run - accrued);
        return FormulaValue.Number(yield);
    }

    /// <summary>settlement, maturity, issue, rate, price-or-yield, [basis] — shared by the pair.</summary>
    private static bool TryReadMaturityInterest(
        EvalContext context, ReadOnlySpan<FormulaValue> args, out int settlement, out int maturity,
        out int issue, out double rate, out double second, out int basis, out CellValue error)
    {
        settlement = maturity = issue = basis = 0;
        rate = second = 0;
        if (!DateTimeFunctions.TryDay(context, args[0], out settlement, out error) ||
            !DateTimeFunctions.TryDay(context, args[1], out maturity, out error) ||
            !DateTimeFunctions.TryDay(context, args[2], out issue, out error) ||
            !Args.TryNumber(context, args[3], out rate, out error) ||
            !Args.TryNumber(context, args[4], out second, out error) ||
            !DayCountFunctions.TryBasis(context, args, 5, out basis, out error))
        {
            return false;
        }

        if (settlement >= maturity || issue >= settlement || rate < 0)
        {
            error = CellValue.Error(ExcelError.Number);
            return false;
        }

        return true;
    }

    /// <summary>The longest a Treasury bill runs without a coupon date in between, in days.</summary>
    private const int HalfYear = 182;

    private enum BillKind
    {
        Price,
        Yield,
        Equivalent,
    }

    /// <summary>
    /// The Treasury bill trio, all on actual days over a 360-day year. A bill runs for a year at most.
    /// </summary>
    private static FormulaValue Bill(EvalContext context, ReadOnlySpan<FormulaValue> args, BillKind kind)
    {
        if (!DateTimeFunctions.TryDay(context, args[0], out int settlement, out CellValue error) ||
            !DateTimeFunctions.TryDay(context, args[1], out int maturity, out error) ||
            !Args.TryNumber(context, args[2], out double argument, out error))
        {
            return FormulaValue.Scalar(error);
        }

        int days = maturity - settlement;
        if (days <= 0 || argument <= 0 ||
            DayCountFunctions.YearLater(settlement, context.DateSystem) is not { } latest || maturity > latest)
        {
            return FormulaValue.Error(ExcelError.Number);
        }

        switch (kind)
        {
            case BillKind.Price:
                double price = 100 * (1 - (argument * days / 360));
                return price <= 0 ? FormulaValue.Error(ExcelError.Number) : FormulaValue.Number(price);

            case BillKind.Yield:
                return FormulaValue.Number((100 - argument) / argument * 360 / days);

            default:
                double denominator = 360 - (argument * days);
                if (denominator <= 0)
                    return FormulaValue.Error(ExcelError.Number);

                return FormulaValue.Number(days <= HalfYear
                    ? 365 * argument / denominator
                    : LongBillYield(denominator / 360, days > 365 ? 1 : days / 365.0));
        }
    }

    /// <summary>
    /// What a bond that pays a coupon in half a year would have to yield to be worth a bill that
    /// runs longer than that.
    /// </summary>
    /// <param name="price">The price of the bill, 1 being its face.</param>
    /// <param name="years">The time to its maturity, more than half a year.</param>
    private static double LongBillYield(double price, double years)
    {
        double beyond = (2 * years) - 1;
        return 2 * (Math.Sqrt((years * years) - (beyond * (1 - (1 / price)))) - years) / beyond;
    }

    /// <summary><c>ACCRINT</c> — interest accrued on a security that pays periodically (§18.17.7.2).</summary>
    private static FormulaValue AccruedPeriodic(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!DayCountFunctions.TryDay(context, args[0], out DateTime issue, out CellValue error) ||
            !DayCountFunctions.TryDay(context, args[1], out DateTime firstInterest, out error) ||
            !DayCountFunctions.TryDay(context, args[2], out DateTime settlement, out error) ||
            !Args.TryNumber(context, args[3], out double rate, out error) ||
            !TryPar(context, args[4], out double par, out error) ||
            !Args.TryInteger(context, args[5], out int frequency, out error) ||
            !DayCountFunctions.TryBasis(context, args, 6, out int basis, out error))
        {
            return FormulaValue.Scalar(error);
        }

        bool fromIssue = true;
        if (args.Length > 7 && !args[7].IsOmitted)
        {
            // Unlike elsewhere the word "FALSE" is not taken for the value.
            if (Operators.Dereference(args[7], context).IsText)
                return FormulaValue.Error(ExcelError.Value);
            if (!Args.TryBoolean(context, args[7], out fromIssue, out error))
                return FormulaValue.Scalar(error);
        }

        ExcelDateSystem system = context.DateSystem;
        if (rate <= 0 || par <= 0 || frequency is not (1 or 2 or 4) || issue >= settlement ||
            CouponSchedule.IsBeforeCalendar(issue, system) || CouponSchedule.IsBeforeCalendar(firstInterest, system))
        {
            return FormulaValue.Error(ExcelError.Number);
        }

        double? coupons = AccruedCoupons(issue, firstInterest, settlement, frequency, basis, fromIssue, system);
        return coupons is { } accrued
            ? FormulaValue.Number(par * rate / frequency * accrued)
            : FormulaValue.Error(ExcelError.Number);
    }

    /// <summary>
    /// How many coupons have accrued, by rules read off Excel, which are not those of the standard.
    /// Days are counted from the coupon date before the first interest date; from there back to the
    /// issue it goes by whole coupons and what is left of one.
    /// </summary>
    /// <param name="issue">The day interest begins to run.</param>
    /// <param name="firstInterest">The date the coupon dates are counted from, either way.</param>
    /// <param name="settlement">The day to accrue to, later than the issue.</param>
    /// <param name="frequency">Coupons a year.</param>
    /// <param name="basis">The day count basis.</param>
    /// <param name="fromIssue">
    /// Without it Excel leaves the whole coupons out but not the rest, and the result is below zero
    /// for a settlement that comes before the day counted from.
    /// </param>
    /// <param name="system">The date system of the workbook.</param>
    /// <returns>
    /// The coupons, or <see langword="null"/> when a coupon date they are counted from or up to is
    /// outside the calendar.
    /// </returns>
    private static double? AccruedCoupons(
        DateTime issue, DateTime firstInterest, DateTime settlement, int frequency, int basis, bool fromIssue,
        ExcelDateSystem system)
    {
        int months = 12 / frequency;
        bool onMonthEnds = CouponSchedule.IsMonthEnd(firstInterest);
        DateTime from = CouponSchedule.Step(firstInterest, -months, onMonthEnds);
        double length = CouponSchedule.LengthOf(from, firstInterest, frequency, basis);

        // Past the first interest date the days are those since the last coupon before the
        // settlement, but still over the length of the first period.
        if (fromIssue && settlement > firstInterest)
        {
            DateTime next = firstInterest;
            do
            {
                from = next;
                if (CouponSchedule.IsPastCalendar(from, months))
                    return null;
                next = CouponSchedule.Step(from, months, onMonthEnds);
            }
            while (next < settlement);
        }
        else if (CouponSchedule.IsBeforeCalendar(from, system))
        {
            return null;
        }

        if (issue >= from)
            return DayCountFunctions.CountDays(issue, settlement, basis) / length;

        double coupons = DayCountFunctions.CountDays(from, settlement, basis) / length;
        int whole = 0;
        while (from > issue)
        {
            DateTime previous = CouponSchedule.Step(from, -months, onMonthEnds);
            if (previous < issue)
            {
                coupons += DayCountFunctions.CountDays(issue, from, basis) / PartialPeriod(previous, from);
                break;
            }

            whole++;
            from = previous;
        }

        return fromIssue ? coupons + whole : coupons;

        double PartialPeriod(DateTime start, DateTime end) => basis switch
        {
            0 or 2 => DayCountFunctions.CouponPeriod360(start, end),
            3 => length,
            _ => DayCountFunctions.CountDays(start, end, basis),
        };
    }

    /// <summary><c>ACCRINTM</c> — the same accrual in one stretch, issue to settlement (§18.17.7.3).</summary>
    private static FormulaValue AccruedAtMaturity(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!DateTimeFunctions.TryDay(context, args[0], out int issue, out CellValue error) ||
            !DateTimeFunctions.TryDay(context, args[1], out int settlement, out error) ||
            !Args.TryNumber(context, args[2], out double rate, out error) ||
            !TryPar(context, args[3], out double par, out error) ||
            !DayCountFunctions.TryBasis(context, args, 4, out int basis, out error))
        {
            return FormulaValue.Scalar(error);
        }

        // Interest on the very day of the issue is none, not an error as in ACCRINT.
        if (rate <= 0 || par <= 0 || issue > settlement)
            return FormulaValue.Error(ExcelError.Number);

        return FormulaValue.Number(
            par * rate * DayCountFunctions.YearFraction(issue, settlement, basis, context.DateSystem));
    }

    /// <summary>The par value of a security, which is a thousand when its place is left empty.</summary>
    private static bool TryPar(EvalContext context, in FormulaValue value, out double par, out CellValue error)
    {
        if (!value.IsOmitted)
            return Args.TryNumber(context, value, out par, out error);

        par = 1000;
        error = CellValue.Blank;
        return true;
    }

    /// <summary>settlement, maturity, rate, yield-or-price, redemption, frequency, [basis].</summary>
    private static bool TryReadBond(
        EvalContext context, ReadOnlySpan<FormulaValue> args, out CouponSchedule schedule,
        out double rate, out double second, out double redemption, out CellValue error)
    {
        schedule = default;
        rate = second = redemption = 0;
        if (!DayCountFunctions.TryDay(context, args[0], out DateTime settlement, out error) ||
            !DayCountFunctions.TryDay(context, args[1], out DateTime maturity, out error) ||
            !Args.TryNumber(context, args[2], out rate, out error) ||
            !Args.TryNumber(context, args[3], out second, out error) ||
            !Args.TryNumber(context, args[4], out redemption, out error) ||
            !Args.TryInteger(context, args[5], out int frequency, out error) ||
            !DayCountFunctions.TryBasis(context, args, 6, out int basis, out error))
        {
            return false;
        }

        if (!CouponSchedule.TryCreate(settlement, maturity, frequency, basis, out schedule) ||
            CouponSchedule.IsBeforeCalendar(schedule.PreviousCoupon, context.DateSystem))
        {
            error = CellValue.Error(ExcelError.Number);
            return false;
        }

        return true;
    }
}
