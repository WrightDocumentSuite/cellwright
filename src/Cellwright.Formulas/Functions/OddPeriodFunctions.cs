namespace Cellwright.Formulas.Functions;

/// <summary>
/// Bonds whose first or last coupon period is odd-sized (§18.17.7.238–241). The odd stretch is
/// measured in quasi-coupon periods, the regular grid continued through it. Which days are counted
/// and over what length differs between the two ends and between the sums, and was read off Excel.
/// </summary>
internal static class OddPeriodFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("ODDFPRICE", 8, 9, OddFirstPrice);
        builder.Add("ODDFYIELD", 8, 9, OddFirstYield);
        builder.Add("ODDLPRICE", 7, 8, (c, a) => OddLast(c, a, priceKnown: false));
        builder.Add("ODDLYIELD", 7, 8, (c, a) => OddLast(c, a, priceKnown: true));
    }

    /// <summary>
    /// An odd stretch in coupons: the whole of it, what has accrued at the settlement, and what is
    /// still to come then.
    /// </summary>
    private readonly record struct OddStretch(double Counted, double Accrued, double ToCome);

    private static FormulaValue OddFirstPrice(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadOddFirst(context, args, out OddFirstBond bond, out CellValue error))
            return FormulaValue.Scalar(error);

        double yield = bond.SecondNumber;
        return yield >= 0 &&
            SecurityFunctions.CanDiscount(yield / bond.Frequency, bond.Regular + bond.Stretch.ToCome)
                ? FormulaValue.Number(PriceOddFirst(bond, yield))
                : FormulaValue.Error(ExcelError.Number);
    }

    private static FormulaValue OddFirstYield(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryReadOddFirst(context, args, out OddFirstBond bond, out CellValue error))
            return FormulaValue.Scalar(error);

        double price = bond.SecondNumber;
        if (price <= 0)
            return FormulaValue.Error(ExcelError.Number);

        return SecurityFunctions.YieldAt(price, bond.Frequency, yield => PriceOddFirst(bond, yield));
    }

    /// <summary>Everything ODDFPRICE and ODDFYIELD share once the arguments are read.</summary>
    /// <param name="Stretch">The odd first period.</param>
    /// <param name="Regular">How many coupons follow the first one.</param>
    /// <param name="Frequency">Coupons a year.</param>
    /// <param name="Rate">The interest rate.</param>
    /// <param name="SecondNumber">The yield or the price, whichever is known.</param>
    /// <param name="Redemption">What is paid back for a face of 100.</param>
    private readonly record struct OddFirstBond(
        OddStretch Stretch, int Regular, int Frequency, double Rate, double SecondNumber, double Redemption);

    /// <summary>
    /// The price with an odd first period: the regular bond sum, except that the first coupon
    /// pays only the odd stretch's fraction and the accrued interest covers issue to settlement.
    /// </summary>
    private static double PriceOddFirst(in OddFirstBond bond, double yield)
    {
        double coupon = 100 * bond.Rate / bond.Frequency;
        double periodYield = 1 + (yield / bond.Frequency);
        double toFirst = bond.Stretch.ToCome;

        double price = bond.Redemption / Precision.Raise(periodYield, bond.Regular + toFirst);
        price += coupon * bond.Stretch.Counted / Precision.Raise(periodYield, toFirst);
        for (int k = 1; k <= bond.Regular; k++)
            price += coupon / Precision.Raise(periodYield, k + toFirst);
        return price - (coupon * bond.Stretch.Accrued);
    }

    /// <summary>
    /// The odd first period, back from the first coupon to the issue. Under bases 2 and 3 a period
    /// interest has run through whole is longer than one coupon, by as many days as it has more
    /// than the even part of the year it is measured in.
    /// </summary>
    private static OddStretch MeasureFirst(
        DateTime issue, DateTime settlement, DateTime firstCoupon, int frequency, int basis)
    {
        int step = 12 / frequency;
        double counted = 0, accrued = 0, toCome = 0;
        DateTime end = firstCoupon;
        for (int k = 1; end > issue; k++)
        {
            DateTime start = CouponSchedule.AddMonthsPinned(firstCoupon, -k * step);
            double length = CouponSchedule.LengthOf(start, end, frequency, basis);
            DateTime from = Later(start, issue);
            counted += from == start ? 1 : DayCountFunctions.CountDays(from, end, basis) / length;
            if (settlement > from)
                accrued += DayCountFunctions.CountDays(from, Earlier(end, settlement), basis) / length;

            if (settlement <= start)
                toCome++;
            else if (settlement < end)
                toCome += DaysLeft(start, end, length) / length;
            end = start;
        }

        return new OddStretch(counted, accrued, toCome);

        // Before the last of the periods the US rule counts them as what is missing from a whole one.
        double DaysLeft(DateTime start, DateTime end, double length) => basis == 0 && end != firstCoupon
            ? length - DayCountFunctions.CountDays(start, settlement, basis)
            : DayCountFunctions.CountDays(settlement, end, basis);
    }

    private static DateTime Later(DateTime one, DateTime other) => one > other ? one : other;

    private static DateTime Earlier(DateTime one, DateTime other) => one < other ? one : other;

    private static bool TryReadOddFirst(
        EvalContext context, ReadOnlySpan<FormulaValue> args, out OddFirstBond bond, out CellValue error)
    {
        bond = default;
        if (!DayCountFunctions.TryDay(context, args[0], out DateTime settlement, out error) ||
            !DayCountFunctions.TryDay(context, args[1], out DateTime maturity, out error) ||
            !DayCountFunctions.TryDay(context, args[2], out DateTime issue, out error) ||
            !DayCountFunctions.TryDay(context, args[3], out DateTime firstCoupon, out error) ||
            !Args.TryNumber(context, args[4], out double rate, out error) ||
            !Args.TryNumber(context, args[5], out double second, out error) ||
            !Args.TryNumber(context, args[6], out double redemption, out error) ||
            !Args.TryInteger(context, args[7], out int frequency, out error) ||
            !DayCountFunctions.TryBasis(context, args, 8, out int basis, out error))
        {
            return false;
        }

        // The dates must run issue < settlement < first coupon < maturity, or the period is
        // not an odd first one, and the first coupon has to be one of those the maturity gives.
        if (rate < 0 || redemption <= 0 ||
            !(issue < settlement && settlement < firstCoupon && firstCoupon < maturity) ||
            !CouponSchedule.TryCreate(firstCoupon, maturity, frequency, basis, out CouponSchedule regular) ||
            regular.PreviousCoupon != firstCoupon)
        {
            error = CellValue.Error(ExcelError.Number);
            return false;
        }

        OddStretch stretch = MeasureFirst(issue, settlement, firstCoupon, frequency, basis);
        bond = new OddFirstBond(stretch, regular.Count, frequency, rate, second, redemption);
        error = CellValue.Blank;
        return true;
    }

    /// <summary>
    /// ODDLPRICE and ODDLYIELD: one closed formula each over the odd last stretch, which may
    /// span several quasi-coupon periods between the last interest date and maturity.
    /// </summary>
    private static FormulaValue OddLast(EvalContext context, ReadOnlySpan<FormulaValue> args, bool priceKnown)
    {
        if (!DayCountFunctions.TryDay(context, args[0], out DateTime settlement, out CellValue error) ||
            !DayCountFunctions.TryDay(context, args[1], out DateTime maturity, out error) ||
            !DayCountFunctions.TryDay(context, args[2], out DateTime lastInterest, out error) ||
            !Args.TryNumber(context, args[3], out double rate, out error) ||
            !Args.TryNumber(context, args[4], out double second, out error) ||
            !Args.TryNumber(context, args[5], out double redemption, out error) ||
            !Args.TryInteger(context, args[6], out int frequency, out error) ||
            !DayCountFunctions.TryBasis(context, args, 7, out int basis, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (rate < 0 || redemption <= 0 || frequency is not (1 or 2 or 4) ||
            !(lastInterest < settlement && settlement < maturity) ||
            CouponSchedule.IsBeforeCalendar(CouponSchedule.Step(lastInterest, -12 / frequency), context.DateSystem))
        {
            return FormulaValue.Error(ExcelError.Number);
        }

        OddStretch stretch = MeasureLast(lastInterest, settlement, maturity, frequency, basis);

        double coupon = 100 * rate / frequency;
        if (!priceKnown)
        {
            double yield = second;
            if (yield < 0)
                return FormulaValue.Error(ExcelError.Number);

            double price = ((redemption + (stretch.Counted * coupon)) / (1 + (stretch.ToCome * yield / frequency))) -
                (stretch.Accrued * coupon);
            return FormulaValue.Number(price);
        }

        double known = second;
        if (known <= 0)
            return FormulaValue.Error(ExcelError.Number);

        if (stretch.ToCome == 0)
            return FormulaValue.Number(0);

        double numerator = redemption + (stretch.Counted * coupon) - (known + (stretch.Accrued * coupon));
        double yieldValue = numerator / (known + (stretch.Accrued * coupon)) * frequency / stretch.ToCome;
        return FormulaValue.Number(yieldValue);
    }

    /// <summary>
    /// The odd last period, forward from the last interest date to the maturity. A period counts
    /// for one coupon, and part of one as its days over those the period has itself.
    /// </summary>
    private static OddStretch MeasureLast(
        DateTime lastInterest, DateTime settlement, DateTime maturity, int frequency, int basis)
    {
        // The interest of a 31st is not counted by the US rule, whatever day it is counted from.
        DateTime lastDay = basis == 0 && maturity.Day == 31 ? maturity.AddDays(-1) : maturity;
        double counted = 0, accrued = 0, toCome = 0;
        DateTime start = lastInterest;
        while (start < maturity)
        {
            DateTime end = CouponSchedule.Step(start, 12 / frequency);
            double length = basis == 0
                ? DayCountFunctions.CouponPeriod360(start, end)
                : DayCountFunctions.CountDays(start, end, basis == 4 ? 4 : 1);
            counted += Coupons(lastInterest, lastDay);
            accrued += Coupons(lastInterest, settlement);
            toCome += Coupons(settlement, maturity);
            start = end;

            double Coupons(DateTime from, DateTime to)
            {
                from = Later(start, from);
                to = Earlier(end, to);
                if (from >= to)
                    return 0;
                return from == start && to == end ? 1 : DayCountFunctions.CountDays(from, to, basis) / length;
            }
        }

        return new OddStretch(counted, accrued, toCome);
    }
}

/// <summary>
/// The functions whose answers live outside the file: cube queries need a data-model
/// connection, RTD a running server, WEBSERVICE a network, GETPIVOTDATA a pivot table. None of those exists in this
/// engine, and the honest result is the error Excel itself shows when the source is gone —
/// not <c>#NAME?</c>, which would say the function is unknown.
/// </summary>
internal static class ConnectionStubFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("CUBEVALUE", 1, FunctionDefinition.Unlimited, NotAvailable);
        builder.Add("CUBEMEMBER", 2, 3, NotAvailable);
        builder.Add("CUBEMEMBERPROPERTY", 3, 3, NotAvailable);
        builder.Add("CUBERANKEDMEMBER", 3, 4, NotAvailable);
        builder.Add("CUBESET", 2, 5, NotAvailable);
        builder.Add("CUBESETCOUNT", 1, 1, NotAvailable);
        builder.Add("CUBEKPIMEMBER", 3, 4, NotAvailable);
        builder.Add("WEBSERVICE", 1, 1, Refused);
        builder.Add("RTD", 2, FunctionDefinition.Unlimited, NotAvailable);
        builder.Add("GETPIVOTDATA", 2, FunctionDefinition.Unlimited, Reference, wantsRawReferences: true);
    }

    private static FormulaValue Refused(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        CellValue address = Operators.Dereference(args[0], context);
        return address.IsError ? FormulaValue.Scalar(address) : FormulaValue.Error(ExcelError.Value);
    }

    private static FormulaValue NotAvailable(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        FormulaValue.Error(ExcelError.NotAvailable);

    private static FormulaValue Reference(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        FormulaValue.Error(ExcelError.Reference);
}
