namespace Cellwright.Formulas.Functions;

/// <summary>
/// The cash flow functions that work from dates rather than from even periods, and the modified
/// rate of return that allows for money costing one rate to borrow and earning another to lend.
/// </summary>
internal static class CashFlowFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("XNPV", 3, 3, ExactNetPresentValue, wantsRawReferences: true);
        builder.Add("XIRR", 2, 3, ExactInternalRate, wantsRawReferences: true);
        builder.Add("MIRR", 3, 3, ModifiedInternalRate, wantsRawReferences: true);
    }

    /// <summary>Days in the year these functions reckon by, whatever the calendar says.</summary>
    private const double Year = 365;

    /// <summary>
    /// The last day <c>XNPV</c> takes, whichever date system the workbook uses: 9999-12-31 by the
    /// one that starts in 1900.
    /// </summary>
    private const double LastDay = 2_958_465;

    /// <summary>
    /// <c>XNPV(rate, values, dates)</c>: the same discounting as <c>NPV</c>, except that each
    /// amount is discounted by the time actually elapsed rather than by its position in a list.
    /// </summary>
    private static FormulaValue ExactNetPresentValue(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double rate, out CellValue error))
            return FormulaValue.Scalar(error);
        if (IsWrong(args[1], context, out FormulaValue failure) || IsWrong(args[2], context, out failure))
            return failure;

        // Discounting at a rate of zero or less is refused outright, where the standard places
        // no restriction on it at all (MS-OI29500 2.1.1071).
        if (rate <= 0 || !TryPair(args[1], args[2], context, out ArrayValue values, out ArrayValue dates))
            return FormulaValue.Error(ExcelError.Number);

        var days = new double[values.Count];
        var amounts = new double[values.Count];
        for (int i = 0; i < days.Length; i++)
        {
            if (Check(values.Values[i], dates.Values[i], isFirst: i == 0) is { } wrong)
                return FormulaValue.Error(wrong);

            // The first date is the one everything is measured from, so nothing may fall before it.
            days[i] = Math.Floor(dates.Values[i].ToSerialNumber(context.DateSystem));
            amounts[i] = values.Values[i].ToSerialNumber(context.DateSystem);
            if (days[i] is < 1 or > LastDay || days[i] < days[0])
                return FormulaValue.Error(ExcelError.Number);
        }

        return Finite(Worth(amounts, days, rate));

        // What is wrong with a pair, if anything. Of the first one the date is looked at first and
        // anything but a number is a wrong value; of the others it is a wrong number.
        ExcelError? Check(in CellValue amount, in CellValue date, bool isFirst)
        {
            if (!isFirst)
            {
                return amount.IsError ? amount.GetError()
                    : date.IsError ? date.GetError()
                    : IsAmount(amount) && IsAmount(date) ? null : ExcelError.Number;
            }

            if (!IsAmount(date))
                return date.IsError ? date.GetError() : ExcelError.Value;
            if (date.ToSerialNumber(context.DateSystem) is < 1 or >= LastDay + 1)
                return ExcelError.Number;
            return IsAmount(amount) ? null : amount.IsError ? amount.GetError() : ExcelError.Value;
        }
    }

    /// <summary>
    /// <c>XIRR(values, dates, [guess])</c>: the rate at which dated flows come to nothing. It
    /// needs money to have gone both ways, since a series that only ever gains has no such rate.
    /// Unlike <c>XNPV</c> it takes text that reads as a number, and an empty row is nothing paid.
    /// </summary>
    private static FormulaValue ExactInternalRate(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        // Every argument that is wrong as a whole comes first, and the guess before the others.
        double guess = 0.1;
        if (Args.IsGiven(args, 2) && !Args.TryNumber(context, args[2], out guess, out CellValue error))
            return FormulaValue.Scalar(error);
        if (IsWrong(args[0], context, out FormulaValue failure) || IsWrong(args[1], context, out failure))
            return failure;
        if (IsNoNumber(args[0], context) || IsNoNumber(args[1], context))
            return FormulaValue.Error(ExcelError.Value);
        if (guess <= -1 || !TryPair(args[0], args[1], context, out ArrayValue values, out ArrayValue dates))
            return FormulaValue.Error(ExcelError.Number);
        if (values.FullCount == 1)
            return FormulaValue.Error(ExcelError.NotAvailable);

        var days = new double[dates.Count];
        var amounts = new double[days.Length];
        for (int i = 0; i < days.Length; i++)
        {
            if (!Aggregates.TryToolPakNumber(dates.Values[i], readsText: true, context, out double day, out error))
                return FormulaValue.Scalar(error);
            days[i] = Math.Floor(day);
            if (days[i] < 0 || days[i] > CalendarDay.LastSerial(context.DateSystem))
                return FormulaValue.Error(ExcelError.Number);
            if (!Aggregates.TryToolPakNumber(values.Values[i], readsText: true, context, out amounts[i], out error))
                return FormulaValue.Scalar(error);
        }

        // A flow may come before the first one, as long as not all of them do.
        if (!BothWays(amounts) || !Array.Exists(days, day => day > days[0]))
            return FormulaValue.Error(ExcelError.Number);

        return RateSolver.Solve(rate => rate <= -1 ? double.NaN : Worth(amounts, days, rate), guess);
    }

    /// <summary>
    /// <c>MIRR(values, finance_rate, reinvest_rate)</c>. The plain internal rate quietly assumes
    /// every sum taken out is put back at that same rate; this one asks what borrowing really
    /// costs and what the proceeds really earn, and needs no search to answer. Where nothing came
    /// back, all of it is lost.
    /// </summary>
    private static FormulaValue ModifiedInternalRate(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[1], out double borrowing, out CellValue error) ||
            !Args.TryNumber(context, args[2], out double lending, out error))
        {
            return FormulaValue.Scalar(error);
        }

        var amounts = new List<double>();
        foreach (CellValue value in new ArgumentValues(args[0], context))
        {
            if (Aggregates.TryNumeric(value, fromRange: true, context, out double amount, out error))
                amounts.Add(amount);
            else if (error.IsError)
                return FormulaValue.Scalar(error);
        }

        int periods = amounts.Count;
        double spent = 0;
        double earned = 0;
        for (int i = 0; i < periods; i++)
        {
            if (amounts[i] < 0)
                spent += amounts[i] / Precision.Raise(1 + borrowing, i);
            else
                earned += amounts[i] * Precision.Raise(1 + lending, periods - 1 - i);
        }

        // Money lent at a rate that leaves nothing of it cannot be reckoned with, nor can money
        // borrowed that way later than at once.
        if (periods < 2 || spent == 0 || lending == -1 || double.IsInfinity(spent))
            return FormulaValue.Error(ExcelError.DivisionByZero);

        return Finite(Precision.Raise(-earned / spent, 1.0 / (periods - 1)) - 1);
    }

    /// <summary>What the dated flows are worth today at a given rate.</summary>
    private static double Worth(double[] amounts, double[] days, double rate)
    {
        double total = 0;
        for (int i = 0; i < amounts.Length; i++)
        {
            if (amounts[i] != 0)
                total += amounts[i] / Precision.Raise(1 + rate, (days[i] - days[0]) / Year);
        }

        return total;
    }

    /// <summary>Whether money went both out and in, without which there is no rate to find.</summary>
    private static bool BothWays(double[] amounts)
    {
        bool negative = false;
        bool positive = false;
        foreach (double amount in amounts)
        {
            negative |= amount < 0;
            positive |= amount > 0;
        }

        return negative && positive;
    }

    /// <summary>
    /// Whether an argument is an error as a whole, be it written out or in the one cell it points
    /// at. That comes before anything a range or an array holds.
    /// </summary>
    private static bool IsWrong(in FormulaValue value, EvalContext context, out FormulaValue error)
    {
        error = value.IsReference && value.AsReference.IsSingleCell
            ? FormulaValue.Scalar(Operators.Dereference(value, context))
            : value;
        return error.IsError;
    }

    /// <summary>Whether an argument is a single logical value, or a single text that does not read as a number.</summary>
    private static bool IsNoNumber(in FormulaValue value, EvalContext context)
    {
        if (value.IsArray || (value.IsReference && !value.AsReference.IsSingleCell))
            return false;

        CellValue scalar = Operators.Dereference(value, context);
        return scalar.IsBoolean || (scalar.IsText && Coercion.ToNumber(scalar, context.DateSystem).IsError);
    }

    /// <summary>
    /// Reads the amounts and the days they fall on, as many of the one as of the other. A single
    /// value is taken for the number it reads as, and an empty one for a zero.
    /// </summary>
    private static bool TryPair(
        in FormulaValue values, in FormulaValue schedule, EvalContext context, out ArrayValue amounts, out ArrayValue days)
    {
        return Operators.TryGetArrays(AsNumber(values, context), AsNumber(schedule, context), context, out amounts, out days) &&
            amounts.FullCount == days.FullCount;

        static FormulaValue AsNumber(in FormulaValue value, EvalContext context)
        {
            if (value.IsArray || (value.IsReference && !value.AsReference.IsSingleCell))
                return value;

            CellValue scalar = Operators.Dereference(value, context);
            CellValue number = scalar.IsBoolean ? scalar : Coercion.ToNumber(scalar, context.DateSystem);
            return FormulaValue.Scalar(number.IsError ? scalar : number);
        }
    }

    private static bool IsAmount(in CellValue value) =>
        value.Kind is CellValueKind.Number or CellValueKind.DateTime or CellValueKind.TimeSpan;

    private static FormulaValue Finite(double value) =>
        double.IsNaN(value) || double.IsInfinity(value)
            ? FormulaValue.Error(ExcelError.Number)
            : FormulaValue.Number(value);
}
