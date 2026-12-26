namespace Cellwright.Formulas.Functions;

/// <summary>
/// Type predicates and conversions. These are the functions that must see errors instead of
/// propagating them, which is what <see cref="FunctionDefinition.AcceptsErrors"/> enables.
/// </summary>
internal static class InformationFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("ISBLANK", 1, 1, (c, a) => Test(c, a[0], static v => v.IsBlank), acceptsErrors: true);
        builder.Add("ISNUMBER", 1, 1, (c, a) => Test(c, a[0], static v => v.IsNumber || v.IsDateTime || v.IsTimeSpan), acceptsErrors: true);
        builder.Add("ISTEXT", 1, 1, (c, a) => Test(c, a[0], static v => v.IsText), acceptsErrors: true);
        builder.Add("ISNONTEXT", 1, 1, (c, a) => FormulaValue.Boolean(!Operators.Dereference(a[0], c).IsText), acceptsErrors: true);
        builder.Add("ISLOGICAL", 1, 1, (c, a) => Test(c, a[0], static v => v.IsBoolean), acceptsErrors: true);
        builder.Add("ISERROR", 1, 1, (c, a) => Test(c, a[0], static v => v.IsError), acceptsErrors: true);
        builder.Add("ISERR", 1, 1, (c, a) => Test(c, a[0], static v => v.IsError && v.GetError() != ExcelError.NotAvailable), acceptsErrors: true);
        builder.Add("ISNA", 1, 1, (c, a) => Test(c, a[0], static v => v.IsError && v.GetError() == ExcelError.NotAvailable), acceptsErrors: true);
        builder.Add("ISEVEN", 1, 1, (c, a) => Parity(c, a[0], even: true));
        builder.Add("ISODD", 1, 1, (c, a) => Parity(c, a[0], even: false));
        builder.Add("ISREF", 1, 1, static (_, a) => FormulaValue.Boolean(a[0].IsReference), acceptsErrors: true, wantsRawReferences: true);
        builder.Add("N", 1, 1, N, acceptsErrors: true);
        builder.Add("NA", 0, 0, static (_, _) => FormulaValue.Error(ExcelError.NotAvailable));
        builder.Add("TYPE", 1, 1, Type, acceptsErrors: true, wantsRawReferences: true);
        builder.Add("ERROR.TYPE", 1, 1, ErrorType, acceptsErrors: true);
    }

    /// <summary>Asks something about a value. A function is none of the things there are to ask for.</summary>
    private static FormulaValue Test(EvalContext context, in FormulaValue value, Func<CellValue, bool> predicate) =>
        FormulaValue.Boolean(!value.IsLambda && predicate(Operators.Dereference(value, context)));

    private static FormulaValue Parity(EvalContext context, in FormulaValue value, bool even)
    {
        if (!Args.TryNumber(context, value, out double number, out CellValue error))
            return FormulaValue.Scalar(error);

        bool isEven = Math.Abs(Math.Truncate(number)) % 2 == 0;
        return FormulaValue.Boolean(isEven == even);
    }

    private static FormulaValue N(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        CellValue value = Operators.Dereference(args[0], context);
        return value.Kind switch
        {
            CellValueKind.Number => FormulaValue.Scalar(value),
            CellValueKind.DateTime or CellValueKind.TimeSpan => FormulaValue.Number(value.ToSerialNumber(context.DateSystem)),
            CellValueKind.Boolean => FormulaValue.Number(value.GetBoolean() ? 1 : 0),
            CellValueKind.Error => FormulaValue.Scalar(value),
            _ => FormulaValue.Number(0),
        };
    }

    /// <summary>
    /// <c>TYPE(value)</c>. A range of several cells is an array; several ranges at once are
    /// nothing a value could be, and count as an error.
    /// </summary>
    private static FormulaValue Type(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (args[0].IsArray || args[0] is { IsReference: true, AsReference: { Next: null, IsSingleCell: false } })
            return FormulaValue.Number(64);
        if (args[0].IsLambda)
            return FormulaValue.Number(128);

        CellValue value = Operators.Dereference(args[0], context);
        return FormulaValue.Number(value.Kind switch
        {
            CellValueKind.Text => 2,
            CellValueKind.Boolean => 4,
            CellValueKind.Error => 16,
            _ => 1,
        });
    }

    private static FormulaValue ErrorType(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        CellValue value = Operators.Dereference(args[0], context);
        if (!value.IsError || args[0].IsLambda)
            return FormulaValue.Error(ExcelError.NotAvailable);

        return FormulaValue.Number(value.GetError() switch
        {
            ExcelError.Null => 1,
            ExcelError.DivisionByZero => 2,
            ExcelError.Value => 3,
            ExcelError.Reference => 4,
            ExcelError.Name => 5,
            ExcelError.Number => 6,
            ExcelError.NotAvailable => 7,
            ExcelError.GettingData => 8,
            ExcelError.Spill => 9,
            ExcelError.Connect => 10,
            ExcelError.Blocked => 11,
            ExcelError.Unknown => 12,
            ExcelError.Field => 13,
            ExcelError.Calc => 14,
            _ => 8,
        });
    }
}
