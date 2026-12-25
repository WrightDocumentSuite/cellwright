namespace Cellwright.Formulas.Functions;

/// <summary>
/// Criteria-driven aggregates. A criterion is either a literal to match or a string carrying
/// a comparison, such as <c>"&gt;10"</c> or <c>"apple*"</c>.
/// </summary>
internal static class ConditionalFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("SUMIF", 2, 3, (c, a) => SingleCriterion(c, a, Reduction.Sum), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("AVERAGEIF", 2, 3, (c, a) => SingleCriterion(c, a, Reduction.Average), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("COUNTIF", 2, 2, (c, a) => SingleCriterion(c, a, Reduction.Count), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("SUMIFS", 3, FunctionDefinition.Unlimited, (c, a) => MultiCriteria(c, a[0], a[1..], Reduction.Sum), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("AVERAGEIFS", 3, FunctionDefinition.Unlimited, (c, a) => MultiCriteria(c, a[0], a[1..], Reduction.Average), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("MAXIFS", 3, FunctionDefinition.Unlimited, (c, a) => MultiCriteria(c, a[0], a[1..], Reduction.Max), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("MINIFS", 3, FunctionDefinition.Unlimited, (c, a) => MultiCriteria(c, a[0], a[1..], Reduction.Min), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("COUNTIFS", 2, FunctionDefinition.Unlimited, (c, a) => MultiCriteria(c, null, a, Reduction.Count), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("SUMPRODUCT", 1, FunctionDefinition.Unlimited, SumProduct, wantsRawReferences: true);
    }

    private enum Reduction
    {
        Sum,
        Average,
        Count,
        Max,
        Min,
    }

    /// <summary>
    /// <c>SUMIF(range, criterion, [target])</c> and its like. Of the target only the top left
    /// cell matters: what is added up from there has the shape of the range.
    /// </summary>
    private static FormulaValue SingleCriterion(EvalContext context, ReadOnlySpan<FormulaValue> args, Reduction reduction)
    {
        // A scalar error in the criterion is a value to match, including #VALUE! from
        // implicit intersection. Errors in the range arguments still propagate.
        if (args[0].IsError)
            return args[0];
        if (args.Length > 2 && args[2].IsError)
            return args[2];
        if (!Operators.TryGetElements(args[0], context, out ArrayValue tested))
            return FormulaValue.Error(ExcelError.Value);

        var criterion = Criterion.Parse(Operators.Dereference(args[1], context), context.DateSystem);
        if (reduction == Reduction.Count)
            return Reduce(null, [tested], [criterion], reduction);
        if (args.Length < 3)
            return Reduce(tested, [tested], [criterion], reduction);

        FormulaValue target = args[2];
        if (target.IsReference && target.AsReference.Next is null)
        {
            ReferenceValue area = target.AsReference.Resize(tested.FullRows, tested.FullColumns);
            target = FormulaValue.Reference(area);

            // What would have to be added up from beyond the edge of the sheet is not even tested.
            if (area.FullRows < tested.FullRows || area.FullColumns < tested.FullColumns)
            {
                tested = tested.Take(
                    Math.Min(tested.Rows, area.FullRows), Math.Min(tested.Columns, area.FullColumns),
                    static (row, column) => (row, column), area.FullRows, area.FullColumns);
            }
        }

        return Operators.TryGetElements(target, context, out ArrayValue values)
            ? Reduce(values, [tested], [criterion], reduction)
            : FormulaValue.Error(ExcelError.Value);
    }

    /// <summary>
    /// <c>SUMIFS(target, range, criterion, …)</c> and its like. All ranges must have the same
    /// number of rows and of columns, not just the same number of cells.
    /// </summary>
    private static FormulaValue MultiCriteria(
        EvalContext context, FormulaValue? target, ReadOnlySpan<FormulaValue> pairs, Reduction reduction)
    {
        ArrayValue? values = null;
        if (target is { } given)
        {
            if (given.IsError)
                return given;
            if (!Operators.TryGetElements(given, context, out ArrayValue elements))
                return FormulaValue.Error(ExcelError.Value);
            values = elements;
        }

        var tested = new ArrayValue[pairs.Length / 2];
        var criteria = new Criterion[tested.Length];
        for (int i = 0; i < tested.Length; i++)
        {
            if (pairs[i * 2].IsError)
                return pairs[i * 2];
            if (!Operators.TryGetElements(pairs[i * 2], context, out tested[i]) || !HaveSameShape(tested[i], values ?? tested[0]))
                return FormulaValue.Error(ExcelError.Value);
            criteria[i] = Criterion.Parse(Operators.Dereference(pairs[(i * 2) + 1], context), context.DateSystem);
        }

        return Reduce(values, tested, criteria, reduction);
    }

    private static bool HaveSameShape(ArrayValue left, ArrayValue right) =>
        left.FullRows == right.FullRows && left.FullColumns == right.FullColumns;

    /// <summary>
    /// Goes through the values at every position where all criteria are met. An error among them
    /// is the answer; anything else that is no number is passed over.
    /// </summary>
    private static FormulaValue Reduce(ArrayValue? values, ArrayValue[] tested, Criterion[] criteria, Reduction reduction)
    {
        // Whole columns are cut at the last cell in use, which differs from sheet to sheet.
        int rows = values?.Rows ?? 0;
        int columns = values?.Columns ?? 0;
        foreach (ArrayValue range in tested)
        {
            rows = Math.Max(rows, range.Rows);
            columns = Math.Max(columns, range.Columns);
        }

        CellValue[]? target = values?.PaddedTo(rows, columns).Values;
        CellValue[][] sources = Array.ConvertAll(tested, range => range.PaddedTo(rows, columns).Values);
        var accumulator = new Aggregates.Accumulator();
        long matches = 0;
        for (int i = 0; i < rows * columns; i++)
        {
            if (!AreMet(criteria, sources, i))
                continue;

            matches++;
            if (target is null)
                continue;
            if (target[i].IsError)
                return FormulaValue.Scalar(target[i]);
            if (target[i].IsNumber)
                accumulator.Add(target[i].GetNumber());
        }

        // Everything after what was read is blank, and may be what is counted.
        long rest = ((long)tested[0].FullRows * tested[0].FullColumns) - ((long)rows * columns);
        if (reduction == Reduction.Count && rest > 0 && Array.TrueForAll(criteria, static c => c.Matches(CellValue.Blank)))
            matches += rest;

        return reduction switch
        {
            Reduction.Count => FormulaValue.Number(matches),
            Reduction.Average => accumulator.Count == 0
                ? FormulaValue.Error(ExcelError.DivisionByZero)
                : FormulaValue.Number(accumulator.Sum / accumulator.Count),
            Reduction.Max => FormulaValue.Number(accumulator.Count == 0 ? 0 : accumulator.Max),
            Reduction.Min => FormulaValue.Number(accumulator.Count == 0 ? 0 : accumulator.Min),
            _ => FormulaValue.Number(accumulator.Sum),
        };
    }

    private static bool AreMet(Criterion[] criteria, CellValue[][] sources, int position)
    {
        for (int i = 0; i < criteria.Length; i++)
        {
            if (!criteria[i].Matches(sources[i][position]))
                return false;
        }

        return true;
    }

    /// <summary>
    /// <c>SUMPRODUCT(array, …)</c>. Only numbers count: text and logicals are zeros, which is why
    /// formulas turn a comparison into numbers with <c>--</c> or by multiplying first.
    /// </summary>
    private static FormulaValue SumProduct(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        // An error in any of the arrays comes before one that is of another size.
        var factors = new ArrayValue[args.Length];
        int rows = 0;
        int columns = 0;
        for (int i = 0; i < factors.Length; i++)
        {
            if (!Operators.TryGetElements(args[i], context, out factors[i]))
                return FormulaValue.Error(ExcelError.Value);
            if (factors[i].FirstError is { } error)
                return FormulaValue.Error(error);

            rows = Math.Max(rows, factors[i].Rows);
            columns = Math.Max(columns, factors[i].Columns);
        }

        if (!Array.TrueForAll(factors, factor => HaveSameShape(factor, factors[0])))
            return FormulaValue.Error(ExcelError.Value);

        ArrayValue[] padded = Array.ConvertAll(factors, factor => factor.PaddedTo(rows, columns));
        double total = 0;
        for (int i = 0; i < rows * columns; i++)
        {
            double product = 1;
            foreach (ArrayValue factor in padded)
            {
                ref readonly CellValue value = ref factor.Values[i];
                product = Precision.Multiply(product, value.Kind switch
                {
                    CellValueKind.Number => value.GetNumber(),
                    CellValueKind.DateTime or CellValueKind.TimeSpan => value.ToSerialNumber(context.DateSystem),
                    _ => 0,
                });
            }

            total = Precision.Add(total, product * padded[0].WeightAt(i));
        }

        return FormulaValue.Number(total);
    }
}
