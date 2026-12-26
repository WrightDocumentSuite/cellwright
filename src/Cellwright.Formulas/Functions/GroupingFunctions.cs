namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>GROUPBY</c> and <c>PIVOTBY</c>: a table of what a function makes of the rows of data that
/// have the same values in some fields.
/// </summary>
internal static class GroupingFunctions
{
    private static readonly FormulaValue s_invalid = FormulaValue.Error(ExcelError.Value);

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("GROUPBY", 3, 8, GroupBy, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("PIVOTBY", 4, 11, PivotBy, wantsRawReferences: true, acceptsErrors: true);
    }

    /// <summary>
    /// <c>GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order],
    /// [filter_array], [field_relationship])</c>.
    /// </summary>
    private static FormulaValue GroupBy(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryOption(context, Args.At(args, 7), 0, 1, 0, out int relationship, out CellValue error))
            return FormulaValue.Scalar(error);

        FormulaValue none = FormulaValue.Omitted;
        return Run(context, args, new Arguments
        {
            RowFields = args[0],
            ColumnFields = none,
            Values = args[1],
            Function = args[2],
            Headers = Args.At(args, 3),
            RowDepth = Args.At(args, 4),
            RowOrder = Args.At(args, 5),
            ColumnDepth = none,
            ColumnOrder = none,
            Filter = Args.At(args, 6),
            Whole = GroupingWhole.All,
            IsOfTable = relationship == 1,
        });
    }

    /// <summary>
    /// <c>PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth],
    /// [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to])</c>.
    /// </summary>
    private static FormulaValue PivotBy(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryOption(context, Args.At(args, 10), 0, 4, 0, out int whole, out CellValue error))
            return FormulaValue.Scalar(error);

        return Run(context, args, new Arguments
        {
            RowFields = args[0],
            ColumnFields = args[1],
            Values = args[2],
            Function = args[3],
            Headers = Args.At(args, 4),
            RowDepth = Args.At(args, 5),
            RowOrder = Args.At(args, 6),
            ColumnDepth = Args.At(args, 7),
            ColumnOrder = Args.At(args, 8),
            Filter = Args.At(args, 9),
            Whole = (GroupingWhole)whole,
        });
    }

    private static FormulaValue Run(EvalContext context, ReadOnlySpan<FormulaValue> args, in Arguments given)
    {
        foreach (ref readonly FormulaValue arg in args)
        {
            if (arg.IsError)
                return arg;
        }

        if (!TryFields(context, given.RowFields, out ArrayValue? rowFields) ||
            !TryFields(context, given.ColumnFields, out ArrayValue? columnFields) ||
            !TryFields(context, given.Values, out ArrayValue? values) ||
            !TryAlign(ref rowFields, ref columnFields, ref values, out int fullRows))
        {
            return s_invalid;
        }

        GroupingFunctionSet? functions = null;
        if (values is not null && !GroupingFunctionSet.TryRead(given.Function, out functions))
            return s_invalid;
        if (values is { FullColumns: > 1 } && functions!.Functions.Length > 1 && functions.Functions.Length != values.FullColumns)
            return s_invalid;

        // Names in the first row are found by the values if they are not spoken of. They are shown
        // then if there are names of functions above the values to tell them from.
        int headers = 0;
        if (!given.Headers.IsOmitted)
        {
            if (!TryOption(context, given.Headers, 0, 3, 0, out headers, out CellValue refused))
                return FormulaValue.Scalar(refused);
        }
        else if (values is not null)
        {
            if (!TryFindNames(values, out bool hasNames))
                return s_invalid;
            headers = !hasNames ? 0 : functions is { IsVertical: false, Labels: not null } ? 3 : 1;
        }

        // Excel does not filter a table that has names but no values.
        bool named = headers is 1 or 3;
        if (named && values is null && !given.Filter.IsOmitted)
            return s_invalid;
        if (!TryRows(context, given.Filter, (values ?? rowFields ?? columnFields)!.Rows, fullRows, named, out int[] rows))
            return s_invalid;

        int rowCount = rowFields?.FullColumns ?? 0;
        int columnCount = columnFields?.FullColumns ?? 0;
        int items = functions is null ? 1 : Math.Max(functions.Functions.Length, values!.FullColumns);
        int inRow = functions is { IsVertical: true } ? items : 1;
        int inColumn = functions is { IsVertical: true } ? 1 : items;
        if (!TryDepth(context, given.RowDepth, rowCount, given.IsOfTable, out int rowDepth, out CellValue error) ||
            !TryDepth(context, given.ColumnDepth, columnCount, false, out int columnDepth, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (!TryOrder(context, given.RowOrder, rowCount, inColumn, given.IsOfTable, out GroupingOrder rowOrder) ||
            !TryOrder(context, given.ColumnOrder, columnCount, inRow, false, out GroupingOrder columnOrder))
        {
            return s_invalid;
        }

        // What is sorted by results is sorted group by group, and then each has its total, too.
        if (given.RowDepth.IsOmitted && rowOrder is { Item: >= 0, IsOfTable: false })
            rowDepth = rowCount;
        if (given.ColumnDepth.IsOmitted && columnOrder.Item >= 0)
            columnDepth = columnCount;

        return new GroupingTable(
            new GroupingSource(rowFields, columnFields, values, rows, named),
            functions,
            new GroupingAxis(rowFields, rows, rowOrder.DirectionsOf(rowCount), context.DateSystem),
            new GroupingAxis(columnFields, rows, columnOrder.DirectionsOf(columnCount), context.DateSystem),
            context)
        {
            Whole = given.Whole,
            RowDepth = rowDepth,
            ColumnDepth = columnDepth,
            RowOrder = rowOrder,
            ColumnOrder = columnOrder,
            ShowsNames = headers >= 2,
        }.Build();
    }

    private static bool TryFields(EvalContext context, in FormulaValue value, out ArrayValue? fields)
    {
        fields = null;
        if (value.IsOmitted)
            return true;
        if (!Operators.TryGetElements(value, context, out ArrayValue array))
            return false;

        // Whole rows would be thousands of fields, all but a few of them empty.
        fields = array.FullColumns > array.Columns ? null : array;
        return fields is not null;
    }

    /// <summary>
    /// Makes what comes from different sheets hold as many rows, so that the last one stands for the
    /// same others everywhere. Below a row of names there has to be one of data.
    /// </summary>
    private static bool TryAlign(ref ArrayValue? rowFields, ref ArrayValue? columnFields, ref ArrayValue? values, out int fullRows)
    {
        ReadOnlySpan<ArrayValue?> all = [rowFields, columnFields, values];
        fullRows = 0;
        int rows = 0;
        foreach (ArrayValue? one in all)
        {
            if (one is null)
                continue;
            if (fullRows != 0 && one.FullRows != fullRows)
                return false;
            fullRows = one.FullRows;
            rows = Math.Max(rows, one.Rows);
        }

        if (fullRows == 0)
            return false;

        rows = Math.Max(rows, Math.Min(fullRows, 2));
        rowFields = rowFields?.PaddedTo(rows, rowFields.Columns);
        columnFields = columnFields?.PaddedTo(rows, columnFields.Columns);
        values = values?.PaddedTo(rows, values.Columns);
        return true;
    }

    /// <summary>
    /// Whether the first row holds names. It does if the first value is text and none below it is.
    /// If they all are it does not, and if some are Excel cannot tell and refuses.
    /// </summary>
    private static bool TryFindNames(ArrayValue values, out bool hasNames)
    {
        hasNames = false;
        if (!values[0, 0].IsText)
            return true;

        int texts = 0;
        for (int row = 1; row < values.Rows; row++)
            texts += values[row, 0].IsText ? 1 : 0;
        hasNames = texts == 0;
        return hasNames || (texts == values.Rows - 1 && !values.IsCut);
    }

    /// <summary>
    /// The rows of data that pass the filter. That has a flag for each row, and may leave out the
    /// row of names, or it is one flag for all of them. What it has in the row of names does not
    /// matter: there it is often a name too.
    /// </summary>
    private static bool TryRows(
        EvalContext context, in FormulaValue filter, int count, int fullCount, bool named, out int[] rows)
    {
        rows = [];
        int first = named ? 1 : 0;
        if (fullCount == first)
            return false;

        ArrayValue? flags = null;
        int skipped = 0;
        if (!filter.IsOmitted)
        {
            if (!Operators.TryGetElements(filter, context, out flags) || flags.FullColumns != 1)
                return false;

            skipped = named && flags.FullRows == fullCount - 1 ? 1 : 0;
            if (flags.FullRows != fullCount - skipped && flags.FullRows != 1)
                return false;

            for (int row = named && skipped == 0 && flags.FullRows > 1 ? 1 : 0; row < flags.Rows; row++)
            {
                if (Coercion.ToBoolean(flags[row, 0]).IsError)
                    return false;
            }
        }

        var kept = new List<int>(count);
        for (int row = first; row < count; row++)
        {
            if (flags is null || Coercion.ToBoolean(flags.At(flags.FullRows == 1 ? 0 : row - skipped, 0)).GetBoolean())
                kept.Add(row);
        }

        rows = [.. kept];
        return rows.Length > 0;
    }

    /// <summary>
    /// How many levels of totals there are: the one over everything, unless more are asked for. An
    /// axis without fields has none, and there it is a mistake to say so.
    /// </summary>
    private static bool TryDepth(
        EvalContext context, in FormulaValue value, int fieldCount, bool isOfTable, out int depth, out CellValue error)
    {
        depth = 0;
        error = CellValue.Error(ExcelError.Value);
        if (fieldCount == 0)
            return value.IsOmitted;

        int most = isOfTable ? 1 : fieldCount;
        return TryOption(context, value, -most, most, 1, out depth, out error);
    }

    /// <summary>
    /// Reads what to sort by: the number of a field, or one of the aggregates that follow the
    /// fields, or several fields. Text and logicals are not taken for numbers here.
    /// </summary>
    private static bool TryOrder(
        EvalContext context, in FormulaValue value, int fieldCount, int itemCount, bool isOfTable, out GroupingOrder order)
    {
        order = new GroupingOrder([], -1, 1, isOfTable);
        if (value.IsOmitted)
            return true;
        if (fieldCount == 0 || !Operators.TryGetElements(value, context, out ArrayValue array) ||
            array.IsCut || (array.Rows > 1 && array.Columns > 1))
        {
            return false;
        }

        var fields = new int[array.Count];
        int most = fieldCount + (fields.Length == 1 ? itemCount : 0);
        for (int i = 0; i < fields.Length; i++)
        {
            CellValue one = array.Values[i];
            if (one.IsBlank || one.IsText || one.IsError || one.Kind == CellValueKind.Boolean)
                return false;

            double number = one.ToSerialNumber(context.DateSystem);
            if (number != Math.Floor(number) || number == 0 || Math.Abs(number) > most)
                return false;

            fields[i] = (int)number;
            for (int before = 0; before < i; before++)
            {
                if (Math.Abs(fields[before]) == Math.Abs(fields[i]))
                    return false;
            }
        }

        order = Math.Abs(fields[0]) > fieldCount
            ? new GroupingOrder([], Math.Abs(fields[0]) - fieldCount - 1, Math.Sign(fields[0]), isOfTable)
            : order with { Fields = fields };
        return true;
    }

    /// <summary>Reads a whole number within limits. Any other is refused and not rounded.</summary>
    private static bool TryOption(
        EvalContext context, in FormulaValue value, int least, int most, int otherwise, out int option, out CellValue error)
    {
        option = otherwise;
        error = CellValue.Blank;
        if (value.IsOmitted)
            return true;
        if (!Args.TryNumber(context, value, out double number, out error))
            return false;

        if (number != Math.Floor(number) || number < least || number > most)
        {
            error = CellValue.Error(ExcelError.Value);
            return false;
        }

        option = (int)number;
        return true;
    }

    private readonly struct Arguments
    {
        public FormulaValue RowFields { get; init; }

        public FormulaValue ColumnFields { get; init; }

        public FormulaValue Values { get; init; }

        public FormulaValue Function { get; init; }

        public FormulaValue Headers { get; init; }

        public FormulaValue RowDepth { get; init; }

        public FormulaValue RowOrder { get; init; }

        public FormulaValue ColumnDepth { get; init; }

        public FormulaValue ColumnOrder { get; init; }

        public FormulaValue Filter { get; init; }

        public GroupingWhole Whole { get; init; }

        public bool IsOfTable { get; init; }
    }
}
