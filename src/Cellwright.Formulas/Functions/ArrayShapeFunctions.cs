namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions that take arrays apart and put them together: <c>VSTACK</c>, <c>TAKE</c>,
/// <c>TOCOL</c> and their relatives.
/// </summary>
/// <remarks>
/// They move elements and change none. An empty cell is still empty in the result, and
/// <c>TAKE</c> and <c>DROP</c> of a range are a smaller range. Most come in two directions, and
/// there the one that goes by columns is the other one with rows and columns exchanged.
/// </remarks>
internal static class ArrayShapeFunctions
{
    /// <summary>The longest an array gets in either direction, whatever would fit into the sheet.</summary>
    internal const int MaxLength = SheetLimits.MaxRow;

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("VSTACK", 1, FunctionDefinition.Unlimited, (c, a) => Stack(c, a, byColumn: false), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("HSTACK", 1, FunctionDefinition.Unlimited, (c, a) => Stack(c, a, byColumn: true), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("TOCOL", 1, 3, (c, a) => Flatten(c, a, toColumn: true), wantsRawReferences: true);
        builder.Add("TOROW", 1, 3, (c, a) => Flatten(c, a, toColumn: false), wantsRawReferences: true);
        builder.Add("TAKE", 2, 3, (c, a) => Slice(c, a, isTake: true), wantsRawReferences: true);
        builder.Add("DROP", 2, 3, (c, a) => Slice(c, a, isTake: false), wantsRawReferences: true);
        builder.Add("CHOOSEROWS", 2, FunctionDefinition.Unlimited, (c, a) => Choose(c, a, byColumn: false), wantsRawReferences: true);
        builder.Add("CHOOSECOLS", 2, FunctionDefinition.Unlimited, (c, a) => Choose(c, a, byColumn: true), wantsRawReferences: true);
        builder.Add("WRAPROWS", 2, 3, (c, a) => Wrap(c, a, byColumn: false), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("WRAPCOLS", 2, 3, (c, a) => Wrap(c, a, byColumn: true), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("EXPAND", 2, 4, Expand, wantsRawReferences: true, acceptsErrors: true);
    }

    /// <summary>
    /// <c>VSTACK(array1, …)</c>: arrays one below the other, the narrower ones filled up with
    /// <c>#N/A</c>. The first argument that is an error or left out is the answer.
    /// </summary>
    private static FormulaValue Stack(EvalContext context, ReadOnlySpan<FormulaValue> args, bool byColumn)
    {
        var parts = new List<ArrayValue>(args.Length);
        foreach (ref readonly FormulaValue arg in args)
        {
            if (arg.IsError)
                return arg;
            if (arg.IsBlank || !TryAddAreas(parts, arg, context, byColumn))
                return FormulaValue.Error(ExcelError.Value);
        }

        long length = 0;
        int width = 0;
        foreach (ArrayValue part in parts)
        {
            length += part.FullRows;
            width = Math.Max(width, part.FullColumns);
        }

        // Rows can be left out at the very end only, and columns not before each part has ended.
        long rows = length - parts[^1].FullRows + parts[^1].Rows;
        int columns = parts.Max(part => part.FullColumns < width ? part.FullColumns + 1 : part.Columns);
        if (length > MaxLength || rows * columns > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Number);

        int current = 0;
        int start = 0;
        ArrayValue stacked = ArrayValue.Compose((int)rows, columns, ElementAt, FormulaValue.Error(ExcelError.NotAvailable), (int)length, width);
        return FormulaValue.Array(byColumn ? stacked.Transpose() : stacked);

        ElementSource ElementAt(int row, int column)
        {
            while (row >= start + parts[current].FullRows)
                start += parts[current++].FullRows;
            return column < parts[current].FullColumns ? new ElementSource(parts[current], row - start, column) : default;
        }
    }

    /// <summary>
    /// <c>TOCOL(array, [ignore], [scan_by_column])</c>: every element in one column, without the
    /// blank ones, the errors or both. Several areas are gone through one after the other.
    /// </summary>
    private static FormulaValue Flatten(EvalContext context, ReadOnlySpan<FormulaValue> args, bool toColumn)
    {
        int ignore = 0;
        if (args.Length > 1 && !args[1].IsOmitted && !Args.TryInteger(context, args[1], out ignore, out CellValue error))
            return FormulaValue.Scalar(error);

        bool byColumn = false;
        if (args.Length > 2 && !args[2].IsOmitted && !Args.TryBoolean(context, args[2], out byColumn, out error))
            return FormulaValue.Scalar(error);

        var parts = new List<ArrayValue>();
        if (args[0].IsBlank || ignore is < 0 or > 3 || !TryAddAreas(parts, args[0], context, byColumn))
            return FormulaValue.Error(ExcelError.Value);

        var kept = new List<ElementSource>();
        int more = 0;
        foreach (ArrayValue part in parts)
        {
            for (int row = 0; row < part.FullRows && kept.Count <= MaxLength; row++)
            {
                int before = kept.Count;
                for (int column = 0; column < part.FullColumns && kept.Count <= MaxLength; column++)
                {
                    CellValue value = part.At(row, column);
                    bool isIgnored = (value.IsBlank && (ignore & 1) != 0) || (value.IsError && (ignore & 2) != 0);
                    if (!isIgnored)
                        kept.Add(new ElementSource(part, row, column));
                    else if (column >= part.Columns - 1)
                        break;
                }

                // The rows left out hold the same as this one: nothing, or one element that can
                // stand for theirs when no other part follows.
                int added = kept.Count - before;
                if (row == part.Rows - 1 && (added == 0 || (added == 1 && ReferenceEquals(part, parts[^1]))))
                {
                    more = added * (part.FullRows - part.Rows);
                    break;
                }
            }
        }

        if (kept.Count == 0)
            return FormulaValue.Error(ExcelError.Calc);
        if (kept.Count + more > MaxLength)
            return FormulaValue.Error(ExcelError.Number);

        ArrayValue flat = ArrayValue.Compose(kept.Count, 1, (row, _) => kept[row], FormulaValue.Blank, kept.Count + more, 1);
        return FormulaValue.Array(toColumn ? flat : flat.Transpose());
    }

    /// <summary>
    /// <c>TAKE(array, rows, [columns])</c> and <c>DROP</c>, which leaves what <c>TAKE</c> would
    /// return: so many rows and columns from the start, or from the end when the number is
    /// negative. More than there are is all of them.
    /// </summary>
    private static FormulaValue Slice(EvalContext context, ReadOnlySpan<FormulaValue> args, bool isTake)
    {
        if (!TryGetCount(context, args, 1, out double? rowCount, out CellValue error) ||
            !TryGetCount(context, args, 2, out double? columnCount, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (args[0].IsBlank)
            return FormulaValue.Error(ExcelError.Value);

        ReferenceValue? range = args[0].IsReference ? args[0].AsReference : null;
        ArrayValue? array = null;
        if (range is null && !Operators.TryGetElements(args[0], context, out array))
            return FormulaValue.Error(ExcelError.Value);

        (int firstRow, int rows) = PartOf(range?.FullRows ?? array!.FullRows, rowCount, isTake);
        (int firstColumn, int columns) = PartOf(range?.FullColumns ?? array!.FullColumns, columnCount, isTake);
        if (rows == 0 || columns == 0)
            return FormulaValue.Error(ExcelError.Calc);

        return range is not null
            ? FormulaValue.Reference(range.Part(firstRow, firstColumn, rows, columns))
            : FormulaValue.Array(array!.Take(
                Math.Clamp(array.Rows - firstRow, 1, rows), Math.Clamp(array.Columns - firstColumn, 1, columns),
                (row, column) => (firstRow + row, firstColumn + column), rows, columns));
    }

    private static (int First, int Count) PartOf(int all, double? asked, bool isTake)
    {
        if (asked is not { } number)
            return (0, all);

        int taken = (int)Math.Min(Math.Abs(number), all);
        int count = isTake ? taken : all - taken;
        return ((isTake ? number < 0 : number > 0) ? all - count : 0, count);
    }

    private static bool TryGetCount(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int place, out double? count, out CellValue error)
    {
        count = null;
        error = CellValue.Blank;
        if (place >= args.Length || args[place].IsOmitted)
            return true;
        if (!Args.TryNumber(context, args[place], out double number, out error))
            return false;

        count = Math.Truncate(number);
        return true;
    }

    /// <summary>
    /// <c>CHOOSEROWS(array, row1, …)</c>: the rows with these numbers, counted from the end when
    /// negative. Several numbers can come as one row or column, where they have to be numbers.
    /// </summary>
    private static FormulaValue Choose(EvalContext context, ReadOnlySpan<FormulaValue> args, bool byColumn)
    {
        if (args[0].IsBlank || !Operators.TryGetElements(args[0], context, out ArrayValue array))
            return FormulaValue.Error(ExcelError.Value);

        int limit = byColumn ? array.FullColumns : array.FullRows;
        var chosen = new List<int>(args.Length - 1);
        foreach (ref readonly FormulaValue arg in args[1..])
        {
            bool isList = arg.IsArray || (arg.IsReference && !arg.AsReference.IsSingleCell);
            if (!Operators.TryGetElements(arg, context, out ArrayValue numbers) ||
                (numbers.FullRows > 1 && numbers.FullColumns > 1))
            {
                return FormulaValue.Error(ExcelError.Value);
            }

            foreach (CellValue value in numbers.Values)
            {
                CellValue number = isList && (value.IsText || value.IsBoolean)
                    ? CellValue.Error(ExcelError.Value)
                    : Coercion.ToNumber(value, context.DateSystem);
                if (number.IsError)
                    return FormulaValue.Scalar(number);

                double place = Math.Truncate(number.GetNumber());
                if (place == 0 || Math.Abs(place) > limit)
                    return FormulaValue.Error(ExcelError.Value);
                chosen.Add((int)(place > 0 ? place - 1 : limit + place));
            }
        }

        if ((long)chosen.Count * (byColumn ? array.Rows : array.Columns) > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Number);

        return FormulaValue.Array(byColumn
            ? array.Take(array.Rows, chosen.Count, (row, column) => (row, chosen[column]), array.FullRows, chosen.Count)
            : array.Take(chosen.Count, array.Columns, (row, column) => (chosen[row], column), chosen.Count, array.FullColumns));
    }

    /// <summary>
    /// <c>WRAPROWS(vector, wrap_count, [pad_with])</c>: a single row or column in rows of the
    /// length given. One that is shorter than that stays as long as it is.
    /// </summary>
    private static FormulaValue Wrap(EvalContext context, ReadOnlySpan<FormulaValue> args, bool byColumn)
    {
        if (args[0].IsError)
            return args[0];
        if (!Operators.TryGetElements(args[0], context, out ArrayValue vector) ||
            (vector.FullRows > 1 && vector.FullColumns > 1) || (vector.Count == 1 && vector.Values[0].IsBlank))
        {
            return FormulaValue.Error(ExcelError.Value);
        }

        if (!Args.TryNumber(context, args[1], out double count, out CellValue error))
            return FormulaValue.Scalar(error);

        count = Math.Truncate(count);
        if (count is < 1 or > int.MaxValue)
            return FormulaValue.Error(ExcelError.Number);

        FormulaValue pad = args.Length > 2 && !args[2].IsOmitted
            ? PadOf(args[2], context)
            : FormulaValue.Error(ExcelError.NotAvailable);

        int length = Math.Max(vector.FullRows, vector.FullColumns);
        int columns = (int)Math.Min(count, length);
        int rows = (length + columns - 1) / columns;
        ArrayValue wrapped = ArrayValue.Compose(rows, columns, ElementAt, pad, rows, columns);
        return FormulaValue.Array(byColumn ? wrapped.Transpose() : wrapped);

        ElementSource ElementAt(int row, int column)
        {
            int place = (row * columns) + column;
            return place >= length ? default
                : vector.FullRows == 1 ? new ElementSource(vector, 0, place)
                : new ElementSource(vector, place, 0);
        }
    }

    /// <summary>
    /// <c>EXPAND(array, rows, [columns], [pad_with])</c>: the array with more rows and columns,
    /// which are <c>#N/A</c> unless something else is given. Written with nothing after the last
    /// comma they are blank.
    /// </summary>
    private static FormulaValue Expand(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (args[0].IsError)
            return args[0];
        if (!TryGetCount(context, args, 1, out double? rowCount, out CellValue error) ||
            !TryGetCount(context, args, 2, out double? columnCount, out error))
        {
            return FormulaValue.Scalar(error);
        }

        FormulaValue pad = FormulaValue.Error(ExcelError.NotAvailable);
        if (args.Length > 3)
        {
            if (args[3].IsArray || (args[3].IsReference && !args[3].AsReference.IsSingleCell))
                return FormulaValue.Error(ExcelError.Value);
            pad = PadOf(args[3], context);
        }

        if (!Operators.TryGetElements(args[0], context, out ArrayValue array))
            return FormulaValue.Error(ExcelError.Value);

        double fullRows = rowCount ?? array.FullRows;
        double fullColumns = columnCount ?? array.FullColumns;
        if (fullRows < array.FullRows || fullColumns < array.FullColumns || Math.Max(fullRows, fullColumns) > int.MaxValue)
            return FormulaValue.Error(ExcelError.Value);

        double rows = fullRows > array.FullRows ? fullRows : array.Rows;
        double columns = fullColumns > array.FullColumns ? fullColumns : array.Columns;
        if (Math.Max(fullRows, fullColumns) > MaxLength || rows * columns > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Number);

        return FormulaValue.Array(ArrayValue.Compose(
            (int)rows, (int)columns,
            (row, column) => row < array.FullRows && column < array.FullColumns ? new ElementSource(array, row, column) : default,
            pad, (int)fullRows, (int)fullColumns));
    }

    /// <summary>What to fill an array up with, which may be a function.</summary>
    private static FormulaValue PadOf(in FormulaValue value, EvalContext context) =>
        value.IsLambda ? value : FormulaValue.Scalar(Operators.Dereference(value, context));

    /// <summary>
    /// Adds the array an argument is, or one for every area of a reference to several, with rows
    /// and columns exchanged if need be.
    /// </summary>
    private static bool TryAddAreas(List<ArrayValue> parts, in FormulaValue value, EvalContext context, bool isTransposed)
    {
        ReferenceValue? area = value.IsReference ? value.AsReference : null;
        do
        {
            FormulaValue part = area is null ? value : FormulaValue.Reference(area.Alone);
            if (!Operators.TryGetElements(part, context, out ArrayValue array))
                return false;

            parts.Add(isTransposed ? array.Transpose() : array);
            area = area?.Next;
        }
        while (area is not null);

        return true;
    }
}
