namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions that reorder an array or select from it: <c>SORT</c>, <c>FILTER</c>,
/// <c>UNIQUE</c> and <c>TRANSPOSE</c>. What they return is an array, which spills when the
/// formula has nothing else to do with it.
/// </summary>
internal static class DynamicArrayFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("SORT", 1, 4, Sort, wantsRawReferences: true);
        builder.Add("SORTBY", 2, FunctionDefinition.Unlimited, SortBy, wantsRawReferences: true);
        builder.Add("FILTER", 2, 3, Filter, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("UNIQUE", 1, 3, Unique, wantsRawReferences: true);
        builder.Add("TRANSPOSE", 1, 1, Transpose, wantsRawReferences: true);

        builder.Add("SINGLE", 1, 1, Single, wantsRawReferences: true);
    }

    /// <summary>
    /// The <c>@</c> of a modern formula: the one cell of a range that lines up with the formula's
    /// own, or the first element of an array. The cell stays a reference, as in <c>ROW(@A1:A9)</c>.
    /// </summary>
    private static FormulaValue Single(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!args[0].IsReference)
            return Evaluator.FirstOf(args[0]);

        return RangeReader.IntersectionOf(args[0].AsReference, context) is { } cell
            ? FormulaValue.Reference(cell)
            : FormulaValue.Error(args[0].AsReference.ErrorAsValue);
    }

    /// <summary>
    /// <c>SORT(array, [index], [order], [by_column])</c>. Rows are sorted by one of their
    /// columns or by several, one after the other, or columns by their rows. Several indexes
    /// share one order or have one each.
    /// </summary>
    private static FormulaValue Sort(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Operators.TryGetElements(args[0], context, out ArrayValue array))
            return FormulaValue.Error(ExcelError.Value);
        if (!TryGetOptions(context, args, 1, out double[] indexes, out CellValue error) ||
            !TryGetOptions(context, args, 2, out double[] orders, out error))
        {
            return FormulaValue.Scalar(error);
        }

        bool byColumn = false;
        if (args.Length > 3 && !Args.TryBoolean(context, args[3], out byColumn, out error))
            return FormulaValue.Scalar(error);
        if (orders.Length != 1 && orders.Length != indexes.Length)
            return FormulaValue.Error(ExcelError.Value);

        var lanes = new Lanes(array, byColumn);
        var keys = new SortKey[indexes.Length];
        for (int i = 0; i < keys.Length; i++)
        {
            double order = orders[orders.Length == 1 ? 0 : i];
            if (order is not (1 or -1) || indexes[i] < 1 || indexes[i] > lanes.Depth)
                return FormulaValue.Error(ExcelError.Value);

            int place = (int)indexes[i] - 1;
            keys[i] = new SortKey(byColumn ? array.RowAt(place) : array.ColumnAt(place), (int)order);
        }

        return Sorted(lanes, keys, context.DateSystem);
    }

    /// <summary>
    /// <c>SORTBY(array, by1, [order1], …)</c>. The keys are separate arrays, so the column
    /// sorted on need not be in the result — which is the whole reason this exists beside SORT.
    /// </summary>
    private static FormulaValue SortBy(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Operators.TryGetElements(args[0], context, out ArrayValue array))
            return FormulaValue.Error(ExcelError.Value);

        // A key written as a column sorts rows and one written as a row sorts columns. They all
        // have to agree, and for a single row or column either will do.
        var sources = new ArrayValue[args.Length / 2];
        var orders = new int[sources.Length];
        bool sortsRows = true;
        bool sortsColumns = true;
        for (int i = 0; i < sources.Length; i++)
        {
            if (!Operators.TryGetElements(args[(i * 2) + 1], context, out ArrayValue by))
                return FormulaValue.Error(ExcelError.Value);
            if (by.Count == 1 && by.Values[0].IsError)
                return FormulaValue.Scalar(by.Values[0]);

            double order = 1;
            if ((i * 2) + 2 < args.Length && !args[(i * 2) + 2].IsOmitted &&
                !Args.TryNumber(context, args[(i * 2) + 2], out order, out CellValue error))
            {
                return FormulaValue.Scalar(error);
            }

            order = Math.Floor(order);
            sortsRows &= by.FullColumns == 1 && by.FullRows == array.FullRows;
            sortsColumns &= by.FullRows == 1 && by.FullColumns == array.FullColumns;
            if (order is not (1 or -1) || !(sortsRows || sortsColumns))
                return FormulaValue.Error(ExcelError.Value);

            sources[i] = by;
            orders[i] = (int)order;
        }

        var keys = new SortKey[sources.Length];
        for (int i = 0; i < keys.Length; i++)
            keys[i] = new SortKey(sources[i], orders[i]);

        return Sorted(new Lanes(array, byColumn: !sortsRows), keys, context.DateSystem);
    }

    /// <summary>
    /// <c>FILTER(array, include, [if_empty])</c>. A column of flags picks rows and a row of
    /// them picks columns; which it is follows from the shape rather than from an argument. What
    /// to answer when nothing is left does not matter otherwise, not even when it is an error.
    /// </summary>
    private static FormulaValue Filter(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        foreach (ref readonly FormulaValue arg in args[..2])
        {
            if (arg.IsError)
                return arg;
        }

        if (!Operators.TryGetElements(args[0], context, out ArrayValue array) ||
            !Operators.TryGetElements(args[1], context, out ArrayValue include))
        {
            return FormulaValue.Error(ExcelError.Reference);
        }

        bool picksRows = include.FullColumns == 1 && include.FullRows == array.FullRows;
        if (!picksRows && (include.FullRows != 1 || include.FullColumns != array.FullColumns))
            return FormulaValue.Error(ExcelError.Value);

        var kept = new List<int>();
        for (int lane = 0; lane < include.Count; lane++)
        {
            CellValue flag = Coercion.ToBoolean(include.Values[lane]);
            if (flag.IsError)
                return FormulaValue.Scalar(flag);
            if (flag.GetBoolean())
                kept.Add(lane);
        }

        // Nothing left is not an error in itself, but it is nothing to show, so the caller gets
        // whatever it said to show instead — and #CALC! when it said nothing.
        if (kept.Count == 0)
        {
            if (!Args.IsGiven(args, 2))
                return FormulaValue.Error(ExcelError.Calc);
            if (args[2].IsArray || args[2].IsLambda || (args[2].IsReference && !args[2].AsReference.IsSingleCell))
                return args[2];

            CellValue otherwise = Operators.Dereference(args[2], context);
            return FormulaValue.Scalar(otherwise.IsBlank ? CellValue.Number(0) : otherwise);
        }

        // Picking the last row of whole columns picks all those it stands for.
        var lanes = new Lanes(array, byColumn: !picksRows);
        int more = kept[^1] == include.Count - 1 ? Math.Max(include.FullRows, include.FullColumns) - include.Count : 0;
        return FormulaValue.Array(lanes.Pick([.. kept], kept.Count + more));
    }

    /// <summary>
    /// <c>UNIQUE(array, [by_column], [exactly_once])</c>. Rows count as the same when every
    /// value in them matches, and text matches without regard to case, as it does everywhere else.
    /// </summary>
    private static FormulaValue Unique(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Operators.TryGetElements(args[0], context, out ArrayValue array))
            return FormulaValue.Error(ExcelError.Value);

        bool byColumn = false;
        if (args.Length > 1 && !Args.TryBoolean(context, args[1], out byColumn, out CellValue error))
            return FormulaValue.Scalar(error);

        bool once = false;
        if (args.Length > 2 && !Args.TryBoolean(context, args[2], out once, out CellValue rejected))
            return FormulaValue.Scalar(rejected);

        // The last row of whole columns is one of many like it.
        var lanes = new Lanes(array, byColumn);
        var isRepeated = new Dictionary<int, bool>(new SameLane(lanes, context.DateSystem));
        var first = new List<int>();
        for (int lane = 0; lane < lanes.Count; lane++)
        {
            bool isSeen = isRepeated.ContainsKey(lane);
            isRepeated[lane] = isSeen || (lane == lanes.Count - 1 && lanes.FullCount > lanes.Count);
            if (!isSeen)
                first.Add(lane);
        }

        int[] kept = [.. first.Where(lane => !once || !isRepeated[lane])];
        return kept.Length == 0
            ? FormulaValue.Error(ExcelError.Calc)
            : FormulaValue.Array(lanes.Pick(kept, kept.Length));
    }

    /// <summary><c>TRANSPOSE(array)</c>, to which a single value is no array and stays what it is.</summary>
    private static FormulaValue Transpose(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (args[0].IsScalar || (args[0].IsReference && args[0].AsReference.IsSingleCell))
        {
            CellValue value = Operators.Dereference(args[0], context);
            return FormulaValue.Scalar(value.IsBlank ? CellValue.Number(0) : value);
        }

        return Operators.TryGetElements(args[0], context, out ArrayValue array)
            ? FormulaValue.Array(array.Transpose())
            : FormulaValue.Error(ExcelError.Value);
    }

    /// <summary>
    /// Reads an argument of <c>SORT</c> that may be several numbers, each rounded down. A one
    /// stands for an argument left out, but an empty cell is a zero.
    /// </summary>
    private static bool TryGetOptions(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int place, out double[] options, out CellValue error)
    {
        options = [1];
        error = CellValue.Blank;
        if (place >= args.Length || args[place].IsOmitted)
            return true;

        if (!Operators.TryGetElements(args[place], context, out ArrayValue given))
        {
            error = CellValue.Error(ExcelError.Value);
            return false;
        }

        options = new double[given.Count];
        for (int i = 0; i < options.Length; i++)
        {
            CellValue number = Coercion.ToNumber(given.Values[i], context.DateSystem);
            if (number.IsError)
            {
                error = number;
                return false;
            }

            options[i] = Math.Floor(number.GetNumber());
        }

        return true;
    }

    /// <summary>The lanes in the order of the keys.</summary>
    private static FormulaValue Sorted(Lanes lanes, SortKey[] keys, ExcelDateSystem dateSystem)
    {
        int count = lanes.Count;
        foreach (SortKey key in keys)
            count = Math.Max(count, key.By.Count);

        int[] places = Ordered(count, keys, dateSystem);

        // Empty rows come last, so the last one still stands for all the others. What was computed
        // from them, as in SORT(A:A*1), may belong further up, and then each of them counts.
        if (lanes.FullCount > count && places[^1] != count - 1)
        {
            if ((long)lanes.FullCount * lanes.Depth > ArrayValue.MaxCells)
                return FormulaValue.Error(ExcelError.Value);
            places = Ordered(lanes.FullCount, keys, dateSystem);
        }

        return FormulaValue.Array(lanes.Pick(places, lanes.FullCount));
    }

    /// <summary>
    /// The places of lanes in sorted order. Equal ones keep the order they were in, and empty
    /// cells come last whichever way the rest is sorted.
    /// </summary>
    private static int[] Ordered(int count, SortKey[] keys, ExcelDateSystem dateSystem)
    {
        var places = new int[count];
        for (int i = 0; i < places.Length; i++)
            places[i] = i;

        Array.Sort(places, (left, right) =>
        {
            foreach (SortKey key in keys)
            {
                ref readonly CellValue a = ref key.At(left);
                ref readonly CellValue b = ref key.At(right);
                int order = a.IsBlank || b.IsBlank
                    ? a.IsBlank.CompareTo(b.IsBlank)
                    : key.Order * LookupSearch.Compare(a, b, dateSystem);
                if (order != 0)
                    return order;
            }

            return left.CompareTo(right);
        });
        return places;
    }

    /// <summary>A row or a column with one value for every lane to sort by, and 1 or -1 for the direction.</summary>
    private readonly record struct SortKey(ArrayValue By, int Order)
    {
        public ref readonly CellValue At(int lane) => ref By.Values[Math.Min(lane, By.Count - 1)];
    }

    /// <summary>The rows of an array, or its columns, as things to be picked from it whole.</summary>
    private readonly struct Lanes(ArrayValue array, bool byColumn)
    {
        public int Count => byColumn ? array.Columns : array.Rows;

        /// <summary>How many there are with all those the last one stands for.</summary>
        public int FullCount => byColumn ? array.FullColumns : array.FullRows;

        /// <summary>How many values a lane may have an index for.</summary>
        public int Depth => byColumn ? array.Rows : array.Columns;

        public CellValue At(int lane, int depth) => byColumn ? array.At(depth, lane) : array.At(lane, depth);

        /// <summary>The name of the function an element is, which tells it from any other.</summary>
        public string? FunctionAt(int lane, int depth) => array.Referents is null ? null
            : (byColumn ? array.LambdaAt(depth, lane) : array.LambdaAt(lane, depth))?.ToString();

        /// <summary>Puts together an array of the lanes at the places given, in that order.</summary>
        /// <param name="places">The lanes to pick.</param>
        /// <param name="fullCount">How many it makes with those the last one of them stands for.</param>
        public ArrayValue Pick(int[] places, int fullCount) => byColumn
            ? array.Take(array.Rows, places.Length, (row, column) => (row, places[column]), array.FullRows, fullCount)
            : array.Take(places.Length, array.Columns, (row, column) => (places[row], column), fullCount, array.FullColumns);
    }

    /// <summary>Compares lanes by all of their values.</summary>
    private sealed class SameLane(Lanes lanes, ExcelDateSystem dateSystem) : IEqualityComparer<int>
    {
        public bool Equals(int x, int y)
        {
            for (int i = 0; i < lanes.Depth; i++)
            {
                if (LookupSearch.Compare(lanes.At(x, i), lanes.At(y, i), dateSystem) != 0 ||
                    lanes.FunctionAt(x, i) != lanes.FunctionAt(y, i))
                {
                    return false;
                }
            }

            return true;
        }

        public int GetHashCode(int obj)
        {
            var hash = new HashCode();
            for (int i = 0; i < lanes.Depth; i++)
            {
                CellValue value = lanes.At(obj, i);
                switch (value.Kind)
                {
                    case CellValueKind.Text:
                        hash.Add(TextFolding.KeyOf(value.GetText()), StringComparer.OrdinalIgnoreCase);
                        break;
                    case CellValueKind.Boolean:
                        hash.Add(value.GetBoolean());
                        break;
                    case CellValueKind.Error:
                        hash.Add(value.GetError());
                        break;
                    case CellValueKind.Blank:
                        break;
                    default:
                        hash.Add(value.ToSerialNumber(dateSystem));
                        break;
                }
            }

            return hash.ToHashCode();
        }
    }
}
