namespace Cellwright.Formulas.Functions;

/// <summary>What the aggregate of a cell is compared with, which <c>PERCENTOF</c> takes a share of.</summary>
internal enum GroupingWhole
{
    /// <summary>All rows of data in the same column of the table.</summary>
    Column,

    /// <summary>All of them in the same row.</summary>
    Row,

    /// <summary>All there are.</summary>
    All,

    /// <summary>Those of the group the column's one is a part of, in the same row.</summary>
    ParentColumn,

    /// <summary>Those of the group the row's one is a part of, in the same column.</summary>
    ParentRow,
}

/// <summary>
/// The table <c>GROUPBY</c> and <c>PIVOTBY</c> answer with: a line for each group on either side,
/// and where two of them meet an aggregate of the rows of data that belong to both.
/// </summary>
/// <remarks>
/// <para>
/// From top to bottom there are the names of the column fields, a row of values for each column
/// field, the names of the functions, and the names of the row fields and of the values. From left
/// to right there are the row fields, the names of the functions that have rows of their own,
/// and the names of the values if those rows are not all of the same one. Which of these there
/// are depends on the arguments.
/// </para>
/// <para>
/// With several columns of values and one function for all of them Excel leaves the total columns
/// of <c>PIVOTBY</c> empty, and so does this, though both sort the rows by what belongs there. With
/// <c>HSTACK(SUM,SUM)</c> they are filled. Among the subtotals it left empty there are some it has put
/// numbers of other cells in, and it mixes up the rows of a single function that stands beside its
/// own name as well. That is not repeated here.
/// </para>
/// </remarks>
internal sealed class GroupingTable
{
    private readonly GroupingSource _source;
    private readonly GroupingFunctionSet? _functions;
    private readonly GroupingAxis _rows;
    private readonly GroupingAxis _columns;
    private readonly EvalContext _context;
    private readonly Dictionary<(int RowLevel, int ColumnLevel), Dictionary<long, List<int>>> _members = [];
    private readonly Dictionary<(Group Row, Group Column, int Value), FormulaValue> _values = [];
    private readonly Dictionary<(Group Row, Group Column, int Item), CellValue> _results = [];

    /// <summary>Prepares a table.</summary>
    /// <param name="source">The rows of data.</param>
    /// <param name="functions">What to aggregate with; not needed without values.</param>
    /// <param name="rows">The groups down the side.</param>
    /// <param name="columns">The groups along the top.</param>
    /// <param name="context">Where the formula runs.</param>
    public GroupingTable(
        GroupingSource source, GroupingFunctionSet? functions, GroupingAxis rows, GroupingAxis columns, EvalContext context)
    {
        _source = source;
        _functions = source.Values is null ? null : functions;
        _rows = rows;
        _columns = columns;
        _context = context;
        Items = _functions is null ? 0 : Math.Max(_functions.Functions.Length, source.Values!.FullColumns);
    }

    /// <summary>What a function is handed besides the rows it aggregates.</summary>
    public GroupingWhole Whole { get; init; }

    /// <summary>How many levels of totals there are, negative if they come before what they add up.</summary>
    public int RowDepth { get; init; }

    /// <summary>The same for the columns.</summary>
    public int ColumnDepth { get; init; }

    /// <summary>What to sort the rows by.</summary>
    public GroupingOrder RowOrder { get; init; }

    /// <summary>What to sort the columns by.</summary>
    public GroupingOrder ColumnOrder { get; init; }

    /// <summary>Whether the fields are named.</summary>
    public bool ShowsNames { get; init; }

    /// <summary>How many aggregates there are where a row and a column meet.</summary>
    private int Items { get; }

    private bool IsVertical => _functions is { IsVertical: true };

    /// <summary>Whether total columns stay empty: one function for several columns of values has none.</summary>
    private bool LacksColumnTotals =>
        _functions is { IsVertical: false, Functions.Length: 1 } && Items > 1 && _columns.FieldCount > 0;

    /// <summary>Whether each row says which column of values it is of.</summary>
    private bool NamesValuesInRows => ShowsNames && IsVertical && _source.Values!.FullColumns > 1;

    /// <summary>Puts the table together, or returns an error if it is too large.</summary>
    public FormulaValue Build()
    {
        List<Group> rows = LinesOf(_rows, RowDepth, RowOrder, ofRows: true);
        List<Group> columns = LinesOf(_columns, ColumnDepth, ColumnOrder, ofRows: false);

        int inRow = IsVertical ? Items : 1;
        int inColumn = IsVertical ? 1 : Items == 0 && _columns.FieldCount > 0 ? 1 : Items;
        int left = _rows.FieldCount + (IsVertical ? 1 : 0) + (NamesValuesInRows ? 1 : 0);
        bool namesFunctions = _functions is { IsVertical: false, Labels: not null };
        bool sharesLastHeader = NamesValuesInRows && _columns.FieldCount > 0;
        int top = _columns.FieldCount + (ShowsNames && _columns.FieldCount > 0 ? 1 : 0) + (namesFunctions ? 1 : 0) +
            (ShowsNames && !sharesLastHeader ? 1 : 0);
        int lines = Items == 0 && _rows.FieldCount == 0 ? 0 : rows.Count;

        long height = top + ((long)lines * inRow);
        long width = left + ((long)columns.Count * inColumn);
        if (height * width > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Number);

        var cells = new CellValue[height * width];
        Array.Fill(cells, CellValue.Text(string.Empty));
        var table = new ArrayValue((int)height, (int)width, cells);

        // The headings.
        int at = 0;
        if (ShowsNames && _columns.FieldCount > 0)
        {
            // They stay with the first of the groups by name, wherever its results have put it.
            int first = columns.IndexOf(_columns.Leaves.First());
            Row(at++)[left + (first * inColumn)] = _source.JoinColumnNames(_context.DateSystem);
        }

        for (int field = 1; field <= _columns.FieldCount; field++, at++)
        {
            for (int column = left; column < width; column++)
                Row(at)[column] = LabelOf(_columns, columns[(column - left) / inColumn], field, ColumnDepth);
        }

        if (namesFunctions)
        {
            for (int column = left; column < width; column++)
                Row(at)[column] = _functions!.Labels![Math.Min((column - left) % inColumn, _functions.Labels.Length - 1)];
            at++;
        }

        if (ShowsNames)
        {
            Span<CellValue> names = Row(sharesLastHeader ? at - 1 : at++);
            for (int field = 0; field < _rows.FieldCount; field++)
                names[field] = _source.RowNameAt(field);
            for (int column = left; column < width && !NamesValuesInRows && Items > 0; column++)
                names[column] = _source.ValueNameAt(ValueOf((column - left) % inColumn));
        }

        // The groups, each with one row or with one for every function.
        for (int line = 0; line < lines; line++)
        {
            for (int part = 0; part < inRow; part++, at++)
            {
                Span<CellValue> row = Row(at);
                for (int field = 1; field <= _rows.FieldCount; field++)
                    row[field - 1] = LabelOf(_rows, rows[line], field, RowDepth);
                if (IsVertical)
                    row[_rows.FieldCount] = _functions!.Labels![Math.Min(part, _functions.Labels.Length - 1)];
                if (NamesValuesInRows)
                    row[_rows.FieldCount + 1] = _source.ValueNameAt(ValueOf(part));

                for (int column = left; column < width && Items > 0; column++)
                {
                    (int group, int item) = Math.DivRem(column - left, inColumn);
                    if (!LacksColumnTotals || _columns.IsLeaf(columns[group]))
                        row[column] = ResultOf(rows[line], columns[group], IsVertical ? part : item);
                }
            }
        }

        return FormulaValue.Array(table);

        Span<CellValue> Row(int row) => cells.AsSpan(row * (int)width, (int)width);
    }

    /// <summary>
    /// The groups with a line of their own, in the order of the lines. All that the fields together
    /// make have one, and of the others those with a total.
    /// </summary>
    private List<Group> LinesOf(GroupingAxis axis, int depth, GroupingOrder order, bool ofRows)
    {
        var lines = new List<Group>();
        if (order.IsOfTable)
        {
            // Among equal results the first parts of all groups come before the second ones.
            bool isByResult = order.Item >= 0 && Items > 0;
            IEnumerable<Group> leaves = isByResult ? axis.Leaves.OrderBy(leaf => leaf.Place) : axis.Leaves;
            lines.AddRange(leaves.Order(Comparer<Group>.Create(
                (left, right) => isByResult ? CompareResults(left, right) : CompareFields(left, right))));
            if (depth != 0)
                lines.Insert(depth < 0 ? 0 : lines.Count, axis.All);
            return lines;
        }

        // Without a column of totals there is nothing in a row to sort it by.
        bool byResult = order.Item >= 0 && Items > 0 &&
            !(ofRows && _columns.FieldCount > 0 && ColumnDepth == 0);
        Add(axis.All);
        return lines;

        void Add(Group group)
        {
            bool isLeaf = axis.IsLeaf(group);
            bool hasTotal = !isLeaf && Math.Abs(depth) > group.Level;
            if (isLeaf || (hasTotal && depth < 0))
                lines.Add(group);

            // Columns are sorted by their totals, so those without one stay where they are.
            IEnumerable<Group> parts = group.Parts;
            if (byResult && group.Parts.Count > 1 &&
                (ofRows || group.Level + 1 == axis.FieldCount || Math.Abs(depth) > group.Level + 1))
            {
                parts = parts.Order(Comparer<Group>.Create((left, right) => CompareResults(left, right)));
            }

            foreach (Group part in parts)
                Add(part);
            if (hasTotal && depth > 0)
                lines.Add(group);
        }

        int CompareResults(Group left, Group right) => order.Direction * LookupSearch.Compare(
            ofRows ? ResultOf(left, _columns.All, order.Item) : ResultOf(_rows.All, left, order.Item),
            ofRows ? ResultOf(right, _columns.All, order.Item) : ResultOf(_rows.All, right, order.Item),
            _context.DateSystem);

        int CompareFields(Group left, Group right)
        {
            foreach (int field in order.Fields)
            {
                int compared = left.At(Math.Abs(field)).Rank.CompareTo(right.At(Math.Abs(field)).Rank);
                if (compared != 0)
                    return field < 0 ? -compared : compared;
            }

            return 0;
        }
    }

    private static CellValue LabelOf(GroupingAxis axis, Group group, int field, int depth) =>
        group.Level >= field ? group.At(field).Label
        : group.Level == 0 && field == 1 && axis.FieldCount > 0
            ? CellValue.Text(Math.Abs(depth) > 1 ? "Grand Total" : "Total")
            : CellValue.Text(string.Empty);

    /// <summary>Which column of values an aggregate is of.</summary>
    private int ValueOf(int item) => _source.Values!.FullColumns == 1 ? 0 : item;

    /// <summary>An aggregate, or an empty text where no row of data belongs to both groups.</summary>
    private CellValue ResultOf(Group row, Group column, int item)
    {
        if (_results.TryGetValue((row, column, item), out CellValue result))
            return result;

        _context.CancellationToken.ThrowIfCancellationRequested();
        LambdaValue function = _functions!.Functions[_functions.Functions.Length == 1 ? 0 : item];
        int value = ValueOf(item);
        if (!TryGetValues(row, column, value, out FormulaValue values))
        {
            result = CellValue.Text(string.Empty);
        }
        else
        {
            FormulaValue answer;
            if (GroupingFunctionSet.NeedsWhole(function))
            {
                (Group wholeRow, Group wholeColumn) = Whole switch
                {
                    GroupingWhole.Column => (_rows.All, column),
                    GroupingWhole.Row => (row, _columns.All),
                    GroupingWhole.ParentColumn => (row, column.Parent ?? column),
                    GroupingWhole.ParentRow => (row.Parent ?? row, column),
                    _ => (_rows.All, _columns.All),
                };
                TryGetValues(wholeRow, wholeColumn, value, out FormulaValue whole);
                answer = _context.InvokeLambda(function, [values, whole]);
            }
            else
            {
                answer = _context.InvokeLambda(function, [values]);
            }

            // One value it has to be, and not even an array of one or the cell it is in will do.
            result = answer.Kind switch
            {
                FormulaValueKind.Scalar => answer.AsScalar,
                FormulaValueKind.Lambda => CellValue.Error(ExcelError.Calc),
                _ => CellValue.Error(ExcelError.Value),
            };
        }

        _results.Add((row, column, item), result);
        return result;
    }

    /// <summary>The values of the rows of data that belong to two groups, in the order they came.</summary>
    private bool TryGetValues(Group row, Group column, int value, out FormulaValue values)
    {
        if (_values.TryGetValue((row, column, value), out values))
            return true;

        if (!_members.TryGetValue((row.Level, column.Level), out Dictionary<long, List<int>>? members))
        {
            members = [];
            int[] ofRows = _rows.NumbersAt(row.Level);
            int[] ofColumns = _columns.NumbersAt(column.Level);
            for (int place = 0; place < ofRows.Length; place++)
            {
                long key = ((long)ofRows[place] << 32) | (uint)ofColumns[place];
                if (!members.TryGetValue(key, out List<int>? places))
                    members.Add(key, places = []);
                places.Add(place);
            }

            _members.Add((row.Level, column.Level), members);
        }

        if (!members.TryGetValue(((long)row.Number << 32) | (uint)column.Number, out List<int>? own))
            return false;

        values = FormulaValue.Array(_source.ValuesAt(own, value));
        _values.Add((row, column, value), values);
        return true;
    }
}
