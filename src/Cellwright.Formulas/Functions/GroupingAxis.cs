namespace Cellwright.Formulas.Functions;

/// <summary>
/// Rows of data that have the same values in the first fields of an axis: all of them at level 0,
/// those with the same value in the first field at level 1, and so on.
/// </summary>
internal sealed class Group(Group? parent, int number, int rank, CellValue label)
{
    /// <summary>The group this one is a part of.</summary>
    public Group? Parent { get; } = parent;

    /// <summary>How many fields all of its rows agree in.</summary>
    public int Level { get; } = parent is null ? 0 : parent.Level + 1;

    /// <summary>Its number among the groups of its level.</summary>
    public int Number { get; } = number;

    /// <summary>The place of its value in the order of the last field they agree in.</summary>
    public int Rank { get; } = rank;

    /// <summary>The value in that field, as the first of the rows has it.</summary>
    public CellValue Label { get; } = label;

    /// <summary>How many parts of the same group come before it.</summary>
    public int Place { get; } = parent?.Parts.Count ?? 0;

    /// <summary>The groups the next field divides it into.</summary>
    public List<Group> Parts { get; } = [];

    /// <summary>The group of a level that this one is, or is a part of.</summary>
    public Group At(int level)
    {
        Group group = this;
        while (group.Level > level)
            group = group.Parent!;
        return group;
    }
}

/// <summary>
/// What <c>GROUPBY</c> and <c>PIVOTBY</c> make of the fields for one side of their table: groups in
/// groups, and for every row the ones it belongs to.
/// </summary>
internal sealed class GroupingAxis
{
    private readonly int[][] _numbers;

    /// <summary>Sorts the rows by the fields and divides them up.</summary>
    /// <param name="fields">The fields, or <see langword="null"/> if there are none.</param>
    /// <param name="rows">Which rows of the fields are data.</param>
    /// <param name="directions">1 or -1 for each field.</param>
    /// <param name="dateSystem">The date system of the workbook.</param>
    public GroupingAxis(ArrayValue? fields, int[] rows, int[] directions, ExcelDateSystem dateSystem)
    {
        FieldCount = directions.Length;
        var ranks = new int[FieldCount][];
        _numbers = new int[FieldCount + 1][];
        _numbers[0] = new int[rows.Length];
        for (int field = 0; field < FieldCount; field++)
        {
            ranks[field] = RanksOf(fields!, field, rows, dateSystem);
            _numbers[field + 1] = new int[rows.Length];
        }

        var places = new int[rows.Length];
        for (int i = 0; i < places.Length; i++)
            places[i] = i;
        Array.Sort(places, (left, right) =>
        {
            for (int field = 0; field < ranks.Length; field++)
            {
                int a = ranks[field][left];
                int b = ranks[field][right];
                if (a != b)
                    return a is Empty || b is Empty ? a.CompareTo(b) : directions[field] * a.CompareTo(b);
            }

            return left.CompareTo(right);
        });

        // The rows of a group follow one another now, and those that are equal in the order they came.
        var counts = new int[FieldCount + 1];
        Group last = All;
        foreach (int place in places)
        {
            int same = 0;
            while (same < last.Level && last.At(same + 1).Rank == ranks[same][place])
                same++;

            Group group = last.At(same);
            for (int field = same; field < FieldCount; field++)
            {
                var part = new Group(group, counts[field + 1]++, ranks[field][place], fields!.At(rows[place], field));
                group.Parts.Add(part);
                group = part;
            }

            last = group;
            for (int level = 1; level <= FieldCount; level++)
                _numbers[level][place] = last.At(level).Number;
        }
    }

    // Empty cells come last, whichever way the others are sorted.
    private const int Empty = int.MaxValue;

    public int FieldCount { get; }

    /// <summary>The group of all rows.</summary>
    public Group All { get; } = new(null, 0, 0, CellValue.Blank);

    /// <summary>For every row the number of its group at a level.</summary>
    public int[] NumbersAt(int level) => _numbers[level];

    /// <summary>The groups that all the fields together make.</summary>
    public IEnumerable<Group> Leaves => LeavesOf(All);

    public bool IsLeaf(Group group) => group.Level == FieldCount;

    private IEnumerable<Group> LeavesOf(Group group) => IsLeaf(group) ? [group] : group.Parts.SelectMany(LeavesOf);

    /// <summary>
    /// For every row the place of its value among all there are in a field. Values that count as
    /// the same share it: <c>a</c> and <c>A</c>, a date and its number.
    /// </summary>
    private static int[] RanksOf(ArrayValue fields, int field, int[] rows, ExcelDateSystem dateSystem)
    {
        var numbers = new Dictionary<CellValue, int>();
        var values = new List<CellValue>();
        var ranks = new int[rows.Length];
        for (int i = 0; i < rows.Length; i++)
        {
            CellValue value = fields.At(rows[i], field);
            if (!numbers.TryGetValue(value, out ranks[i]))
            {
                ranks[i] = values.Count;
                numbers.Add(value, values.Count);
                values.Add(value);
            }
        }

        var order = new int[values.Count];
        for (int i = 0; i < order.Length; i++)
            order[i] = i;
        Array.Sort(order, (left, right) =>
            LookupSearch.Compare(values[left], values[right], dateSystem) is int compared and not 0 ? compared : left.CompareTo(right));

        var rankOf = new int[values.Count];
        for (int i = 0; i < order.Length; i++)
        {
            rankOf[order[i]] = values[order[i]].IsBlank ? Empty
                : i > 0 && LookupSearch.Compare(values[order[i - 1]], values[order[i]], dateSystem) == 0 ? rankOf[order[i - 1]]
                : i;
        }

        for (int i = 0; i < ranks.Length; i++)
            ranks[i] = rankOf[ranks[i]];
        return ranks;
    }
}
