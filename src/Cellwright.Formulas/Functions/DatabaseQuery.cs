namespace Cellwright.Formulas.Functions;

/// <summary>
/// The table shape the database functions share: records under a row of column names, and a
/// second table of conditions written the same way.
/// </summary>
/// <remarks>
/// Conditions side by side on one row must all hold; conditions on separate rows are
/// alternatives. That layout is the entire language of these functions — there is no other way
/// to say "and" or "or" to them, which is why one criteria table can be reused for several
/// queries and why a column of empty conditions has to mean "no condition" rather than "empty".
/// What stands below a heading the database does not have is a condition by itself: true lets
/// every record through. Excel works such a condition out for each record when it is a formula;
/// that is not supported, and the answer is <c>#VALUE!</c>.
/// </remarks>
internal readonly struct DatabaseQuery
{
    private readonly ArrayValue _database;
    private readonly int _criteriaRows;
    private readonly int _criteriaColumns;
    private readonly Condition[] _conditions;

    private DatabaseQuery(ArrayValue database, int records, ArrayValue criteria, Condition[] conditions)
    {
        _database = database;
        Records = records;
        _criteriaRows = criteria.Rows;
        _criteriaColumns = criteria.Columns;
        _conditions = conditions;
    }

    /// <summary>One condition cell, already interpreted. No record meets one without a column.</summary>
    private readonly record struct Condition(bool Stated, int Column, Criterion Test);

    /// <summary>
    /// How many records the database holds, its naming row aside. They end with the last row the
    /// sheet uses, however far the range goes on: <c>DCOUNTA(A1:C999,,E1:E2)</c> with <c>&lt;&gt;x</c>
    /// for a condition counts none of the empty rows below.
    /// </summary>
    public int Records { get; }

    /// <summary>
    /// Pairs each condition with the database column it names and interprets it once, rather
    /// than re-reading the criteria table for every record.
    /// </summary>
    /// <param name="database">The values of the database.</param>
    /// <param name="source">Where they were read.</param>
    /// <param name="criteria">The values of the conditions.</param>
    /// <param name="conditions">Where they were read.</param>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="query">The query, when the two fit together.</param>
    public static bool TryBuild(
        ArrayValue database, ReferenceValue? source, ArrayValue criteria, ReferenceValue? conditions, EvalContext context,
        out DatabaseQuery query)
    {
        query = default;
        if (database.Rows < 2 || criteria.Rows < 2)
            return false;

        Span<int> targets = criteria.Columns <= 32 ? stackalloc int[criteria.Columns] : new int[criteria.Columns];
        for (int column = 0; column < criteria.Columns; column++)
        {
            // A column stating nothing needs no name, so its heading is never looked up. That
            // is what lets a criteria range be wider than the conditions written into it.
            if (IsSilent(criteria, column))
            {
                targets[column] = -1;
                continue;
            }

            if (!TryFindColumn(database, criteria[0, column], context, out targets[column]) && HoldsFormula(conditions, column))
                return false;
        }

        int rows = source is null
            ? database.Rows
            : Math.Clamp((source.Sheet.UsedRange?.End.Row ?? 0) - source.FirstRow + 1, 1, database.Rows);
        query = new DatabaseQuery(database, rows - 1, criteria, Interpret(criteria, targets, context));
        return true;
    }

    /// <summary>Whether the conditions admit the record at <paramref name="record"/>, counted from zero.</summary>
    public bool Admits(int record)
    {
        for (int row = 1; row < _criteriaRows; row++)
        {
            if (RowAdmits(row, record))
                return true;
        }

        return false;
    }

    /// <summary>The value one record holds in one column.</summary>
    public CellValue Value(int record, int column) => _database[record + 1, column];

    /// <summary>
    /// Resolves the field argument: the name of a column, or its position counted from one. Text
    /// is always a name, even when it reads as a number.
    /// </summary>
    public static bool TryResolveField(ArrayValue database, in CellValue field, EvalContext context, out int column)
    {
        if (field.IsNumber || field.IsBoolean)
        {
            double position = field.IsBoolean ? (field.GetBoolean() ? 1 : 0) : Math.Floor(field.GetNumber());
            bool isColumn = position >= 1 && position <= database.Columns;
            column = isColumn ? (int)position - 1 : -1;
            return isColumn;
        }

        return TryFindColumn(database, field, context, out column);
    }

    private static Condition[] Interpret(ArrayValue criteria, ReadOnlySpan<int> targets, EvalContext context)
    {
        var conditions = new Condition[(criteria.Rows - 1) * criteria.Columns];
        for (int row = 1; row < criteria.Rows; row++)
        {
            for (int column = 0; column < criteria.Columns; column++)
            {
                CellValue cell = criteria[row, column];
                if (cell.IsBlank || (targets[column] < 0 && Coercion.ToBoolean(cell) is { IsBoolean: true } holds && holds.GetBoolean()))
                    continue;

                conditions[((row - 1) * criteria.Columns) + column] =
                    new Condition(true, targets[column], Criterion.Parse(cell, context.DateSystem, findsBeginnings: true));
            }
        }

        return conditions;
    }

    private bool RowAdmits(int row, int record)
    {
        int start = (row - 1) * _criteriaColumns;
        for (int column = 0; column < _criteriaColumns; column++)
        {
            ref readonly Condition condition = ref _conditions[start + column];
            if (condition.Stated && (condition.Column < 0 || !condition.Test.Matches(_database[record + 1, condition.Column])))
                return false;
        }

        return true;
    }

    private static bool IsSilent(ArrayValue criteria, int column)
    {
        for (int row = 1; row < criteria.Rows; row++)
        {
            if (!criteria[row, column].IsBlank)
                return false;
        }

        return true;
    }

    private static bool HoldsFormula(ReferenceValue? conditions, int column)
    {
        for (int row = conditions?.FirstRow + 1 ?? 1; row <= conditions?.LastRow; row++)
        {
            if (conditions.Sheet.Formulas.Get(row, conditions.FirstColumn + column) is not null)
                return true;
        }

        return false;
    }

    /// <summary>Finds a column by its heading as it reads: the text 2 also names one headed by the number.</summary>
    private static bool TryFindColumn(ArrayValue database, in CellValue name, EvalContext context, out int column)
    {
        column = -1;
        if (name.IsBlank || name.IsError)
            return false;

        string wanted = Coercion.ToText(name, context.DateSystem);
        for (int candidate = 0; candidate < database.Columns; candidate++)
        {
            CellValue heading = database[0, candidate];
            if (!heading.IsBlank && !heading.IsError && TextOrder.Compare(Coercion.ToText(heading, context.DateSystem), wanted) == 0)
            {
                column = candidate;
                return true;
            }
        }

        return false;
    }
}
