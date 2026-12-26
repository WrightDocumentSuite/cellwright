namespace Cellwright.Formulas;

/// <summary>
/// A rectangle of values held in memory: the result of an array constant or of reading a
/// range into a function that needs random access.
/// </summary>
/// <remarks>
/// Instances are immutable by contract. A materialized range is shared by every formula
/// reading it, so writing into <see cref="Values"/> would corrupt unrelated results; code
/// that transforms an array builds a new one instead.
/// <para>
/// What came from whole columns, or from any range that goes on far below the used part of its
/// sheet, holds only that part and one row more. This last row stands for all the rest: they are
/// all empty, and whatever is computed from one of them comes out the same for the others. The
/// same goes for the last column of whole rows. The one exception is <see cref="CountsOn"/>.
/// </para>
/// </remarks>
internal sealed class ArrayValue
{
    /// <summary>Largest array the engine will materialize, guarding against runaway formulas.</summary>
    public const int MaxCells = 4_000_000;

    public ArrayValue(int rows, int columns, CellValue[] values, object?[]? referents = null)
    {
        Rows = FullRows = rows;
        Columns = FullColumns = columns;
        Values = values;
        Referents = referents;
    }

    public int Rows { get; }

    public int Columns { get; }

    public CellValue[] Values { get; }

    /// <summary>
    /// What the elements stand for that have no value of their own. That is a
    /// <see cref="ReferenceValue"/> when <c>OFFSET</c> or <c>INDIRECT</c> was given several positions
    /// at once, and a <see cref="LambdaValue"/> in <c>HSTACK(SUM,MAX)</c>. As a value such an element
    /// is <c>#VALUE!</c>; only what works with ranges or calls functions can make something of it.
    /// </summary>
    public object?[]? Referents { get; }

    /// <summary>How many rows there are with all those the last one stands for.</summary>
    public int FullRows { get; init; }

    /// <summary>How many columns there are with all those the last one stands for.</summary>
    public int FullColumns { get; init; }

    /// <summary>The first error among the elements, row by row.</summary>
    public ExcelError? FirstError
    {
        get
        {
            foreach (ref readonly CellValue value in Values.AsSpan())
            {
                if (value.IsError)
                    return value.GetError();
            }

            return null;
        }
    }

    /// <summary>Whether the last row or column stands for more than itself.</summary>
    public bool IsCut => FullRows > Rows || FullColumns > Columns;

    /// <summary>
    /// Whether what follows the last row is not like it but goes on counting from it, which is
    /// what <c>ROW(A:A)</c> does. A position is read right all the same, but whoever goes through
    /// the elements needs them <see cref="Counted"/>.
    /// </summary>
    public bool CountsOn { get; init; }

    /// <summary>
    /// Whether these are cells of another workbook. Its values are all there is of it, but to a
    /// function they are a range: <c>COUNTIF</c> takes them whole, unlike any other array.
    /// </summary>
    public bool IsRange { get; init; }

    public int Count => Rows * Columns;

    /// <summary>How many elements there are with all those the last row and column stand for.</summary>
    public long FullCount => (long)FullRows * FullColumns;

    public CellValue this[int row, int column] => Values[(row * Columns) + column];

    /// <summary>Wraps a single value as a one-by-one array.</summary>
    public static ArrayValue Single(CellValue value) => new(1, 1, [value]);

    /// <summary>Wraps a function as a one-by-one array.</summary>
    public static ArrayValue Single(LambdaValue lambda) => new(1, 1, [CellValue.Error(ExcelError.Value)], [lambda]);

    /// <summary>The array as cells show it, for which there is no way to show a function.</summary>
    public ArrayValue ToShow()
    {
        if (Referents is null || !Array.Exists(Referents, static referent => referent is LambdaValue))
            return this;

        var values = (CellValue[])Values.Clone();
        for (int i = 0; i < values.Length; i++)
        {
            if (Referents[i] is LambdaValue)
                values[i] = CellValue.Error(ExcelError.Calc);
        }

        return new ArrayValue(Rows, Columns, values, Referents) { FullRows = FullRows, FullColumns = FullColumns };
    }

    /// <summary>The values read from a reference, with a note of how much of it was left out.</summary>
    public ArrayValue CutFrom(ReferenceValue reference) =>
        reference.FullRows == Rows && reference.FullColumns == Columns
            ? this
            : new ArrayValue(Rows, Columns, Values)
            {
                FullRows = reference.FullRows,
                FullColumns = reference.FullColumns,
            };

    /// <summary>One row of the array.</summary>
    public ArrayValue RowAt(int row) => Take(1, Columns, (_, column) => (row, column), 1, FullColumns);

    /// <summary>One column of the array.</summary>
    public ArrayValue ColumnAt(int column) => Take(Rows, 1, (row, _) => (row, column), FullRows, 1);

    /// <summary>The array with its rows turned into columns.</summary>
    public ArrayValue Transpose() =>
        Take(Columns, Rows, static (row, column) => (column, row), FullColumns, FullRows);

    /// <summary>
    /// The array with more of the rows its last one stands for, for sources that were cut at the
    /// used part of different sheets and are gone through side by side.
    /// </summary>
    public ArrayValue PaddedTo(int rows, int columns) => rows == Rows && columns == Columns
        ? this
        : Take(rows, columns, static (row, column) => (row, column), Math.Max(rows, FullRows), Math.Max(columns, FullColumns));

    /// <summary>The array with every element written out, or <see langword="null"/> when there are too many.</summary>
    public ArrayValue? Expanded()
    {
        if (!IsCut)
            return this;
        return (long)FullRows * FullColumns > MaxCells ? null : PaddedTo(FullRows, FullColumns);
    }

    /// <summary>The array with the numbers written out that it would otherwise count on to.</summary>
    public ArrayValue Counted() => CountsOn ? Expanded()! : this;

    /// <summary>Puts together an array from elements of this one.</summary>
    /// <param name="rows">How many rows the new array holds.</param>
    /// <param name="columns">How many columns it holds.</param>
    /// <param name="from">Where in this array an element of the new one is.</param>
    /// <param name="fullRows">How many rows there are with those the last one stands for.</param>
    /// <param name="fullColumns">How many columns there are with those the last one stands for.</param>
    public ArrayValue Take(
        int rows, int columns, Func<int, int, (int Row, int Column)> from, int fullRows, int fullColumns)
    {
        var values = new CellValue[rows * columns];
        object?[]? referents = Referents is null ? null : new object?[values.Length];
        for (int row = 0, at = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++, at++)
            {
                (int sourceRow, int sourceColumn) = from(row, column);
                values[at] = At(sourceRow, sourceColumn);
                if (referents is not null)
                    referents[at] = Referents![IndexOf(sourceRow, sourceColumn)];
            }
        }

        return new ArrayValue(rows, columns, values, referents) { FullRows = fullRows, FullColumns = fullColumns };
    }

    /// <summary>Puts together an array from elements of several others.</summary>
    /// <param name="rows">How many rows the new array holds.</param>
    /// <param name="columns">How many columns it holds.</param>
    /// <param name="from">Where an element of the new array comes from, asked for row by row.</param>
    /// <param name="otherwise">What stands where no element comes from anywhere.</param>
    /// <param name="fullRows">How many rows there are with those the last one stands for.</param>
    /// <param name="fullColumns">How many columns there are with those the last one stands for.</param>
    public static ArrayValue Compose(
        int rows, int columns, Func<int, int, ElementSource> from, FormulaValue otherwise, int fullRows, int fullColumns)
    {
        var values = new CellValue[rows * columns];
        object?[]? referents = null;
        ArrayValue rest = otherwise.IsLambda ? Single(otherwise.AsLambda) : Single(otherwise.AsScalar);
        for (int row = 0, at = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++, at++)
            {
                ElementSource source = from(row, column);
                if (source.Array is null)
                    source = new ElementSource(rest, 0, 0);

                ArrayValue array = source.Array!;
                values[at] = array.At(source.Row, source.Column);
                if (array.Referents is not null)
                    (referents ??= new object?[values.Length])[at] = array.Referents[array.IndexOf(source.Row, source.Column)];
            }
        }

        return new ArrayValue(rows, columns, values, referents) { FullRows = fullRows, FullColumns = fullColumns };
    }

    /// <summary>The value at a position, which may be one the last row stands for.</summary>
    public CellValue At(int row, int column)
    {
        CellValue value = Values[IndexOf(row, column)];
        int further = CountsOn ? Math.Max(row - Rows, column - Columns) + 1 : 0;
        return further > 0 ? CellValue.Number(value.GetNumber() + further) : value;
    }

    /// <summary>How many elements one stands for: only in the last row or column can it be more than itself.</summary>
    public int WeightAt(int index)
    {
        if (!IsCut)
            return 1;

        int rows = index / Columns == Rows - 1 ? FullRows - Rows + 1 : 1;
        int columns = index % Columns == Columns - 1 ? FullColumns - Columns + 1 : 1;
        return (int)Math.Min((long)rows * columns, int.MaxValue);
    }

    /// <summary>
    /// Reads an element the way array arithmetic does: a single row or column is reused
    /// along its degenerate axis, matching Excel's broadcasting.
    /// </summary>
    public CellValue Broadcast(int row, int column) => TryRepeat(ref row, ref column)
        ? At(row, column)
        : CellValue.Error(ExcelError.NotAvailable);

    /// <summary>The range an element stands for, reused along a single row or column as in <see cref="Broadcast"/>.</summary>
    public ReferenceValue? ReferenceAt(int row, int column) => ReferentAt(row, column) as ReferenceValue;

    /// <summary>The function an element is, reused as in <see cref="Broadcast"/>.</summary>
    public LambdaValue? LambdaAt(int row, int column) => ReferentAt(row, column) as LambdaValue;

    /// <summary>An element for what it is: a value, a range or a function.</summary>
    public FormulaValue ElementAt(int row, int column) => ReferentAt(row, column) switch
    {
        ReferenceValue range => FormulaValue.Reference(range),
        LambdaValue lambda => FormulaValue.Lambda(lambda),
        _ => FormulaValue.Scalar(Broadcast(row, column)),
    };

    private object? ReferentAt(int row, int column) =>
        Referents is not null && TryRepeat(ref row, ref column) ? Referents[IndexOf(row, column)] : null;

    private bool TryRepeat(ref int row, ref int column)
    {
        if (FullRows == 1)
            row = 0;
        if (FullColumns == 1)
            column = 0;
        return row < FullRows && column < FullColumns;
    }

    private int IndexOf(int row, int column) => (Math.Min(row, Rows - 1) * Columns) + Math.Min(column, Columns - 1);

    /// <inheritdoc/>
    public override string ToString() => $"{{{Rows}x{Columns}}}";
}

/// <summary>An element of an array, or of none.</summary>
internal readonly record struct ElementSource(ArrayValue? Array, int Row, int Column);

/// <summary>What there is after the last row an array holds, for one computed from an array that counts on.</summary>
internal enum ArrayRest : byte
{
    /// <summary>More of the same.</summary>
    IsAlike,

    /// <summary>Numbers that go on counting from the last one held.</summary>
    CountsOn,

    /// <summary>Something else in every row, which can only be written out.</summary>
    Differs,
}

/// <summary>
/// The rectangle several arrays make when they are laid over each other to be gone through
/// element by element: as tall as the tallest and as wide as the widest of them.
/// </summary>
internal struct ArrayOverlay
{
    private int _neededRows;
    private int _neededColumns;

    public static ArrayOverlay Of(params ReadOnlySpan<ArrayValue?> arrays)
    {
        var overlay = default(ArrayOverlay);
        foreach (ArrayValue? array in arrays)
        {
            if (array is not null)
                overlay.Add(array);
        }

        return overlay;
    }

    /// <summary>How many rows there are with those the last one stands for.</summary>
    public int FullRows { get; private set; }

    /// <summary>How many columns there are with those the last one stands for.</summary>
    public int FullColumns { get; private set; }

    /// <summary>How many rows have to be computed.</summary>
    public readonly int Rows => Math.Clamp(_neededRows, 1, Math.Max(FullRows, 1));

    /// <summary>How many columns have to be computed.</summary>
    public readonly int Columns => Math.Clamp(_neededColumns, 1, Math.Max(FullColumns, 1));

    /// <summary>Whether there are too many elements to compute, as in whole columns laid over whole rows.</summary>
    public readonly bool IsTooLarge =>
        (FullRows > Rows && FullColumns > Columns) || (long)Rows * Columns > ArrayValue.MaxCells;

    /// <summary>Whether what is computed last stands for more than itself.</summary>
    public readonly bool IsCut => FullRows > Rows || FullColumns > Columns;

    /// <summary>Whether every element could be written out if need be, which an array that counts on has to allow.</summary>
    public readonly bool FitsInFull => (long)FullRows * FullColumns <= ArrayValue.MaxCells;

    /// <summary>How many elements stand for more than themselves: the last row, or the last column.</summary>
    public readonly int Lanes => FullRows > Rows ? Columns : Rows;

    /// <summary>Where one of these elements is.</summary>
    public readonly (int Row, int Column) LastHeld(int lane) =>
        FullRows > Rows ? (Rows - 1, lane) : (lane, Columns - 1);

    /// <summary>Where the last of the elements is that it stands for.</summary>
    public readonly (int Row, int Column) LastOfAll(int lane) =>
        FullRows > Rows ? (FullRows - 1, lane) : (lane, FullColumns - 1);

    private void Add(ArrayValue array)
    {
        (FullRows, _neededRows) = Extend(FullRows, _neededRows, array.FullRows, array.Rows);
        (FullColumns, _neededColumns) = Extend(FullColumns, _neededColumns, array.FullColumns, array.Columns);
    }

    // Where a shorter array ends there is one position more to compute: from there on every one of
    // them lacks it. A single row does not end, it is repeated.
    private static (int Full, int Needed) Extend(int full, int needed, int arrayFull, int arrayHolds)
    {
        if (arrayFull == full)
            return (full, Math.Max(needed, arrayHolds));

        int shorter = Math.Min(full, arrayFull);
        int end = shorter > 1 ? shorter + 1 : 1;
        return arrayFull > full
            ? (arrayFull, Math.Max(arrayHolds, end))
            : (full, Math.Max(needed, end));
    }
}
