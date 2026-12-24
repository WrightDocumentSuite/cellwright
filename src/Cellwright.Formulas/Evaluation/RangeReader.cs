using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>
/// Walks the cells of a reference in row-major order across every area of a union, reading
/// straight from the worksheet's column slices. No intermediate collection is built, so a
/// <c>SUM</c> over a large range allocates nothing.
/// </summary>
internal ref struct ReferenceEnumerator
{
    private readonly EvalContext _context;
    private ReferenceValue? _area;
    private int _row;
    private int _column;

    public ReferenceEnumerator(ReferenceValue reference, EvalContext context)
    {
        _context = context;
        _area = reference;
        _row = reference.FirstRow;
        _column = reference.FirstColumn - 1;
    }

    /// <summary>Value of the cell the enumerator stands on.</summary>
    public CellValue Current { get; private set; }

    /// <summary>Position of the cell the enumerator stands on.</summary>
    public CellRef Position => new(_row, _column);

    /// <summary>Sheet of the cell the enumerator stands on.</summary>
    public readonly Worksheet Sheet => _area!.Sheet;

    /// <summary>
    /// How many cells there are of the current one's kind: whole columns are read as far as they
    /// are in use and one row further, which stands for all the empty rows after it.
    /// </summary>
    public readonly int Weight
    {
        get
        {
            int rows = _row == _area!.LastRow ? _area.EndRow - _area.LastRow + 1 : 1;
            int columns = _column == _area.LastColumn ? _area.EndColumn - _area.LastColumn + 1 : 1;
            return (int)Math.Min((long)rows * columns, int.MaxValue);
        }
    }

    public readonly ReferenceEnumerator GetEnumerator() => this;

    public bool MoveNext()
    {
        while (_area is not null)
        {
            _column++;
            if (_column > _area.LastColumn)
            {
                _column = _area.FirstColumn;
                _row++;
            }

            if (_row > _area.LastRow)
            {
                _area = _area.Next;
                if (_area is null)
                    return false;
                _row = _area.FirstRow;
                _column = _area.FirstColumn;
            }

            Current = _context.ReadCell(_area.Sheet, _row, _column);
            return true;
        }

        return false;
    }
}

/// <summary>
/// Helpers for turning references and arrays into the shapes functions expect.
/// </summary>
internal static class RangeReader
{
    /// <summary>Total number of cells a reference covers, across all areas of a union.</summary>
    public static long CountCells(ReferenceValue reference)
    {
        long total = 0;
        for (ReferenceValue? area = reference; area is not null; area = area.Next)
            total += (long)area.RowCount * area.ColumnCount;
        return total;
    }

    /// <summary>Materializes a reference into an array, guarding against runaway sizes.</summary>
    public static ArrayValue? ToArray(ReferenceValue reference, EvalContext context) =>
        Materialize(reference, context)?.Array;

    /// <summary>
    /// Reads a reference into a rectangle, reusing the cached copy when the same range was
    /// already read and nothing has been written into it since. The returned handle also
    /// carries the lookup indexes, so callers doing exact matches can avoid scanning.
    /// </summary>
    /// <returns>The rectangle, or <see langword="null"/> when there are several or it is too large.</returns>
    public static CachedRange? Materialize(ReferenceValue reference, EvalContext context)
    {
        long cells = (long)reference.RowCount * reference.ColumnCount;
        if (cells > ArrayValue.MaxCells || reference.Next is not null)
            return null;

        bool cacheable = cells >= RangeCache.MinCells;
        var key = new RangeKey(
            reference.Sheet.Id, reference.FirstRow, reference.FirstColumn, reference.LastRow, reference.LastColumn);
        if (cacheable && context.Ranges.TryGet(key, out CachedRange hit))
            return hit;

        var values = new CellValue[cells];
        int index = 0;
        for (int row = reference.FirstRow; row <= reference.LastRow; row++)
        {
            for (int column = reference.FirstColumn; column <= reference.LastColumn; column++)
                values[index++] = context.ReadCell(reference.Sheet, row, column);
        }

        var materialized = new CachedRange(key, new ArrayValue(reference.RowCount, reference.ColumnCount, values));
        if (cacheable)
            context.Ranges.Add(materialized);

        return materialized;
    }

    /// <summary>
    /// Applies implicit intersection: a reference used where a single value is expected is
    /// narrowed to the row or column of the formula's own cell. A formula entered with
    /// Ctrl+Shift+Enter has no such row or column and takes the first cell.
    /// </summary>
    public static CellValue Intersect(ReferenceValue reference, EvalContext context)
    {
        ReferenceValue? cell = context.Reading == FormulaReading.ArrayEntered && reference.Next is null
            ? FirstCellOf(reference)
            : IntersectionOf(reference, context);
        return cell is not null
            ? context.ReadCell(cell.Sheet, cell.FirstRow, cell.FirstColumn)
            : CellValue.Error(reference.ErrorAsValue);
    }

    /// <summary>
    /// The one cell of a range that lines up with the formula's own, or <see langword="null"/>
    /// when the range lies elsewhere, has several rows and columns or several areas.
    /// </summary>
    public static ReferenceValue? IntersectionOf(ReferenceValue reference, EvalContext context)
    {
        if (reference.IsSingleCell)
            return reference;
        if (reference.Next is not null)
            return null;

        CellRef cell = context.Cell;
        if (reference.FullRows == 1 && cell.Column >= reference.FirstColumn && cell.Column <= reference.EndColumn)
            return CellOf(reference, reference.FirstRow, cell.Column);
        if (reference.FullColumns == 1 && cell.Row >= reference.FirstRow && cell.Row <= reference.EndRow)
            return CellOf(reference, cell.Row, reference.FirstColumn);
        return null;
    }

    /// <summary>The top left cell of a range.</summary>
    public static ReferenceValue FirstCellOf(ReferenceValue reference) =>
        reference.IsSingleCell ? reference : CellOf(reference, reference.FirstRow, reference.FirstColumn);

    private static ReferenceValue CellOf(ReferenceValue range, int row, int column) =>
        new(range.Sheet, row, column, row, column);
}
