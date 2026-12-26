namespace Cellwright.Formulas;

/// <summary>
/// The range or the array a lookup works on. Of a range only the line that is searched is read
/// and the cell that is found, so a table of a million rows costs no more than its first column.
/// </summary>
internal readonly struct LookupArea
{
    private readonly ReferenceValue? _range;
    private readonly ArrayValue? _array;

    public LookupArea(in FormulaValue value)
    {
        if (value.IsReference)
            _range = value.AsReference;
        else
            _array = value.IsArray ? value.AsArray : value.IsLambda ? ArrayValue.Single(value.AsLambda) : ArrayValue.Single(value.AsScalar);
    }

    public int Rows => _range?.FullRows ?? _array!.FullRows;

    public int Columns => _range?.FullColumns ?? _array!.FullColumns;

    /// <summary>Whether there is but one row or one column.</summary>
    public bool IsLine => Rows == 1 || Columns == 1;

    /// <summary>The direction to go through a line in.</summary>
    public LookupAxis Axis => Columns == 1 ? LookupAxis.FirstColumn : LookupAxis.FirstRow;

    /// <summary>
    /// The first column or row. A range also hands back its cache entry, which may have an index.
    /// </summary>
    public LookupLine Line(LookupAxis axis, EvalContext context, out CachedRange? source)
    {
        source = null;
        if (_range is null)
            return new LookupLine(_array!.Counted(), axis);

        bool isAlone = _range.Next is null && (axis == LookupAxis.FirstColumn ? Columns : Rows) == 1;
        ReferenceValue first = isAlone ? _range : axis == LookupAxis.FirstColumn ? _range.ColumnAt(0) : _range.RowAt(0);
        source = RangeReader.Materialize(first, context)!;
        return new LookupLine(source.Array.CutFrom(first), axis);
    }

    /// <summary>The value at a position.</summary>
    public CellValue At(int row, int column, EvalContext context) => _range is null
        ? _array!.At(row, column)
        : context.ReadCell(_range.Sheet, _range.FirstRow + row, _range.FirstColumn + column);

    /// <summary>A whole row, or a whole column: a reference to it, an array, or a value when it is one of an array.</summary>
    public FormulaValue LineAt(int index, bool row)
    {
        if (_range is not null)
            return FormulaValue.Reference(row ? _range.RowAt(index) : _range.ColumnAt(index));

        ArrayValue array = _array!.Counted();
        ArrayValue line = row ? array.RowAt(index) : array.ColumnAt(index);
        return line is { Count: 1, IsCut: false } ? line.ElementAt(0, 0) : FormulaValue.Array(line);
    }
}
