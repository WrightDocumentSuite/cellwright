namespace Cellwright.Formulas;

/// <summary>
/// One or more rectangular worksheet areas. Unions chain through <see cref="Next"/>, which
/// keeps the common single-area case free of collections.
/// </summary>
/// <remarks>
/// An area ends in two places. <see cref="EndRow"/> and <see cref="EndColumn"/> are where it was
/// written to end, and what a function that addresses into it goes by. <see cref="LastRow"/> and
/// <see cref="LastColumn"/> are how far it is read: where a great many empty rows follow the used
/// part of the sheet, as they do in whole columns, only the first of them is read and stands for
/// all the others.
/// </remarks>
internal sealed class ReferenceValue
{
    /// <summary>How many empty rows there have to be for leaving them out to be worth it.</summary>
    private const int ManyRows = 10_000;

    /// <summary>How many empty columns there have to be for leaving them out to be worth it.</summary>
    private const int ManyColumns = 1_000;

    public ReferenceValue(Worksheet sheet, int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        Sheet = sheet;
        FirstRow = Math.Min(firstRow, lastRow);
        FirstColumn = Math.Min(firstColumn, lastColumn);
        LastRow = EndRow = Math.Max(firstRow, lastRow);
        LastColumn = EndColumn = Math.Max(firstColumn, lastColumn);

        if (EndRow - FirstRow >= ManyRows)
            LastRow = LastRead(FirstRow, EndRow, sheet.UsedRange?.End.Row ?? 0, ManyRows);
        if (EndColumn - FirstColumn >= ManyColumns)
            LastColumn = LastRead(FirstColumn, EndColumn, sheet.UsedRange?.End.Column ?? 0, ManyColumns);
    }

    public Worksheet Sheet { get; }

    public int FirstRow { get; }

    public int FirstColumn { get; }

    /// <summary>The last row that is read.</summary>
    public int LastRow { get; }

    /// <summary>The last column that is read.</summary>
    public int LastColumn { get; }

    /// <summary>The last row there is, which for whole columns is the last one of the sheet.</summary>
    public int EndRow { get; }

    /// <summary>The last column there is, which for whole rows is the last one of the sheet.</summary>
    public int EndColumn { get; }

    /// <summary>Next area of a union, or <see langword="null"/>.</summary>
    public ReferenceValue? Next { get; private set; }

    /// <summary>Whether this is one cell.</summary>
    public bool IsSingleCell => Next is null && FirstRow == EndRow && FirstColumn == EndColumn;

    /// <summary>Whether the areas lie on different sheets, as in <c>Jan:Mar!A1</c>.</summary>
    public bool SpansSheets => Next is not null && !ReferenceEquals(Next.Sheet, Sheet);

    /// <summary>What several areas come to where a value is needed, or a range out of line with the formula.</summary>
    public ExcelError ErrorAsValue => SpansSheets ? ExcelError.Reference : ExcelError.Value;

    /// <summary>How many rows are read.</summary>
    public int RowCount => LastRow - FirstRow + 1;

    /// <summary>How many columns are read.</summary>
    public int ColumnCount => LastColumn - FirstColumn + 1;

    /// <summary>How many rows there are.</summary>
    public int FullRows => EndRow - FirstRow + 1;

    /// <summary>How many columns there are.</summary>
    public int FullColumns => EndColumn - FirstColumn + 1;

    /// <summary>The first area by itself, when others follow it.</summary>
    public ReferenceValue Alone => Next is null ? this : CopyArea(this);

    /// <summary>One cell of the area, counted from its top left corner.</summary>
    public ReferenceValue CellAt(int row, int column) =>
        new(Sheet, FirstRow + row, FirstColumn + column, FirstRow + row, FirstColumn + column);

    /// <summary>One row of the area, as wide as the area is.</summary>
    public ReferenceValue RowAt(int row) => new(Sheet, FirstRow + row, FirstColumn, FirstRow + row, EndColumn);

    /// <summary>One column of the area, as tall as the area is.</summary>
    public ReferenceValue ColumnAt(int column) =>
        new(Sheet, FirstRow, FirstColumn + column, EndRow, FirstColumn + column);

    /// <summary>A smaller rectangle within the area, counted from its top left corner.</summary>
    public ReferenceValue Part(int row, int column, int rows, int columns) => new(
        Sheet, FirstRow + row, FirstColumn + column, FirstRow + row + rows - 1, FirstColumn + column + columns - 1);

    /// <summary>A range of another size from the same top left corner, as far as the sheet goes.</summary>
    public ReferenceValue Resize(int rows, int columns) => new(
        Sheet, FirstRow, FirstColumn,
        Math.Min(FirstRow + rows - 1, SheetLimits.MaxRow), Math.Min(FirstColumn + columns - 1, SheetLimits.MaxColumn));

    /// <summary>
    /// Chains a freshly built area behind another and returns it, for callers assembling a
    /// multi-area value front to back — the 3-D span resolver.
    /// </summary>
    public static ReferenceValue Append(ReferenceValue tail, ReferenceValue area)
    {
        tail.Next = area;
        return area;
    }

    /// <summary>Builds a union of this reference and another.</summary>
    public static ReferenceValue Union(ReferenceValue left, ReferenceValue right)
    {
        ReferenceValue head = Copy(left);
        ReferenceValue tail = head;
        while (tail.Next is not null)
            tail = tail.Next;
        tail.Next = Copy(right);
        return head;
    }

    /// <summary>
    /// What two references have in common: every area of the one with every area of the other.
    /// Returns <see langword="null"/> when none of them overlap, which surfaces as <c>#NULL!</c>.
    /// </summary>
    public static ReferenceValue? Intersect(ReferenceValue left, ReferenceValue right)
    {
        ReferenceValue? head = null;
        ReferenceValue? tail = null;
        for (ReferenceValue? one = left; one is not null; one = one.Next)
        {
            for (ReferenceValue? other = right; other is not null; other = other.Next)
            {
                if (IntersectAreas(one, other) is not { } common)
                    continue;

                tail = tail is null ? head = common : Append(tail, common);
            }
        }

        return head;
    }

    private static ReferenceValue? IntersectAreas(ReferenceValue left, ReferenceValue right)
    {
        if (!ReferenceEquals(left.Sheet, right.Sheet))
            return null;

        int firstRow = Math.Max(left.FirstRow, right.FirstRow);
        int firstColumn = Math.Max(left.FirstColumn, right.FirstColumn);
        int lastRow = Math.Min(left.EndRow, right.EndRow);
        int lastColumn = Math.Min(left.EndColumn, right.EndColumn);
        return firstRow > lastRow || firstColumn > lastColumn
            ? null
            : new ReferenceValue(left.Sheet, firstRow, firstColumn, lastRow, lastColumn);
    }

    /// <summary>The smallest range that covers every area of two references: <c>A1:C5</c> of its two corners.</summary>
    public static ReferenceValue Cover(ReferenceValue left, ReferenceValue right)
    {
        int firstRow = left.FirstRow, firstColumn = left.FirstColumn, lastRow = left.EndRow, lastColumn = left.EndColumn;
        foreach (ReferenceValue reference in (ReadOnlySpan<ReferenceValue>)[left, right])
        {
            for (ReferenceValue? area = reference; area is not null; area = area.Next)
            {
                firstRow = Math.Min(firstRow, area.FirstRow);
                firstColumn = Math.Min(firstColumn, area.FirstColumn);
                lastRow = Math.Max(lastRow, area.EndRow);
                lastColumn = Math.Max(lastColumn, area.EndColumn);
            }
        }

        return new ReferenceValue(left.Sheet, firstRow, firstColumn, lastRow, lastColumn);
    }

    private static int LastRead(int first, int end, int used, int many)
    {
        int empty = Math.Max(first, used + 1);
        return end - empty >= many ? empty : end;
    }

    private static ReferenceValue Copy(ReferenceValue source)
    {
        ReferenceValue head = CopyArea(source);
        ReferenceValue tail = head;
        for (ReferenceValue? area = source.Next; area is not null; area = area.Next)
            tail = Append(tail, CopyArea(area));

        return head;
    }

    private static ReferenceValue CopyArea(ReferenceValue area) =>
        new(area.Sheet, area.FirstRow, area.FirstColumn, area.EndRow, area.EndColumn);

    /// <inheritdoc/>
    public override string ToString()
    {
        var range = new RangeRef(new CellRef(FirstRow, FirstColumn), new CellRef(EndRow, EndColumn));
        return Next is null ? $"{Sheet.Name}!{range}" : $"{Sheet.Name}!{range},…";
    }
}
