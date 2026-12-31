namespace Cellwright.Pdf.Layout;

/// <summary>
/// The measuring a sheet needs before it can be cut into pages: how tall the rows have to be for
/// their fonts and for the text that wraps.
/// </summary>
/// <remarks>
/// A row whose height the file states is left alone — Excel has already measured it, and its
/// figure is the one the author saw. Only a row that never had a height measures itself here,
/// which is also the only case where the answer can differ from Excel's, by a pixel or two a line:
/// Excel measures with the hinted glyphs of the screen.
/// </remarks>
internal sealed partial class SheetComposer
{
    private void MeasureAutoHeights(SheetPlan plan, GridMeasurer grid)
    {
        var measurer = new CellMeasurer(_context, _sheet, grid.Appearances, _tables, _conditional);
        HashSet<CellRef> anchors = [.. _sheet.MergedRanges.Select(merge => merge.Start)];

        // The print area may deliberately run far beyond the cells that hold anything. Walk the
        // sparse value grid rather than every logical cell in that rectangle; the row and column
        // maps below also leave hidden lines out exactly as the old rectangular walk did.
        foreach ((int row, int column, CellValue value) in _sheet.Values.EnumerateOccupied(plan.Area))
        {
            int r = grid.RowIndex(row);
            int c = grid.ColumnIndex(column);
            if (r < 0 || c < 0 || grid.RowHeightIsStated(r))
                continue;

            // Merged cells do not make a row taller however their text wraps. A row that is tall
            // enough already need not ask.
            double needed = measurer.HeightNeeded(value, row, column, grid.WidthAt(c)) * grid.Units.RowStretch;
            if (needed > grid.HeightAt(r) && !IsMerged(new CellRef(row, column), anchors))
                grid.GrowRow(r, needed);
        }

        // Every cell takes a line of its font, whether it holds anything or not. One that is not printed
        // does too: the height belongs to the row and not to the part of it that is on the page.
        var rows = new RangeRef(
            new CellRef(plan.Area.Start.Row, 1), new CellRef(plan.Area.End.Row, SheetLimits.MaxColumn));
        foreach ((int row, int column, int style) in _sheet.StyleIndexes.EnumerateOccupied(rows))
        {
            double needed = measurer.LineOf(style);
            if (needed <= grid.Units.StandardRowHeight)
                continue;

            int r = grid.RowIndex(row);
            if (r >= 0 && !_sheet.Column(column).Hidden && !grid.RowHeightIsStated(r))
                grid.GrowRow(r, needed * grid.Units.RowStretch);
        }
    }

    /// <summary>Whether a cell belongs to a merge.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="anchors">The first cells of all merges, which is where nearly all merged text is.</param>
    private bool IsMerged(CellRef cell, HashSet<CellRef> anchors) =>
        anchors.Contains(cell) || (anchors.Count > 0 && _sheet.MergedRanges.Any(merge => merge.Contains(cell)));
}
