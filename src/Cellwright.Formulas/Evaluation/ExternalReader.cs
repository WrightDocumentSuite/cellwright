using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>
/// Answers references into other workbooks from their cached values. A single cell arrives as
/// a scalar and anything larger as an array — there is no worksheet behind the cache for a
/// real reference to point at.
/// </summary>
internal static class ExternalReader
{
    /// <param name="book">The workbook's cached values.</param>
    /// <param name="reference">What to read.</param>
    /// <param name="intersecting">
    /// The formula's own cell when only the cell in line with it is wanted: a range is then
    /// narrowed to that row or column, as one in this workbook would be.
    /// </param>
    public static FormulaValue Read(ExternalBook book, in FormulaRef reference, CellRef? intersecting = null)
    {
        if (reference.ExternalSheetName is not { } sheetName)
            return FormulaValue.Error(ExcelError.Reference);

        int firstSheet = book.IndexOfSheet(sheetName);
        int lastSheet = reference.ExternalSpanEnd is { } spanEnd ? book.IndexOfSheet(spanEnd) : firstSheet;
        if (firstSheet < 0 || lastSheet < 0)
            return FormulaValue.Error(ExcelError.Reference);
        if (firstSheet > lastSheet)
            (firstSheet, lastSheet) = (lastSheet, firstSheet);

        if (!TryCorners(reference, book, firstSheet, lastSheet,
                out int firstRow, out int firstColumn, out int lastRow, out int lastColumn))
        {
            return FormulaValue.Error(ExcelError.Reference);
        }

        if (intersecting is { } cell)
        {
            if (firstSheet != lastSheet)
                return FormulaValue.Error(ExcelError.Value);
            if (firstColumn == lastColumn && !reference.IsWholeRow &&
                (reference.IsWholeColumn || (cell.Row >= firstRow && cell.Row <= lastRow)))
            {
                firstRow = lastRow = cell.Row;
            }
            else if (firstRow == lastRow && !reference.IsWholeColumn &&
                (reference.IsWholeRow || (cell.Column >= firstColumn && cell.Column <= lastColumn)))
            {
                firstColumn = lastColumn = cell.Column;
            }
            else
            {
                return FormulaValue.Error(ExcelError.Value);
            }
        }

        if (firstSheet == lastSheet && firstRow == lastRow && firstColumn == lastColumn)
            return FormulaValue.Scalar(book.Sheets[firstSheet].Read(firstRow, firstColumn));

        int rows = lastRow - firstRow + 1;
        int columns = lastColumn - firstColumn + 1;
        int sheetCount = lastSheet - firstSheet + 1;
        long total = (long)rows * columns * sheetCount;
        if (total > 4_000_000)
            return FormulaValue.Error(ExcelError.Reference);

        // A span stacks its sheets on top of each other; aggregates read the values and never
        // ask which sheet a row came from.
        var values = new CellValue[total];
        int at = 0;
        for (int sheet = firstSheet; sheet <= lastSheet; sheet++)
        {
            for (int row = firstRow; row <= lastRow; row++)
            {
                for (int column = firstColumn; column <= lastColumn; column++)
                    values[at++] = book.Sheets[sheet].Read(row, column);
            }
        }

        return FormulaValue.Array(new ArrayValue(rows * sheetCount, columns, values)
        {
            IsRange = true,
            FullRows = reference.IsWholeColumn && sheetCount == 1 ? SheetLimits.MaxRow : rows * sheetCount,
            FullColumns = reference.IsWholeRow && sheetCount == 1 ? SheetLimits.MaxColumn : columns,
        });
    }

    /// <summary>
    /// Concrete corners of the reference, whole columns and rows clamped to the extent the
    /// caches actually hold and one empty row or column more, as on a sheet of this workbook.
    /// </summary>
    private static bool TryCorners(
        in FormulaRef reference, ExternalBook book, int firstSheet, int lastSheet,
        out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
    {
        int emptyRow = 1;
        int emptyColumn = 1;
        for (int sheet = firstSheet; sheet <= lastSheet; sheet++)
        {
            emptyRow = Math.Max(emptyRow, Math.Min(book.Sheets[sheet].LastRow + 1, SheetLimits.MaxRow));
            emptyColumn = Math.Max(emptyColumn, Math.Min(book.Sheets[sheet].LastColumn + 1, SheetLimits.MaxColumn));
        }

        (firstRow, firstColumn) = Corner(reference.Start, emptyRow, emptyColumn, start: true);
        (lastRow, lastColumn) = reference.IsRange
            ? Corner(reference.End, emptyRow, emptyColumn, start: false)
            : (firstRow, firstColumn);

        if (firstRow > lastRow)
            (firstRow, lastRow) = (lastRow, firstRow);
        if (firstColumn > lastColumn)
            (firstColumn, lastColumn) = (lastColumn, firstColumn);

        return firstRow >= 1 && firstColumn >= 1 &&
            SheetLimits.IsValidRow(lastRow) && SheetLimits.IsValidColumn(lastColumn);
    }

    private static (int Row, int Column) Corner(RefPart part, int emptyRow, int emptyColumn, bool start) =>
        part.Kind switch
        {
            RefPartKind.Cell => (part.Row, part.Column),
            RefPartKind.Column => (start ? 1 : emptyRow, part.Column),
            RefPartKind.Row => (part.Row, start ? 1 : emptyColumn),
            _ => (0, 0),
        };
}
