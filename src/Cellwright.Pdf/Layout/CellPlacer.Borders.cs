using System.Runtime.InteropServices;
using Cellwright.Styles;
using Inkwright;

namespace Cellwright.Pdf.Layout;

/// <summary>
/// The lines round the cells, which sit over whatever the grid drew.
/// </summary>
/// <remarks>
/// <para>
/// A line is drawn for an edge and not for a cell. Two cells share an edge and may state different lines for
/// it; one of them shows, by a rule that asks nothing about whose it is (<see cref="SharedEdge"/>). Edges
/// that follow each other with the same line make one long line, as Excel draws them, so the dashes run on
/// from cell to cell.
/// </para>
/// <para>
/// Only cells of the page take part: a line that the last row of a page states below itself is not drawn
/// again at the top of the next one. Repeated titles are a block of their own for the same reason, and both
/// lines are drawn where they meet the body.
/// </para>
/// <para>
/// The frame of a merge is made of what the cells along it state, each for its own stretch. Taking it from
/// the first cell alone loses the right and the bottom line of every frame Excel has put round a merge.
/// </para>
/// </remarks>
internal sealed partial class CellPlacer
{
    /// <summary>How thick a thin line is. The others are whole multiples of it, dashes and gaps included.</summary>
    internal const double LineUnit = 0.96;

    /// <summary>Draws the borders of every cell on the page.</summary>
    public void Borders()
    {
        Diagonals();
        Lines(0, _rows.Titles, 0, _columns.Titles);
        Lines(0, _rows.Titles, _columns.Titles, _columns.Count);
        Lines(_rows.Titles, _rows.Count, 0, _columns.Titles);
        Lines(_rows.Titles, _rows.Count, _columns.Titles, _columns.Count);
    }

    private void Diagonals()
    {
        for (int r = 0; r < _rows.Count; r++)
        {
            for (int c = 0; c < _columns.Count; c++)
            {
                (int row, int column) = (_rows.Lines[r], _columns.Lines[c]);
                BorderStyle border = StyleOf(row, column).Border;
                if (border.Diagonal.Line == BorderLineStyle.None || _covered.ContainsKey((row, column)))
                    continue;

                (double x, double y, double width, double height) = Box(c, r, row, column);
                if (border.DiagonalDown)
                    _page.Items.Add(Stroke(border.Diagonal, x, y, x + width, y + height));
                if (border.DiagonalUp)
                    _page.Items.Add(Stroke(border.Diagonal, x, y + height, x + width, y));
            }
        }
    }

    /// <summary>A line down the page that has begun and may still go on.</summary>
    private struct Down
    {
        public BorderEdge Edge;
        public double From;
    }

    /// <summary>Draws the lines of one block of cells that are next to each other on the sheet too.</summary>
    private void Lines(int firstRow, int endRow, int firstColumn, int endColumn)
    {
        int width = endColumn - firstColumn;
        if (width <= 0 || endRow <= firstRow)
            return;

        WorkbookTheme theme = _sheet.Workbook.Theme;
        var above = new BorderStyle[width];
        var here = new BorderStyle[width];
        Array.Fill(above, BorderStyle.None);
        var level = new BorderEdge[width];
        var down = new Down[width + 1];
        List<PageItem> across = [];

        for (int r = firstRow; r <= endRow; r++)
        {
            bool past = r == endRow;
            double y = past ? _rows.Far(r - 1) : _rows.Near[r];
            for (int c = 0; c < width; c++)
            {
                here[c] = past ? BorderStyle.None : FrameOf(_rows.Lines[r], _columns.Lines[firstColumn + c]);
                level[c] = SharedEdge.Stronger(above[c].Bottom, here[c].Top, theme);
            }

            for (int c = 0; c < width; c++)
            {
                BorderEdge edge = level[c];
                int from = c;
                while (c + 1 < width && level[c + 1] == edge)
                    c++;
                if (edge.Line != BorderLineStyle.None)
                    across.Add(Stroke(edge, _columns.Near[firstColumn + from], y, _columns.Far(firstColumn + c), y));
            }

            for (int c = 0; c <= width; c++)
            {
                BorderEdge edge = SharedEdge.Stronger(
                    c == 0 ? default : here[c - 1].Right, c == width ? default : here[c].Left, theme);
                ref Down line = ref down[c];
                if (edge == line.Edge && !past)
                    continue;

                // Where a line down the page ends at one that goes across, it reaches to its far side, or the
                // corner between them would have a notch.
                double reach = Math.Max(
                    c == 0 ? 0 : Thickness(level[c - 1].Line), c == width ? 0 : Thickness(level[c].Line)) / 2;
                if (line.Edge.Line != BorderLineStyle.None)
                {
                    double x = c == width ? _columns.Far(firstColumn + c - 1) : _columns.Near[firstColumn + c];
                    _page.Items.Add(Stroke(line.Edge, x, line.From, x, y + reach));
                }

                line.Edge = edge;
                line.From = y - reach;
            }

            (above, here) = (here, above);
        }

        _page.Items.AddRange(CollectionsMarshal.AsSpan(across));
    }

    /// <summary>The lines a cell states, less those that would run through the merge it is in.</summary>
    private BorderStyle FrameOf(int row, int column)
    {
        BorderStyle border = StyleOf(row, column).Border;
        if (border == BorderStyle.None ||
            (!_covered.TryGetValue((row, column), out RangeRef merge) && !_merges.TryGetValue((row, column), out merge)))
            return border;

        return border with
        {
            Top = row == merge.Start.Row ? border.Top : default,
            Bottom = row == merge.End.Row ? border.Bottom : default,
            Left = column == merge.Start.Column ? border.Left : default,
            Right = column == merge.End.Column ? border.Right : default,
        };
    }

    private StrokeItem Stroke(BorderEdge edge, double x1, double y1, double x2, double y2) => new()
    {
        X = x1,
        Y = y1,
        X2 = x2,
        Y2 = y2,
        Thickness = Thickness(edge.Line),
        Color = _context.ColorOf(edge.Color, PdfColor.Black),
        Style = edge.Line,
    };

    /// <summary>
    /// How thick a border line is drawn. The format names weights rather than measurements, and these are
    /// the widths Excel prints them at.
    /// </summary>
    private static double Thickness(BorderLineStyle line) => line switch
    {
        BorderLineStyle.None => 0,
        BorderLineStyle.Hair => LineUnit / 8,
        BorderLineStyle.Medium or BorderLineStyle.MediumDashed or BorderLineStyle.MediumDashDot
            or BorderLineStyle.MediumDashDotDot or BorderLineStyle.SlantDashDot => 2 * LineUnit,
        BorderLineStyle.Thick or BorderLineStyle.Double => 3 * LineUnit,
        _ => LineUnit,
    };
}
