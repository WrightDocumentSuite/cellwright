using Cellwright.Styles;

namespace Cellwright.Pdf.Layout;

/// <summary>
/// The two ways a cell's text stops being one straight line: wrapped onto several, or turned on
/// its side.
/// </summary>
internal sealed partial class CellPlacer
{
    /// <summary>
    /// How many lines a cell's text wraps onto, which is what a row with no stated height has
    /// to grow to hold.
    /// </summary>
    /// <param name="text">The text the cell shows.</param>
    /// <param name="appearance">How it is drawn.</param>
    /// <param name="room">How wide the lines may be.</param>
    /// <param name="alignment">The cell's alignment.</param>
    public static int CountWrappedLines(string text, TextAppearance appearance, double room, Alignment alignment) =>
        Break(text, appearance, room, alignment).Count;

    /// <summary>Draws text that wraps, one line per line box, top to bottom.</summary>
    private void Wrapped(
        CellText text, Alignment alignment, TextAppearance appearance, CellBox cell, double room, TagRef? tag)
    {
        List<string> lines = Fitting(
            Break(text.Text, appearance, room, alignment), _ => appearance.LineHeight, line => line.Length == 0,
            alignment.Vertical, cell, out double total);
        double top = Down(alignment.Vertical, cell.Y, cell.Height, total);

        foreach (string line in lines)
        {
            double measured = appearance.Measure(line);
            double x = text.Alignment switch
            {
                HorizontalAlignment.Right => cell.Right - Padding - measured,
                HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous =>
                    cell.X + ((cell.Width - measured) / 2),
                _ => cell.X + Padding + (alignment.Indent * IndentStep),
            };

            _page.Items.Add(new TextItem
            {
                X = x,
                Y = top,
                Text = line,
                Appearance = appearance,
                Width = measured,
                Height = appearance.LineHeight,
                Clip = (cell.X, cell.Y, cell.Right, cell.Bottom),
                Tag = tag,
            });

            top += appearance.LineHeight;
        }
    }

    /// <summary>
    /// The lines of a text that are drawn. The cell does not grow for its text, and what does not fit
    /// is left out from the end, so a low row shows how its text begins however it is aligned. Excel
    /// counts from the start too, but takes one line more and cuts it at the edge, which leaves halves
    /// of lines. The first line is always drawn, and the clip cuts it if the row is lower still.
    /// </summary>
    /// <param name="lines">All lines of the text.</param>
    /// <param name="height">How tall a line is.</param>
    /// <param name="empty">Whether a line shows nothing.</param>
    /// <param name="vertical">Where the cell puts its text; text in the middle needs no padding.</param>
    /// <param name="cell">The cell.</param>
    /// <param name="total">How tall the lines that are drawn are together.</param>
    private static List<T> Fitting<T>(
        List<T> lines, Func<T, double> height, Func<T, bool> empty, VerticalAlignment vertical, CellBox cell, out double total)
    {
        double room = cell.Height - (vertical == VerticalAlignment.Center ? 0 : Padding) + 0.01;
        double left = lines.Sum(height);
        int from = 0;

        // An empty line at the start is what the edge cuts off first, unless the text hangs from the top.
        while (vertical is VerticalAlignment.Bottom or VerticalAlignment.Center &&
            left > room && from < lines.Count - 1 && empty(lines[from]))
        {
            left -= height(lines[from++]);
        }

        int to = from;
        total = 0;
        while (to < lines.Count && (to == from || total + height(lines[to]) <= room))
            total += height(lines[to++]);

        return lines.GetRange(from, to - from);
    }

    /// <summary>
    /// Breaks text into the lines a cell's width allows: at spaces where it can, and inside a
    /// word only when the word is wider than the cell and there is nowhere else to break.
    /// </summary>
    /// <param name="text">The text, in logical order.</param>
    /// <param name="appearance">How it is drawn, which is what decides its width.</param>
    /// <param name="room">How wide the lines may be.</param>
    /// <param name="alignment">The cell's alignment, whose reading order the lines follow.</param>
    private static List<string> Break(string text, TextAppearance appearance, double room, Alignment alignment)
    {
        List<string> lines = [];

        foreach (string paragraph in text.Split('\n'))
        {
            string rest = paragraph.TrimEnd('\r');
            if (rest.Length == 0)
                lines.Add("");

            while (rest.Length > 0)
            {
                int take = Fit(rest, appearance, room);
                lines.Add(Visual(rest[..take].TrimEnd(), alignment));
                rest = rest[take..].TrimStart();
            }
        }

        return lines.Count == 0 ? [""] : lines;
    }

    /// <summary>How many characters of the text fit one line; at least one whole letter always does.</summary>
    private static int Fit(string text, TextAppearance appearance, double room)
    {
        if (appearance.Measure(text) <= room)
            return text.Length;

        int lastSpace = -1;
        for (int fitted = 0; fitted < text.Length;)
        {
            int next = fitted + Letters.LengthAt(text, fitted);
            if (appearance.Measure(text[..next]) > room)
            {
                // Back up to the last place a reader would expect a break; with none, the word
                // is wider than the cell and is cut where it stopped fitting.
                return lastSpace > 0 ? lastSpace : fitted > 0 ? fitted : next;
            }

            fitted = next;
            if (fitted < text.Length && text[fitted] == ' ')
                lastSpace = fitted;
        }

        return text.Length;
    }

    /// <summary>
    /// Draws text turned on its side. The lines run along the cell's height and the position is
    /// the visual top-left of the strip they occupy, which is what the painter's one matrix
    /// carries them onto.
    /// </summary>
    private void Turned(CellText text, Alignment alignment, TextAppearance appearance, CellBox cell, TagRef? tag)
    {
        string shown = Visual(text.Text, alignment);

        if (alignment.TextRotation == Alignment.StackedRotation)
        {
            Stacked(shown, appearance, cell, tag);
            return;
        }

        // The format counts anticlockwise from the baseline, 1 to 90, and puts the clockwise
        // angles at 91 to 180 — 91 being one degree down. Anything else is drawn upright.
        int degrees = alignment.TextRotation;
        int rotation = degrees switch
        {
            90 => 270,
            180 => 90,
            >= 1 and < 90 => 360 - degrees,
            > 90 and < 180 => degrees - 90,
            _ => 0,
        };

        if (rotation == 0)
        {
            Place(text.Alignment, alignment, appearance, shown, appearance.Measure(shown), cell, cell.X, cell.Right, tag);
            return;
        }

        double measured = appearance.Measure(shown);
        double strip = appearance.LineHeight;

        _page.Items.Add(new TextItem
        {
            X = rotation is 90 or 270
                ? cell.X + ((cell.Width - strip) / 2)
                : cell.X + (cell.Width / 2),
            Y = rotation switch
            {
                90 => cell.Y + Padding,
                270 => cell.Bottom - Padding - measured,
                _ => cell.Y + (cell.Height / 2),
            },
            Text = shown,
            Appearance = appearance,
            Width = measured,
            Height = strip,
            Rotation = rotation,
            Clip = (cell.X, cell.Y, cell.Right, cell.Bottom),
            Tag = tag,
        });
    }

    /// <summary>
    /// Draws text stacked: upright letters one under another, which is what a rotation of 255
    /// means. Each letter is its own line, so nothing has to be turned at all.
    /// </summary>
    private void Stacked(string text, TextAppearance appearance, CellBox cell, TagRef? tag)
    {
        double top = cell.Y + Padding;

        foreach (string letter in Letters.Of(text))
        {
            if (top + appearance.LineHeight > cell.Bottom)
                break;

            double measured = appearance.Measure(letter);

            _page.Items.Add(new TextItem
            {
                X = cell.X + ((cell.Width - measured) / 2),
                Y = top,
                Text = letter,
                Appearance = appearance,
                Width = measured,
                Height = appearance.LineHeight,
                Tag = tag,
            });

            top += appearance.LineHeight;
        }
    }
}
