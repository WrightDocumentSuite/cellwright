using Cellwright.Pdf.Fonts;
using Cellwright.Styles;
using Inkwright;

namespace Cellwright.Pdf.Layout;

/// <summary>
/// How a piece of text is drawn, with the metrics that decide how much room it takes.
/// </summary>
/// <remarks>
/// A workbook has a handful of distinct appearances and any number of cells wearing them, so an
/// appearance is built once per distinct font style and shared. Measuring goes through here too,
/// which keeps the font's metrics in one place.
/// </remarks>
internal sealed record TextAppearance
{
    /// <summary>The face to draw with.</summary>
    public required TextFace Face { get; init; }

    /// <summary>The size in points.</summary>
    public required double Size { get; init; }

    /// <summary>The colour of the glyphs.</summary>
    public required PdfColor Color { get; init; }

    /// <summary>
    /// The size its lines are measured by. A superscript is drawn smaller than it is set, and its line
    /// is as tall as if it were not.
    /// </summary>
    public required double LineSize { get; init; }

    /// <summary>The room one line of this text takes, as Excel prints it.</summary>
    /// <remarks>
    /// The constants were measured on pages Excel printed in dozens of fonts at sizes from 6 to 72
    /// points: with them the lines are as far apart as Excel's to a tenth of a point or so.
    /// </remarks>
    public LineBox Line
    {
        get
        {
            const double Air = 0.48;
            LineMetrics metrics = Face.Metrics;
            return new LineBox(
                (metrics.Above * LineSize) + Air,
                (metrics.Below * LineSize) + Air,
                (metrics.Below * LineSize * 1.1) + 0.7,
                LineSize);
        }
    }

    /// <summary>From the top of a line to its baseline.</summary>
    public double Ascent => Line.Ascent;

    /// <summary>How tall one line of this text is.</summary>
    public double LineHeight => Line.Height;

    /// <summary>Whether a rule is drawn under the text, and how.</summary>
    public UnderlineStyle Underline { get; init; }

    /// <summary>Whether a rule is drawn through it.</summary>
    public bool Strikethrough { get; init; }

    /// <summary>How far the text is raised or lowered from the baseline.</summary>
    public double Rise { get; init; }

    /// <summary>How wide a digit is, as Excel counts the digits a cell has room for.</summary>
    public double DigitWidth => Face.Digits.InPrint(LineSize);

    /// <summary>
    /// What Excel wants left beside a number for the number to fit its cell. It was measured in sixteen
    /// fonts and sizes, and is less than the padding of the text.
    /// </summary>
    public double NumberSlack => Math.Max(0.5, (DigitWidth / 2) - 1.26);

    /// <summary>How wide a stretch of text is at this size.</summary>
    /// <param name="text">The text to measure.</param>
    public double Measure(string text) => Face.Measure(text, Size);
}
