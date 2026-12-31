using Cellwright.Styles;

namespace Cellwright.Pdf.Layout;

/// <summary>
/// The room one line of text takes, whether it is set in one font or in several.
/// </summary>
/// <param name="Ascent">From the top of the line to its baseline.</param>
/// <param name="Descent">From the baseline to the bottom of the line.</param>
/// <param name="Rest">
/// From the baseline to the edge of the cell the line rests on. It is a little more than the
/// descent, so text at the bottom of a cell does not touch the border.
/// </param>
/// <param name="Size">The size of the font, which says how much of the line the letters fill.</param>
internal readonly record struct LineBox(double Ascent, double Descent, double Rest, double Size)
{
    /// <summary>How tall capital letters are, in ems.</summary>
    private const double Capitals = 0.72;

    /// <summary>How far letters hang below the baseline, in ems.</summary>
    private const double Tails = 0.2;

    /// <summary>How tall the line is, which is how far the next one is from it.</summary>
    public double Height => Ascent + Descent;

    /// <summary>The lowest cell that still shows the letters of the line whole.</summary>
    /// <param name="vertical">Where the cell puts its text.</param>
    /// <remarks>
    /// A line is taller than its letters. Rows measured by other programs may be a little lower
    /// than Excel's lines, and would lose their last line over a strip of air.
    /// </remarks>
    public double Least(VerticalAlignment vertical) => Math.Min(Height, vertical switch
    {
        VerticalAlignment.Center =>
            Height - (2 * Math.Max(0, Math.Min(Ascent - (Capitals * Size), Descent - (Tails * Size)))),
        VerticalAlignment.Bottom => Rest + (Capitals * Size),
        _ => Ascent + (Tails * Size),
    });

    /// <summary>The line that holds two on one baseline.</summary>
    public static LineBox Around(LineBox one, LineBox other) => new(
        Math.Max(one.Ascent, other.Ascent),
        Math.Max(one.Descent, other.Descent),
        Math.Max(one.Rest, other.Rest),
        Math.Max(one.Size, other.Size));
}
