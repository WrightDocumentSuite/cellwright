namespace Cellwright.Styles;

/// <summary>Which of two lines shows on the edge two cells share.</summary>
/// <remarks>
/// A file can state a different line on either side of an edge, and there is room for one. Excel takes the
/// heavier line, and the darker one when they are of a kind; which of the cells states it, and whether it
/// comes from the cell, a table style or a rule, does not matter. The order of the kinds and the weights of
/// the colours are measured: thirteen kinds each against each, and four hundred pairs of colours close in
/// brightness.
/// </remarks>
internal static class SharedEdge
{
    /// <summary>The stronger of two lines.</summary>
    /// <param name="one">The line one cell states.</param>
    /// <param name="other">The line the other states.</param>
    /// <param name="theme">The theme colours are resolved with.</param>
    public static BorderEdge Stronger(BorderEdge one, BorderEdge other, WorkbookTheme theme)
    {
        if (other.Line == BorderLineStyle.None || one == other)
            return one;
        if (one.Line == BorderLineStyle.None)
            return other;

        int weight = Weight(one.Line) - Weight(other.Line);
        if (weight == 0)
            weight = Brightness(other.Color, theme) - Brightness(one.Color, theme);
        return weight >= 0 ? one : other;
    }

    private static int Weight(BorderLineStyle line) => line switch
    {
        BorderLineStyle.None => 0,
        BorderLineStyle.Hair => 1,
        BorderLineStyle.DashDotDot => 2,
        BorderLineStyle.DashDot => 3,
        BorderLineStyle.Dotted => 4,
        BorderLineStyle.Dashed => 5,
        BorderLineStyle.Thin => 6,
        BorderLineStyle.MediumDashDotDot => 7,
        BorderLineStyle.SlantDashDot => 8,
        BorderLineStyle.MediumDashDot => 9,
        BorderLineStyle.MediumDashed => 10,
        BorderLineStyle.Medium => 11,
        BorderLineStyle.Thick => 12,
        _ => 13,
    };

    /// <summary>How bright a colour is, eight times over. The automatic colour of a line is black.</summary>
    private static int Brightness(ExcelColor color, WorkbookTheme theme)
    {
        ExcelColor shown = theme.Resolve(color);
        if (shown.IsAuto)
            return 0;

        uint argb = shown.Argb;
        return (int)((2 * ((argb >> 16) & 0xFF)) + (5 * ((argb >> 8) & 0xFF)) + (argb & 0xFF));
    }
}
