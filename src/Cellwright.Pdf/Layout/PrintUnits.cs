using Cellwright.Pdf.Fonts;

namespace Cellwright.Pdf.Layout;

/// <summary>
/// The units a sheet measures its columns and rows in, turned into points on paper.
/// </summary>
/// <remarks>
/// <para>
/// A column width is a count of digits in the workbook's standard font, and Excel turns it into pixels of
/// the screen (ISO/IEC 29500-1 §18.3.1.13). In print it stretches the whole grid from there: letters on a
/// screen are fitted to its pixels and come out narrower and taller than the font draws them, so a column
/// of 64 pixels, 48 points, takes 51.6 on paper under Calibri 11, and a row of 15 points takes 14.5. Without
/// that a number that just fits its column on the screen would not fit it on paper.
/// </para>
/// <para>
/// The digits and lines are those of a printer of 600 dots per inch, for which Excel lays out what it
/// exports. Its screen is taken to be one at 100 %, that is of 96 pixels per inch.
/// </para>
/// </remarks>
internal sealed class PrintUnits
{
    private readonly double _acrossPixel;

    /// <param name="standard">How text in the standard font of the workbook looks.</param>
    internal PrintUnits(TextAppearance standard)
    {
        ArgumentNullException.ThrowIfNull(standard);

        // The columns were made to the digits of the font the workbook names. Those of a font that
        // only stands in for it say nothing about them, and would make a table miss its page.
        DigitMetrics digits = standard.Face.IsStandIn ? DigitMetrics.Unknown : standard.Face.Digits;
        ScreenDigit = digits.OnScreen(standard.LineSize);
        _acrossPixel = digits.InPrint(standard.LineSize) / ScreenDigit;

        double size = DigitMetrics.SizeInPrint(standard.LineSize);
        StandardRowHeight = SheetUnits.RowPoints(standard.LineHeight);
        RowStretch = (standard with { LineSize = size }).LineHeight / StandardRowHeight;
        IndentStep = 3 * DigitMetrics.ToDots(standard.Face.Measure(" ", size));
    }

    /// <summary>How wide a digit of the standard font is on the screen, in pixels.</summary>
    public int ScreenDigit { get; }

    /// <summary>How far one step of indent moves the text in, in points: three spaces of the standard font.</summary>
    public double IndentStep { get; }

    /// <summary>The height of a row with nothing taller in it than the standard font, as a file states it.</summary>
    public double StandardRowHeight { get; }

    /// <summary>What a point of the height of a row comes to in print.</summary>
    public double RowStretch { get; }

    /// <summary>How wide a column prints, in points.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="column">The column number, 1-based.</param>
    public double WidthOf(Worksheet sheet, int column) =>
        ColumnPoints(sheet.Column(column).Width ?? ColumnWidths.Default(sheet, ScreenDigit));

    /// <summary>How tall a row prints, in points, when its cells need no more.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="row">The row number, 1-based.</param>
    public double HeightOf(Worksheet sheet, int row) =>
        (sheet.Row(row).Height ?? sheet.DefaultRowHeight ?? StandardRowHeight) * RowStretch;

    /// <summary>How wide a column of so many digits prints, in points.</summary>
    /// <param name="width">The width a file states, which has the room at the sides in it.</param>
    public double ColumnPoints(double width) => ColumnWidths.Pixels(width, ScreenDigit) * _acrossPixel;

    /// <summary>How much of the width of a cell its text may use, in points.</summary>
    /// <param name="width">How wide the cell is.</param>
    /// <param name="alignment">The alignment of the cell, whose indent eats into the room.</param>
    public double TextRoom(double width, Alignment alignment) =>
        Math.Max(1, width - (2 * CellMeasurer.Padding) - IndentOf(alignment));

    /// <summary>How far the text of a cell keeps off the side it is aligned to, beyond the usual padding.</summary>
    /// <param name="alignment">The alignment of the cell.</param>
    public double IndentOf(Alignment alignment) => alignment.Indent * IndentStep;

    /// <summary>
    /// The width in digits a column has to state to print at least this many points wide: the inverse
    /// of <see cref="ColumnPoints"/>, which is what auto-fitting needs.
    /// </summary>
    /// <param name="points">How wide the column has to come out, in points.</param>
    /// <remarks>
    /// The forward conversion lands on whole pixels, so its algebraic inverse can come out a hundredth
    /// short, and a column a hundredth short of its text cuts it. The answer is therefore nudged up until
    /// the forward conversion agrees.
    /// </remarks>
    public double ColumnWidth(double points)
    {
        double padding = Math.Truncate(128.0 / ScreenDigit);
        double width = Math.Max(0, (points / _acrossPixel / ScreenDigit) - (padding / 256));

        width = Math.Round(width, 2, MidpointRounding.AwayFromZero);
        while (width < SheetLimits.MaxColumnWidth && ColumnPoints(width) < points)
            width = Math.Round(width + 0.01, 2, MidpointRounding.AwayFromZero);

        return Math.Min(width, SheetLimits.MaxColumnWidth);
    }
}
