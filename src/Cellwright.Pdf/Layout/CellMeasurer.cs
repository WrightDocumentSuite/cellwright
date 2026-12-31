using Cellwright.Styles;

namespace Cellwright.Pdf.Layout;

/// <summary>
/// How much room one cell's text asks for, in the points a page is measured in.
/// </summary>
/// <remarks>
/// Pagination and auto-fitting both need this answer and they must not answer it differently: a
/// column sized to hold its text and then printed a hair narrower cuts the text it was sized for.
/// So both go through here, with the same font metrics, the same number formatting and the same
/// padding the painter later leaves around the glyphs.
/// </remarks>
internal sealed class CellMeasurer
{
    /// <summary>Room left between a cell's edge and its text, each side, as the painter leaves it.</summary>
    public const double Padding = 2;

    /// <summary>Room turned text leaves at its ends together, in ems.</summary>
    private const double TurnedPadding = 0.35;

    private readonly PdfExportContext _context;
    private readonly Worksheet _sheet;

    private readonly TableFormats _tables;
    private readonly ConditionalFormatEvaluator? _conditional;
    private readonly Dictionary<int, double> _lines = [];

    internal CellMeasurer(
        PdfExportContext context,
        Worksheet sheet,
        CellAppearances appearances,
        TableFormats tables,
        ConditionalFormatEvaluator? conditional = null)
    {
        _context = context;
        _sheet = sheet;
        _tables = tables;
        _conditional = conditional;
        Appearances = appearances;
    }

    /// <summary>The appearances the sheet's cells are drawn in.</summary>
    public CellAppearances Appearances { get; }

    /// <summary>
    /// The style a cell is measured in: the one it states, with the style of its table laid under it and
    /// whatever conditional formatting matched laid over it.
    /// </summary>
    /// <param name="row">Row number, 1-based.</param>
    /// <param name="column">Column number, 1-based.</param>
    /// <remarks>
    /// A rule can change the number format and the font, and both change how much room the text
    /// takes. Measuring the stated style and drawing the conditioned one would size a row to text
    /// nobody prints.
    /// </remarks>
    public CellStyle StyleOf(int row, int column)
    {
        CellStyle stated = _tables.StyleOf(row, column);
        return _conditional is { HasRules: true } evaluator
            ? evaluator.Overlay(stated, evaluator.Of(new CellRef(row, column)))
            : stated;
    }

    /// <summary>The text a cell shows when its column is wide enough, formatted the way the page will print it.</summary>
    /// <param name="value">The cell's value.</param>
    /// <param name="style">The style it wears.</param>
    /// <param name="beside">
    /// What stands round a number that has no format of its own, or <see langword="null"/> when the text is
    /// anything else.
    /// </param>
    private string TextOf(in CellValue value, CellStyle style, out string? beside)
    {
        string? asked = null;
        string text = NumberFormatRenderer.FormatToFit(
            value, style.NumberFormat, _context.Culture, _context.Source.DateSystem, MostPlaces) ?? "#####";
        beside = asked;
        return text;

        int MostPlaces(string around)
        {
            asked = around;
            return GeneralNumber.MostPlaces;
        }
    }

    /// <summary>How many digits a cell has room for beside a text.</summary>
    /// <param name="appearance">How the cell is drawn.</param>
    /// <param name="width">How wide the cell is.</param>
    /// <param name="beside">The text.</param>
    /// <remarks>
    /// Excel does not take the indent off, so an indented number may be rounded for more room than it has,
    /// and then prints as hashes. A number of one digit is always tried.
    /// </remarks>
    public static int PlacesBeside(TextAppearance appearance, double width, string beside)
    {
        double room = width - appearance.NumberSlack - (beside.Length == 0 ? 0 : appearance.Measure(beside));
        int places = (int)Math.Clamp(Math.Floor((room / appearance.DigitWidth) + 1e-6), 0, GeneralNumber.MostPlaces);
        return beside.Length == 0 ? Math.Max(1, places) : places;
    }

    /// <summary>
    /// How tall a cell needs its row to be, given the room its column gives the text.
    /// </summary>
    /// <param name="value">The cell's value.</param>
    /// <param name="row">Row number, 1-based.</param>
    /// <param name="column">Column number, 1-based.</param>
    /// <param name="columnWidth">How wide the column is, in points.</param>
    /// <remarks>
    /// Only wrapped or turned text can need more than a line: everything else is drawn on one,
    /// whether or not it fits, and a cell that overflows spills sideways rather than downwards.
    /// Excel measures a row on the screen, so every line in it comes to whole pixels.
    /// </remarks>
    public double HeightNeeded(in CellValue value, int row, int column, double columnWidth)
    {
        CellStyle style = StyleOf(row, column);
        TextAppearance appearance = Appearances.Of(style.Font);
        double one = SheetUnits.RowPoints(appearance.LineHeight);
        int degrees = style.Alignment.TextRotation;
        RichText? rich = _sheet.Cell(row, column).RichText is { IsFormatted: true } runs ? runs : null;

        // Every cell wants room for one line of its own font, and most of them are asked no more: what
        // they say need not be worked out.
        if (degrees == 0 && !style.Alignment.WrapText && rich is null)
            return one;

        string text = TextOf(value, style, out _);
        if (text.Length == 0)
            return one;

        if (degrees == Alignment.StackedRotation)
            return Letters.Of(text).Count() * one;

        if (degrees != 0)
        {
            // The ends of the text keep off the edges by about a third of its size.
            double angle = (degrees <= 90 ? degrees : degrees - 90) * Math.PI / 180;
            double length = appearance.Measure(text) + (TurnedPadding * appearance.LineSize);
            return Math.Max(one, SheetUnits.RowPoints(
                (length * Math.Sin(angle)) + (appearance.LineHeight * Math.Cos(angle))));
        }

        double room = Appearances.Units.TextRoom(columnWidth, style.Alignment);
        if (rich is not null && string.Equals(text, rich.Text, StringComparison.Ordinal))
        {
            List<(double Width, double LineHeight)> richLines =
                CellPlacer.MeasureRichLines(rich, style.Font, Appearances, style.Alignment, room);
            return Math.Max(one, richLines.Sum(line => SheetUnits.RowPoints(line.LineHeight)));
        }

        return style.Alignment.WrapText && (!CellContent.HasToFit(value) || text.Contains('\n'))
            ? CellPlacer.CountWrappedLines(text, appearance, room, style.Alignment) * one
            : one;
    }

    /// <summary>How tall a row has to be for one line in the font of a style.</summary>
    /// <param name="style">The number of the style.</param>
    /// <remarks>
    /// Excel leaves this room for every cell of the row, also for an empty one that only has a
    /// style. Rules of conditional formatting are not asked: they cannot change the size of a font.
    /// </remarks>
    public double LineOf(int style)
    {
        if (!_lines.TryGetValue(style, out double height))
        {
            FontStyle font = _sheet.Workbook.GetStyle(new StyleId(style)).Font;
            height = SheetUnits.RowPoints(Appearances.Of(font).LineHeight);
            _lines[style] = height;
        }

        return height;
    }

    /// <summary>
    /// How wide a cell needs its column to be for its text to be drawn whole on one line,
    /// padding and indent included.
    /// </summary>
    /// <param name="value">The cell's value.</param>
    /// <param name="row">Row number, 1-based.</param>
    /// <param name="column">Column number, 1-based.</param>
    /// <remarks>
    /// Text turned on its side asks for the width of a line rather than the width of the text —
    /// what runs across the column is then the height of the glyphs, and the length of the string
    /// runs down the row instead.
    /// </remarks>
    public double WidthNeeded(in CellValue value, int row, int column)
    {
        CellStyle style = StyleOf(row, column);
        TextAppearance appearance = Appearances.Of(style.Font);

        string text = TextOf(value, style, out string? beside);
        if (text.Length == 0)
            return 0;

        if (style.Alignment.TextRotation == Alignment.StackedRotation)
        {
            // Stacked text puts one upright letter under the next, so what runs across the
            // column is the widest single letter rather than the string.
            double widestLetter = 0;
            foreach (string letter in Letters.Of(text))
                widestLetter = Math.Max(widestLetter, appearance.Measure(letter));

            return widestLetter + (2 * Padding);
        }

        if (style.Alignment.TextRotation != 0)
        {
            int degrees = style.Alignment.TextRotation;
            if (degrees is (>= 1 and < 90) or (> 90 and < 180))
            {
                double angleDeg = degrees <= 90 ? degrees : degrees - 90;
                double rad = angleDeg * Math.PI / 180.0;
                double w = appearance.Measure(text);
                double h = appearance.LineHeight;
                double projectedWidth = (w * Math.Cos(rad)) + (h * Math.Sin(rad));
                return projectedWidth + (2 * Padding);
            }

            return appearance.LineHeight + (2 * Padding);
        }

        if (_sheet.Cell(row, column).RichText is { IsFormatted: true } rich &&
            string.Equals(text, rich.Text, StringComparison.Ordinal))
        {
            List<(double Width, double LineHeight)> richLines =
                CellPlacer.MeasureRichLines(
                    rich, style.Font, Appearances, style.Alignment with { WrapText = false }, double.MaxValue);
            double widestRich = 0;
            foreach ((double width, _) in richLines)
                widestRich = Math.Max(widestRich, width);
            return widestRich + (2 * Padding) + Appearances.Units.IndentOf(style.Alignment);
        }

        // Without wrap a line break in the text does not end the line.
        double needed = appearance.Measure(text);

        // A number without a format is rounded to the digits there is room for, and its decimal point counts as one.
        if (beside is not null)
            needed = Math.Max(needed, appearance.Measure(beside) + ((text.Length - beside.Length) * appearance.DigitWidth));

        return needed + (2 * Padding) + Appearances.Units.IndentOf(style.Alignment);
    }
}
