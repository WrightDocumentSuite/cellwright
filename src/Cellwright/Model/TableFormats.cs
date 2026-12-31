using Cellwright.Styles;

namespace Cellwright;

/// <summary>
/// The style every cell of a sheet is shown in once the styles of its tables are laid under the formats of
/// the cells.
/// </summary>
/// <remarks>
/// <para>
/// A file does not store what a table style makes of a cell: the cell states its own format, the table names
/// a style, and whoever shows the sheet puts the two together. How they combine is not in the standard
/// either; the rules here were read off Excel (<c>Range.DisplayFormat</c>), property by property.
/// </para>
/// <para>
/// Between the parts of the style, <see cref="TableStylePart"/> is the order, and it holds for every property
/// alone: a header that says nothing about bold takes it from the first column. Between the style and the
/// cell, whatever the cell says of its own wins. What two cells then say about the edge they share is not
/// settled here: that is the same question for every pair of cells, and <see cref="SharedEdge"/> answers it.
/// </para>
/// </remarks>
internal sealed class TableFormats
{
    private readonly Worksheet _sheet;
    private readonly Workbook _workbook;
    private readonly ExcelColor _normalInk;
    private readonly List<StyledTable> _tables = [];
    private readonly Dictionary<(int Style, TablePiece Piece), CellStyle> _dressed = [];
    private StyledTable? _last;

    public TableFormats(Worksheet sheet)
    {
        _sheet = sheet;
        _workbook = sheet.Workbook;
        IReadOnlyList<CellStyle> named = _workbook.LoadedStyleFormats;
        _normalInk = (named.Count > 0 ? named[0] : _workbook.GetStyle(StyleId.Default)).Font.Color;

        foreach (ExcelTable table in sheet.Tables)
        {
            if (TableStyle.Find(_workbook, table.StyleName) is { } style)
                _tables.Add(new StyledTable(sheet, table, style));
        }
    }

    /// <summary>Whether any table of the sheet has a style.</summary>
    public bool Any => _tables.Count > 0;

    /// <summary>The style a cell is shown in, conditional formatting aside.</summary>
    public CellStyle StyleOf(int row, int column)
    {
        int index = _sheet.StyleIndexes.Get(row, column);
        CellStyle own = _workbook.GetStyle(new StyleId(index));
        if (Find(row, column) is not { } table)
            return own;

        TablePiece piece = table.PieceOf(row, column);
        if (!_dressed.TryGetValue((index, piece), out CellStyle? dressed))
            _dressed[(index, piece)] = dressed = Dress(own, piece);
        return dressed;
    }

    private StyledTable? Find(int row, int column)
    {
        if (_last is { } last && last.Range.Contains(new CellRef(row, column)))
            return last;

        foreach (StyledTable table in _tables)
        {
            if (table.Range.Contains(new CellRef(row, column)))
                return _last = table;
        }

        return null;
    }

    private CellStyle Dress(CellStyle own, TablePiece piece)
    {
        FontStyle font = own.Font;
        if (!piece.Ink.IsAuto && KeepsNormalInk(own))
            font = font with { Color = piece.Ink };
        if (piece.Bold)
            font = font with { Bold = true };
        if (piece.Italic)
            font = font with { Italic = true };
        if (piece.Strikethrough)
            font = font with { Strikethrough = true };
        if (piece.Underline && font.Underline == UnderlineStyle.None)
            font = font with { Underline = UnderlineStyle.Single };

        BorderStyle border = own.Border;
        return own with
        {
            Font = font,
            Fill = own.Fill.IsEmpty && !piece.Fill.IsAuto ? FillStyle.Solid(piece.Fill) : own.Fill,
            Border = border with
            {
                Left = Stated(border.Left) ? border.Left : piece.Left,
                Right = Stated(border.Right) ? border.Right : piece.Right,
                Top = Stated(border.Top) ? border.Top : piece.Top,
                Bottom = Stated(border.Bottom) ? border.Bottom : piece.Bottom,
            },
        };
    }

    /// <summary>
    /// Whether the text of a cell takes the colour of the table: only while neither the cell nor the named
    /// style behind it asks for a colour other than the one of the Normal style.
    /// </summary>
    /// <remarks>
    /// Excel compares how the colours are stated and not what they look like. In a workbook whose Normal style
    /// has the theme's text colour, a cell with plain black — or with no colour at all — stays black in a dark
    /// header.
    /// </remarks>
    private bool KeepsNormalInk(CellStyle own)
    {
        if (own.Font.Color != _normalInk)
            return false;

        IReadOnlyList<CellStyle> named = _workbook.LoadedStyleFormats;
        return (uint)own.StyleXfId >= (uint)named.Count || named[own.StyleXfId].Font.Color == _normalInk;
    }

    private static bool Stated(BorderEdge edge) => edge.Line != BorderLineStyle.None;

    /// <summary>What a table's style comes to for the cells in one kind of place.</summary>
    private sealed class TablePiece
    {
        public ExcelColor Ink { get; set; }

        public ExcelColor Fill { get; set; }

        public bool Bold { get; set; }

        public bool Italic { get; set; }

        public bool Underline { get; set; }

        public bool Strikethrough { get; set; }

        public BorderEdge Left { get; set; }

        public BorderEdge Right { get; set; }

        public BorderEdge Top { get; set; }

        public BorderEdge Bottom { get; set; }
    }

    [Flags]
    private enum Place : byte
    {
        Outside = 0,
        Inside = 1,

        /// <summary>The header row, or the first column when it stands out.</summary>
        First = 2,

        /// <summary>The totals row, or the last column when it stands out.</summary>
        Last = 4,
    }

    /// <summary>One row or one column of a table, as far as the style tells it from the others.</summary>
    /// <param name="Place">Where it is.</param>
    /// <param name="Stripe">1 or 2 for a line of the first or the second stripe, 0 for one without stripes.</param>
    /// <param name="Band">Which pair of stripes it is in, which tells one stripe from the next of its kind.</param>
    private readonly record struct Line(Place Place, byte Stripe, int Band);

    /// <summary>A row or a column with the ones that are shown before and after it.</summary>
    private readonly record struct Seat(Line Before, Line Here, Line After);

    /// <summary>One table that has a style.</summary>
    private sealed class StyledTable
    {
        private readonly TableStyle _style;
        private readonly Axis _rows;
        private readonly Axis _columns;
        private readonly Dictionary<(Seat Row, Seat Column), TablePiece> _pieces = [];

        public StyledTable(Worksheet sheet, ExcelTable table, TableStyle style)
        {
            _style = style;
            Range = table.Range;
            _rows = new Axis(
                Range.Start.Row,
                Range.End.Row,
                Hidden(sheet.RowTable, Range.Start.Row, Range.End.Row, static row => row.Hidden),
                table.HasHeaderRow,
                table.HasTotalsRow,
                table.ShowRowStripes,
                everyLine: false,
                style.StripeSize(TableStylePart.FirstRowStripe),
                style.StripeSize(TableStylePart.SecondRowStripe));
            _columns = new Axis(
                Range.Start.Column,
                Range.End.Column,
                Hidden(sheet.ColumnTable, Range.Start.Column, Range.End.Column, static column => column.Hidden),
                table.ShowFirstColumn,
                table.ShowLastColumn,
                table.ShowColumnStripes,
                everyLine: true,
                style.StripeSize(TableStylePart.FirstColumnStripe),
                style.StripeSize(TableStylePart.SecondColumnStripe));
        }

        public RangeRef Range { get; }

        /// <summary>What the style comes to for a cell. Cells in places of one kind share one answer.</summary>
        public TablePiece PieceOf(int row, int column)
        {
            (Seat Row, Seat Column) seat = (_rows.SeatOf(row), _columns.SeatOf(column));
            if (!_pieces.TryGetValue(seat, out TablePiece? piece))
                _pieces[seat] = piece = Build(seat.Row, seat.Column);
            return piece;
        }

        private static int[] Hidden<T>(Dictionary<int, T> lines, int first, int last, Func<T, bool> isHidden)
        {
            List<int> hidden = [];
            foreach ((int line, T properties) in lines)
            {
                if (line >= first && line <= last && isHidden(properties))
                    hidden.Add(line);
            }

            hidden.Sort();
            return [.. hidden];
        }

        private TablePiece Build(Seat row, Seat column)
        {
            var piece = new TablePiece();
            bool? bold = null;
            bool? italic = null;
            bool? underline = null;
            bool? strikethrough = null;

            for (int i = 0; i < TableStyle.PartCount; i++)
            {
                var part = (TableStylePart)i;
                if (_style[part] is not { } format)
                    continue;

                int here = SpanOfRow(part, row.Here);
                int across = SpanOfColumn(part, column.Here);
                if (here < 0 || across < 0)
                    continue;

                bold ??= format.Bold;
                italic ??= format.Italic;
                underline ??= format.Underline;
                strikethrough ??= format.Strikethrough;
                if (piece.Ink.IsAuto)
                    piece.Ink = format.FontColor;
                if (piece.Fill.IsAuto)
                    piece.Fill = format.FillColor;

                // The outer lines of a part go round the area it covers, the inner ones between its cells.
                BorderStyle border = format.Border ?? BorderStyle.None;
                if (!Stated(piece.Top))
                    piece.Top = SpanOfRow(part, row.Before) == here ? format.InnerHorizontal : border.Top;
                if (!Stated(piece.Bottom))
                    piece.Bottom = SpanOfRow(part, row.After) == here ? format.InnerHorizontal : border.Bottom;
                if (!Stated(piece.Left))
                    piece.Left = SpanOfColumn(part, column.Before) == across ? format.InnerVertical : border.Left;
                if (!Stated(piece.Right))
                    piece.Right = SpanOfColumn(part, column.After) == across ? format.InnerVertical : border.Right;
            }

            piece.Bold = bold == true;
            piece.Italic = italic == true;
            piece.Underline = underline == true;
            piece.Strikethrough = strikethrough == true;
            return piece;
        }

        /// <summary>Which area of a part a row falls in, or -1 when the part does not reach it.</summary>
        private static int SpanOfRow(TableStylePart part, Line row)
        {
            bool body = row.Place == Place.Inside;
            return part switch
            {
                TableStylePart.WholeTable or TableStylePart.FirstColumn or TableStylePart.LastColumn =>
                    row.Place == Place.Outside ? -1 : 0,
                TableStylePart.HeaderRow or TableStylePart.FirstHeaderCell or TableStylePart.LastHeaderCell =>
                    (row.Place & Place.First) != 0 ? 0 : -1,
                TableStylePart.TotalRow or TableStylePart.FirstTotalCell or TableStylePart.LastTotalCell =>
                    (row.Place & Place.Last) != 0 ? 0 : -1,
                TableStylePart.FirstRowStripe => row.Stripe == 1 ? row.Band : -1,
                TableStylePart.SecondRowStripe => row.Stripe == 2 ? row.Band : -1,
                _ => body ? 0 : -1,
            };
        }

        private static int SpanOfColumn(TableStylePart part, Line column) => part switch
        {
            TableStylePart.FirstColumn or TableStylePart.FirstHeaderCell or TableStylePart.FirstTotalCell =>
                (column.Place & Place.First) != 0 ? 0 : -1,
            TableStylePart.LastColumn or TableStylePart.LastHeaderCell or TableStylePart.LastTotalCell =>
                (column.Place & Place.Last) != 0 ? 0 : -1,
            TableStylePart.FirstColumnStripe => column.Stripe == 1 ? column.Band : -1,
            TableStylePart.SecondColumnStripe => column.Stripe == 2 ? column.Band : -1,
            _ => column.Place == Place.Outside ? -1 : 0,
        };
    }

    /// <summary>The rows of a table, or its columns.</summary>
    /// <param name="first">The first line of the table.</param>
    /// <param name="last">The last one.</param>
    /// <param name="hidden">The lines among them that are not shown, in order.</param>
    /// <param name="marksFirst">Whether the first line is one of its own kind.</param>
    /// <param name="marksLast">Whether the last line is.</param>
    /// <param name="striped">Whether the lines are striped.</param>
    /// <param name="everyLine">Whether the stripes count the marked lines too, as columns do and rows do not.</param>
    /// <param name="firstSize">How many lines the first stripe takes.</param>
    /// <param name="secondSize">How many lines the second one takes.</param>
    private sealed class Axis(
        int first,
        int last,
        int[] hidden,
        bool marksFirst,
        bool marksLast,
        bool striped,
        bool everyLine,
        int firstSize,
        int secondSize)
    {
        private readonly int _skipped = marksFirst && !everyLine && Array.BinarySearch(hidden, first) < 0 ? 1 : 0;
        private int _seatLine;
        private Seat _seat;

        /// <summary>The line together with its neighbours, in the shape that is the same for all alike.</summary>
        public Seat SeatOf(int line)
        {
            // A page is walked row by row, so the row asked for last is nearly always asked for again.
            if (_seatLine == line)
                return _seat;

            Line before = LineAt(Next(line, -1));
            Line here = LineAt(line);
            Line after = LineAt(Next(line, 1));
            _seatLine = line;
            return _seat = new Seat(From(before, here), here with { Band = 1 }, From(after, here));

            // Which pair of stripes it is does not matter, only whether the neighbour is in the same one.
            static Line From(Line line, Line here) => line with { Band = line.Band == here.Band ? 1 : 0 };
        }

        private int Next(int line, int step)
        {
            line += step;
            int at = hidden.Length == 0 ? -1 : Array.BinarySearch(hidden, line);
            for (; at >= 0 && at < hidden.Length && hidden[at] == line; at += step)
                line += step;
            return line;
        }

        private Line LineAt(int line)
        {
            if (line < first || line > last)
                return default;

            Place place = Place.Inside;
            if (marksFirst && line == first)
                place |= Place.First;
            if (marksLast && line == last)
                place |= Place.Last;
            if (!striped || (!everyLine && place != Place.Inside))
                return new Line(place, 0, 0);

            // Hidden lines are not counted: what is left on show keeps its stripes in turn.
            int at = hidden.Length == 0 ? -1 : Array.BinarySearch(hidden, line);
            int shown = line - first - _skipped - (at < 0 ? hidden.Length == 0 ? 0 : ~at : at);
            int size = firstSize + secondSize;
            return new Line(place, shown % size < firstSize ? (byte)1 : (byte)2, shown / size);
        }
    }
}
