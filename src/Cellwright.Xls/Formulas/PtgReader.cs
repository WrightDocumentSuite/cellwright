using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Reading;

namespace Cellwright.Xls.Formulas;

/// <summary>
/// Takes the fields of formula tokens off the front of a token stream, and what some tokens keep
/// apart — the values of an array constant — off the front of the data behind it.
/// </summary>
/// <remarks>
/// Excel 5, Excel 97 and the binary package write the same tokens with fields of different widths,
/// and those are all told apart here. A stream that ends too early shows as an
/// <see cref="ArgumentOutOfRangeException"/>.
/// </remarks>
internal ref struct PtgReader(
    ReadOnlySpan<byte> tokens, ReadOnlySpan<byte> constants, XlsGlobals globals, CellRef anchor, FormulaHome home)
{
    /// <summary>The mark of a row, or of the row of a cell, that is relative.</summary>
    private const int RelativeRow = 0x8000;

    /// <summary>The mark of a relative column.</summary>
    private const int RelativeColumn = 0x4000;

    private ReadOnlySpan<byte> _tokens = tokens;
    private ReadOnlySpan<byte> _constants = constants;

    /// <summary>Whether all tokens have been read.</summary>
    public readonly bool IsAtEnd => _tokens.IsEmpty;

    private readonly bool IsBiff12 => globals.Version == BiffVersion.Biff12;

    private readonly bool IsBiff5 => globals.Version < BiffVersion.Biff8;

    /// <summary>How many rows a sheet of this format has.</summary>
    private readonly int Rows => IsBiff12 ? SheetLimits.MaxRow : IsBiff5 ? 16_384 : XlsGrid.Rows;

    /// <summary>How many columns a sheet of this format has.</summary>
    private readonly int Columns => IsBiff12 ? SheetLimits.MaxColumn : XlsGrid.Columns;

    public void Skip(int count) => Take(ref _tokens, count);

    public byte ReadByte() => Take(ref _tokens, 1)[0];

    public int ReadUInt16() => BinaryPrimitives.ReadUInt16LittleEndian(Take(ref _tokens, 2));

    public uint ReadUInt32() => BinaryPrimitives.ReadUInt32LittleEndian(Take(ref _tokens, 4));

    public double ReadDouble() => BinaryPrimitives.ReadDoubleLittleEndian(Take(ref _tokens, 8));

    /// <summary>Reads the text of a string literal.</summary>
    public string ReadText() => ReadText(ref _tokens, isConstant: false);

    /// <summary>Steps over a reference that is gone, which keeps the room it took.</summary>
    public void SkipReference(bool isArea) =>
        Skip(IsBiff12 ? (isArea ? 12 : 6) : IsBiff5 ? (isArea ? 6 : 3) : isArea ? 8 : 4);

    /// <summary>
    /// Reads a cell as text, or nothing when no sheet has it.
    /// </summary>
    /// <param name="isOffset">Whether relative parts are kept as offsets from the cell of the formula.</param>
    public string? ReadCell(bool isOffset)
    {
        (int row, int rowMarks) = ReadRow();
        (int column, int columnMarks) = ReadColumn();
        return Locate(row, column, rowMarks | columnMarks, isOffset) is { } cell ? cell.ToString() : null;
    }

    /// <summary>
    /// Reads a range as text. Whole rows and columns are kept as the ranges they are on a sheet
    /// of the format, and are given their short names back: <c>A:A</c> has more rows today.
    /// </summary>
    /// <param name="isOffset">Whether relative parts are kept as offsets from the cell of the formula.</param>
    public string? ReadArea(bool isOffset)
    {
        (int row1, int firstMarks) = ReadRow();
        (int row2, int lastMarks) = ReadRow();
        (int column1, int columnMarks1) = ReadColumn();
        (int column2, int columnMarks2) = ReadColumn();
        if (Locate(row1, column1, firstMarks | columnMarks1, isOffset) is not { } first ||
            Locate(row2, column2, lastMarks | columnMarks2, isOffset) is not { } last)
        {
            return null;
        }

        // An offset may have run round the edge, and then the corners have changed sides.
        if (first.Row > last.Row)
            (first, last) = (first with { Row = last.Row, IsRowFixed = last.IsRowFixed }, last with { Row = first.Row, IsRowFixed = first.IsRowFixed });
        if (first.Column > last.Column)
            (first, last) = (first with { Column = last.Column, IsColumnFixed = last.IsColumnFixed }, last with { Column = first.Column, IsColumnFixed = first.IsColumnFixed });

        bool isAllColumns = first.Column == 1 && (last.Column == Columns || last.Column == SheetLimits.MaxColumn);
        if (first.Row == 1 && (last.Row == Rows || last.Row == SheetLimits.MaxRow))
        {
            return isAllColumns
                ? $"{first.RowText}:{(last with { Row = SheetLimits.MaxRow }).RowText}"
                : $"{first.ColumnText}:{last.ColumnText}";
        }

        return isAllColumns ? $"{first.RowText}:{last.RowText}" : $"{first}:{last}";
    }

    /// <summary>
    /// Reads which sheets a reference is on: the book they belong to, the first and the last, all
    /// counted from zero. Returns nothing when the file does not say.
    /// </summary>
    public (int SupBook, int First, int Last)? ReadSheets()
    {
        if (!IsBiff5)
        {
            int index = ReadUInt16();
            return index < globals.ExternSheets.Count ? globals.ExternSheets[index] : null;
        }

        // Excel 5 states the sheets in the token when they are of this workbook, whose links are
        // numbered below zero. Every sheet of another one has a link of its own, counted from one,
        // and the token names the last sheet by its link too.
        int link = (short)ReadUInt16();
        Skip(8);
        int first = (short)ReadUInt16();
        int last = (short)ReadUInt16();
        return link < 0 ? (XlsSupBook.OwnBook, first, last) : (link - 1, 0, Math.Max(0, last - link));
    }

    /// <summary>Reads the position of a name among those of the workbook, counted from one.</summary>
    public int ReadName()
    {
        if (IsBiff12)
            return (int)ReadUInt32();

        int index = ReadUInt16();
        Skip(IsBiff5 ? 12 : 2);
        return index;
    }

    /// <summary>
    /// Reads a link and the position of a name behind it, counted from one. In Excel 5 the link
    /// is counted from one as well, and is below zero for this workbook.
    /// </summary>
    public (int Link, int Index) ReadLinkedName()
    {
        int link = ReadUInt16();
        if (IsBiff5)
        {
            link = (short)link;
            Skip(8);
        }

        return (link, ReadName());
    }

    /// <summary>
    /// Steps over what a <c>PtgMemArea</c> keeps of the rectangles its expression comes to. The
    /// expression follows and says the same.
    /// </summary>
    public void SkipRectangles()
    {
        // A rule and a shared formula have no room for such data.
        if (_constants.IsEmpty)
            return;

        long count = IsBiff12
            ? BinaryPrimitives.ReadUInt32LittleEndian(Take(ref _constants, 4))
            : BinaryPrimitives.ReadUInt16LittleEndian(Take(ref _constants, 2));
        Take(ref _constants, (int)Math.Min(count * (IsBiff12 ? 16 : IsBiff5 ? 6 : 8), int.MaxValue));
    }

    /// <summary>Reads the next array constant as text, <c>{1,2;3,4}</c>, or nothing when it holds what none can.</summary>
    public string? ReadArray()
    {
        Skip(IsBiff12 ? 14 : 7);

        int rows;
        int columns;
        if (IsBiff12)
        {
            rows = BinaryPrimitives.ReadInt32LittleEndian(Take(ref _constants, 4));
            columns = BinaryPrimitives.ReadInt32LittleEndian(Take(ref _constants, 4));
        }
        else
        {
            // Excel 97 counts from the first value, Excel 5 has the plain number, where 256
            // columns do not fit.
            columns = Take(ref _constants, 1)[0];
            rows = BinaryPrimitives.ReadUInt16LittleEndian(Take(ref _constants, 2));
            if (!IsBiff5)
                (rows, columns) = (rows + 1, columns + 1);
            else if (columns == 0)
                columns = 256;
        }

        if (rows < 1 || columns < 1)
            return null;

        var text = new StringBuilder("{");
        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                if (column > 0)
                    text.Append(',');
                else if (row > 0)
                    text.Append(';');
                if (ReadValue() is not { } value)
                    return null;
                text.Append(value);
            }
        }

        return text.Append('}').ToString();
    }

    /// <summary>A number as a formula spells it, or nothing for what is none.</summary>
    public static string? NumberText(double number) =>
        double.IsFinite(number) ? number.ToString("R", CultureInfo.InvariantCulture) : null;

    /// <summary>Text as a formula quotes it.</summary>
    public static string Quoted(string text) => $"\"{text.Replace("\"", "\"\"", StringComparison.Ordinal)}\"";

    private string? ReadValue()
    {
        byte kind = Take(ref _constants, 1)[0];
        if (IsBiff12)
        {
            return kind switch
            {
                0 => NumberText(BinaryPrimitives.ReadDoubleLittleEndian(Take(ref _constants, 8))),
                1 => Quoted(ReadText(ref _constants, isConstant: true)),
                2 => LogicalText(Take(ref _constants, 1)[0]),
                4 => BiffValues.DecodeError(Take(ref _constants, 4)[0]).ToText(),
                _ => null,
            };
        }

        return kind switch
        {
            1 => NumberText(BinaryPrimitives.ReadDoubleLittleEndian(Take(ref _constants, 8))),
            2 => Quoted(ReadText(ref _constants, isConstant: true)),
            4 => LogicalText(Take(ref _constants, 8)[0]),
            16 => BiffValues.DecodeError(Take(ref _constants, 8)[0]).ToText(),
            _ => null,
        };
    }

    /// <summary>A logical value as a formula spells it.</summary>
    public static string LogicalText(byte value) => value != 0 ? "TRUE" : "FALSE";

    /// <summary>
    /// Reads text. The package spends two bytes on the length and two on every character; before
    /// it a literal has one byte of length and a constant two — but one in Excel 5, whose text is
    /// in the code page of the file. Excel 97 says of each whether its characters are wide.
    /// </summary>
    private readonly string ReadText(ref ReadOnlySpan<byte> source, bool isConstant)
    {
        int length = IsBiff12 || (isConstant && !IsBiff5)
            ? BinaryPrimitives.ReadUInt16LittleEndian(Take(ref source, 2))
            : Take(ref source, 1)[0];
        if (IsBiff5)
            return globals.Encoding.GetString(Take(ref source, length));

        return IsBiff12 || (Take(ref source, 1)[0] & 0x01) != 0
            ? Encoding.Unicode.GetString(Take(ref source, 2 * length))
            : Encoding.Latin1.GetString(Take(ref source, length));
    }

    /// <summary>Reads a row with the marks that stand in it, which only Excel 5 has there.</summary>
    private (int Number, int Marks) ReadRow()
    {
        if (IsBiff12)
            return ((int)ReadUInt32(), 0);

        int row = ReadUInt16();
        return IsBiff5 ? (row & 0x3FFF, row & (RelativeRow | RelativeColumn)) : (row, 0);
    }

    /// <summary>Reads a column with the marks that stand in it.</summary>
    private (int Number, int Marks) ReadColumn()
    {
        if (IsBiff5)
            return (ReadByte(), 0);

        int column = ReadUInt16();
        return (column & 0x3FFF, column & (RelativeRow | RelativeColumn));
    }

    private readonly Corner? Locate(int row, int column, int marks, bool isOffset)
    {
        bool isRowFixed = (marks & RelativeRow) == 0;
        bool isColumnFixed = (marks & RelativeColumn) == 0;
        var corner = new Corner(
            1 + Resolve(row, isRowFixed, isOffset, anchor.Row - 1, Rows, SheetLimits.MaxRow),
            1 + Resolve(column, isColumnFixed, isOffset, anchor.Column - 1, Columns, SheetLimits.MaxColumn),
            isRowFixed,
            isColumnFixed);
        return SheetLimits.IsValidRow(corner.Row) && SheetLimits.IsValidColumn(corner.Column) ? corner : null;
    }

    /// <summary>The row or column, counted from zero, that a stored number stands for.</summary>
    private readonly int Resolve(int stored, bool isFixed, bool isOffset, int origin, int size, int presentSize)
    {
        if (isFixed || (!isOffset && home != FormulaHome.Name))
            return stored;

        stored = Wrap(stored, size);
        return home is FormulaHome.Cell or FormulaHome.Validation
            ? Wrap(origin + stored, size)
            : Wrap(origin + (stored < size / 2 ? stored : stored - size), presentSize);
    }

    private static int Wrap(int number, int size) => ((number % size) + size) % size;

    private static ReadOnlySpan<byte> Take(ref ReadOnlySpan<byte> source, int count)
    {
        ReadOnlySpan<byte> taken = source[..count];
        source = source[count..];
        return taken;
    }

    /// <summary>A cell of a reference, counted from one, and which halves of it are fixed.</summary>
    private readonly record struct Corner(int Row, int Column, bool IsRowFixed, bool IsColumnFixed)
    {
        public string RowText => (IsRowFixed ? "$" : "") + Row.ToString(CultureInfo.InvariantCulture);

        public string ColumnText => (IsColumnFixed ? "$" : "") + ColumnName.Format(Column);

        public override string ToString() => ColumnText + RowText;
    }
}
