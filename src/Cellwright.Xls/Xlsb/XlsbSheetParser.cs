using System.Buffers.Binary;
using Cellwright.Model;
using Cellwright.Streaming;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Formulas;
using Cellwright.Xls.Reading;

namespace Cellwright.Xls.Xlsb;

/// <summary>
/// Reads one worksheet part into the same <see cref="WorksheetContentSink"/> the xlsx and xls
/// readers fill.
/// </summary>
/// <remarks>
/// One thing here is unlike every other reader in this library: a cell record does not say
/// which row it is in. Every cell carries only its column, and the row is whichever
/// <c>BrtRowHdr</c> came before it (MS-XLSB 2.5.10). The parser therefore has a current row,
/// and a part that opens with a cell rather than a row header has nowhere to put it.
/// </remarks>
internal sealed class XlsbSheetParser(
    XlsGlobals globals,
    PtgDecoder decoder,
    Action<WorkbookWarning> warn,
    DocumentLoadBudgetState? loadBudget = null,
    CancellationToken cancellationToken = default)
{
    private int _row;
    private bool _hasRow;

    /// <summary>
    /// Formulas that several cells share, by the cell that states them. It is the first of the
    /// cells and not always the corner of their range, which may have been overwritten since.
    /// </summary>
    private readonly Dictionary<CellRef, (byte[] Tokens, byte[] Constants)> _sharedFormulas = [];

    /// <summary>The first cells of the array formulas, whose text has been taken care of.</summary>
    private readonly HashSet<CellRef> _arrayFormulas = [];

    /// <summary>Cells that hold no formula but the cell that states it, with PtgExp.</summary>
    private readonly List<(CellRef Cell, CellRef Master)> _members = [];

    /// <summary>Whether the last formula cell is marked as the first cell of a dynamic array.</summary>
    private bool _isDynamic;

    /// <summary>Collects conditional formatting: a range header followed by its rules.</summary>
    private readonly XlsbConditionalFormats _conditionalFormats = new(decoder);

    public void Parse(byte[] part, WorksheetContentSink sink)
    {
        int metadata = 0; // That of the cell which comes next.
        var reader = new Biff12Reader(part);
        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();
            ReadOnlySpan<byte> body = reader.Record;
            switch (reader.RecordType)
            {
                case Biff12RecordType.RowHdr:
                    ReadRow(sink, body);
                    break;

                case Biff12RecordType.CellMeta when body.Length >= 4:
                    metadata = BinaryPrimitives.ReadInt32LittleEndian(body);
                    continue;
                case Biff12RecordType.ValueMeta:
                    continue;

                case Biff12RecordType.CellBlank:
                    SetCell(sink, body, CellValue.Blank);
                    break;
                case Biff12RecordType.CellRk:
                    ReadRk(sink, body);
                    break;
                case Biff12RecordType.CellError:
                    ReadError(sink, body);
                    break;
                case Biff12RecordType.CellBool:
                    ReadBool(sink, body);
                    break;
                case Biff12RecordType.CellReal:
                    ReadReal(sink, body);
                    break;
                case Biff12RecordType.CellSt:
                    ReadInlineString(sink, body);
                    break;
                case Biff12RecordType.CellIsst:
                    ReadSharedString(sink, body);
                    break;
                case Biff12RecordType.CellRString:
                    ReadRichString(sink, body);
                    break;

                case Biff12RecordType.FmlaNum or Biff12RecordType.FmlaString or
                     Biff12RecordType.FmlaBool or Biff12RecordType.FmlaError:
                    _isDynamic = globals.DynamicArrays.Contains(metadata);
                    ReadFormulaCell(sink, body, reader.RecordType);
                    break;

                // The formula itself comes behind the first of the cells that point at it.
                case Biff12RecordType.ShrFmla:
                    ReadSharedFormula(body);
                    break;
                case Biff12RecordType.ArrFmla:
                    ReadArrayFormula(sink, body);
                    break;

                case Biff12RecordType.BeginWsView:
                    ReadView(sink, body);
                    break;
                case Biff12RecordType.Pane:
                    ReadPane(sink, body);
                    break;

                case Biff12RecordType.WsFmtInfo:
                    ReadDefaultSizes(sink.Sheet, body);
                    break;
                case Biff12RecordType.ColInfo:
                    ReadColumns(sink, body);
                    break;
                case Biff12RecordType.MergeCell:
                    ReadMerge(sink, body);
                    break;
                case Biff12RecordType.HLink:
                    ReadHyperlink(sink, body);
                    break;

                case Biff12RecordType.DVal:
                    XlsbValidationRecord.Read(body, sink, decoder, warn);
                    break;

                case Biff12RecordType.BeginConditionalFormatting:
                    _conditionalFormats.BeginGroup(body);
                    break;

                case Biff12RecordType.BeginCFRule:
                    _conditionalFormats.ReadRule(body);
                    break;

                case Biff12RecordType.EndCFRule:
                    _conditionalFormats.EndRule();
                    break;

                case Biff12RecordType.BeginColorScale:
                    _conditionalFormats.BeginColorScale();
                    break;

                case Biff12RecordType.BeginDatabar:
                    _conditionalFormats.BeginDataBar(body);
                    break;

                case Biff12RecordType.BeginIconSet:
                    _conditionalFormats.BeginIconSet(body);
                    break;

                case Biff12RecordType.CFVO:
                    _conditionalFormats.ReadValueObject(body);
                    break;

                case Biff12RecordType.Color:
                    _conditionalFormats.ReadColor(body);
                    break;

                default:
                    break;
            }

            metadata = 0;
        }

        Finish(sink);
    }

    /// <summary>
    /// How the window shows the sheet (MS-XLSB 2.4.303). The flags and the zoom matter, the position
    /// of the cursor and the zoom of the other views do not.
    /// </summary>
    private static void ReadView(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 20)
            return;

        if ((BinaryPrimitives.ReadUInt16LittleEndian(body) & 0x0004) == 0)
            sink.OnGridLinesHidden();

        int percent = BinaryPrimitives.ReadUInt16LittleEndian(body[18..]);
        if (percent is >= 10 and <= 400)
            sink.OnZoomScale(percent);
    }

    /// <summary>
    /// The split of the window (MS-XLSB 2.4.723): two numbers, the first cell behind it, the active
    /// pane, the flags. The numbers count columns and rows only where the panes are frozen.
    /// </summary>
    private static void ReadPane(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 29 || (body[28] & 0x01) == 0)
            return;

        double columns = BinaryPrimitives.ReadDoubleLittleEndian(body);
        double rows = BinaryPrimitives.ReadDoubleLittleEndian(body[8..]);
        if (columns is >= 0 and < SheetLimits.MaxColumn && rows is >= 0 and < SheetLimits.MaxRow)
            sink.OnFrozenPane((int)rows, (int)columns);
    }

    private void ReadRow(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 13)
            return;

        _row = (int)BinaryPrimitives.ReadUInt32LittleEndian(body) + 1;
        _hasRow = SheetLimits.IsValidRow(_row);
        if (!_hasRow)
            return;

        int styleIndex = (int)BinaryPrimitives.ReadUInt32LittleEndian(body[4..]);
        int twips = BinaryPrimitives.ReadUInt16LittleEndian(body[8..]);

        // Byte 10 carries only the two padding hints; everything that matters about the row is
        // in byte 11 (MS-XLSB 2.4.770).
        byte padding = body[10];
        byte flags = body[11];

        bool customHeight = (flags & 0x20) != 0;
        bool hasStyle = (flags & 0x40) != 0;
        var definition = new RowDefinition(
            Row: _row,
            Height: customHeight ? twips / 20.0 : null,
            Hidden: (flags & 0x10) != 0,
            OutlineLevel: flags & 0x07,
            Collapsed: (flags & 0x08) != 0,
            RawStyleIndex: 0,
            ThickTop: (padding & 0x01) != 0,
            ThickBottom: (padding & 0x02) != 0);

        if (definition.IsEmpty && !hasStyle)
            return;

        sink.OnRow(definition);
        if (hasStyle)
            sink.Sheet.RowTable[_row] = sink.Sheet.RowTable[_row] with { Style = globals.StyleOf(styleIndex) };
    }

    private void ReadRk(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 12)
            return;

        double number = BiffValues.DecodeRk(BinaryPrimitives.ReadUInt32LittleEndian(body[8..]));
        SetCell(sink, body, number);
    }

    private void ReadReal(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 16)
            return;

        SetCell(sink, body, BinaryPrimitives.ReadDoubleLittleEndian(body[8..]));
    }

    private void ReadBool(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 9)
            return;

        SetCell(sink, body, CellValue.Boolean(body[8] != 0));
    }

    private void ReadError(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 9)
            return;

        SetCell(sink, body, CellValue.Error(Biff12Values.ReadError(body[8])));
    }

    private void ReadInlineString(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        int offset = 8;
        SetCell(sink, body, Text(Biff12Values.ReadString(body, ref offset, loadBudget)));
    }

    /// <summary>Rich text written straight into the cell along with its formatting runs.</summary>
    private void ReadRichString(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 9 || !TryCell(body, out CellRef cell, out int styleIndex))
            return;

        string text = XlsbStringTable.ReadRichString(body[8..], globals, out RichText? rich, loadBudget);
        CellValue textValue = Text(text);
        sink.OnPooledCell(cell, textValue, globals.StyleOf(styleIndex), formula: null);
        if (rich is { IsFormatted: true } && textValue.GetText().Length == rich.Text.Length)
            sink.Sheet.RichStringTable[cell] = new IO.RichStringMarkup(rich.Text, Streaming.RichTextMarkup.ToMarkup(rich));
    }

    private void ReadSharedString(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 12 || !TryCell(body, out CellRef cell, out int styleIndex))
            return;

        int index = (int)BinaryPrimitives.ReadUInt32LittleEndian(body[8..]);
        CellValue textValue = Text(globals.StringAt(index), accountText: false);
        sink.OnPooledCell(cell, textValue, globals.StyleOf(styleIndex), formula: null);
        if (globals.RichStringAt(index) is { IsFormatted: true } rich &&
            textValue.GetText().Length == rich.Text.Length)
        {
            sink.Sheet.RichStringTable[cell] = new IO.RichStringMarkup(rich.Text, Streaming.RichTextMarkup.ToMarkup(rich));
        }
    }

    /// <summary>
    /// A formula cell: its cached result, then the tokens. A cell inside a shared or array
    /// formula does not repeat the expression. It names the cell that states it, and is matched
    /// to that one once the sheet has been read.
    /// </summary>
    private void ReadFormulaCell(WorksheetContentSink sink, ReadOnlySpan<byte> body, int type)
    {
        if (!TryCell(body, out CellRef cell, out int styleIndex))
            return;

        int offset = 8;
        if (type == Biff12RecordType.FmlaNum && offset + 8 <= body.Length)
        {
            SetCell(sink, body, BinaryPrimitives.ReadDoubleLittleEndian(body[offset..]));
            offset += 8;
        }
        else
        {
            sink.OnPooledCell(cell, ReadCachedValue(body, ref offset, type), globals.StyleOf(styleIndex), formula: null);
        }

        offset += 2;                                        // The flags of the formula itself.
        Biff12Values.TryReadFormula(
            body, ref offset, out ReadOnlySpan<byte> tokens, out ReadOnlySpan<byte> constants);
        if (tokens.Length < 5 || tokens[0] != PtgExp)
        {
            Render(sink, cell, tokens, constants);
            return;
        }

        // The token has the row of the cell that states the formula, and its column follows the
        // tokens (MS-XLSB 2.5.98.40).
        int row = BinaryPrimitives.ReadInt32LittleEndian(tokens[1..]) + 1;
        int column = constants.Length >= 4 ? BinaryPrimitives.ReadInt32LittleEndian(constants) + 1 : cell.Column;
        _members.Add((cell, new CellRef(row, column)));
    }

    /// <summary>The token that stands in for a shared or array formula stated elsewhere.</summary>
    private const byte PtgExp = 0x01;

    private CellValue ReadCachedValue(ReadOnlySpan<byte> body, ref int offset, int type) => type switch
    {
        Biff12RecordType.FmlaBool when offset < body.Length => CellValue.Boolean(body[offset++] != 0),
        Biff12RecordType.FmlaError when offset < body.Length => CellValue.Error(Biff12Values.ReadError(body[offset++])),
        Biff12RecordType.FmlaString => Text(Biff12Values.ReadString(body, ref offset, loadBudget)),
        _ => CellValue.Blank,
    };

    /// <summary>A shared formula: the range it was filled over, then its tokens.</summary>
    private void ReadSharedFormula(ReadOnlySpan<byte> body)
    {
        int offset = 16;
        if (!Biff12Values.TryReadFormula(
                body, ref offset, out ReadOnlySpan<byte> tokens, out ReadOnlySpan<byte> constants))
        {
            return;
        }

        (byte[], byte[]) formula = (tokens.ToArray(), constants.ToArray());
        if (_members.Count > 0)
            _sharedFormulas[_members[^1].Master] = formula;

        // In case a file by another program points at the corner of the range regardless.
        _sharedFormulas.TryAdd(ReadRange(body).Start, formula);
    }

    /// <summary>An array formula: the cells it fills, a byte of flags, then its tokens.</summary>
    private void ReadArrayFormula(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        int offset = 17;
        if (!Biff12Values.TryReadFormula(
                body, ref offset, out ReadOnlySpan<byte> tokens, out ReadOnlySpan<byte> constants))
        {
            return;
        }

        RangeRef range = ReadRange(body);
        if (!range.Start.IsValid || !range.End.IsValid)
            return;

        _arrayFormulas.Add(range.Start);
        if (Render(sink, range.Start, tokens, constants) is not { } text)
            return;

        sink.OnFormulaGroup(new FormulaGroup(FormulaGroupKind.Array, range.Start, range, text), sharedIndex: null);
        if (_isDynamic)
            sink.Sheet.TakeAsDynamic(range.Start);
    }

    /// <summary>
    /// The size of the columns and rows that state none (BrtWsFmtInfo): a width, or all ones for
    /// none, the count of digits that goes for it then, and a height with the flag that insists on it.
    /// </summary>
    private static void ReadDefaultSizes(Worksheet sheet, ReadOnlySpan<byte> body)
    {
        if (body.Length < 12)
            return;

        uint width = BinaryPrimitives.ReadUInt32LittleEndian(body);
        if (width <= SheetLimits.MaxColumnWidth * 256)
            sheet.DefaultColumnWidth = width / 256.0;

        int digits = BinaryPrimitives.ReadUInt16LittleEndian(body[4..]);
        if (digits <= SheetLimits.MaxColumnWidth)
            sheet.BaseColumnWidth = digits;

        if ((body[8] & 0x01) != 0)
            sheet.DefaultRowHeight = Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(body[6..]) / 20.0, SheetLimits.MaxRowHeight);
    }

    private void ReadColumns(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 18)
            return;

        int first = (int)BinaryPrimitives.ReadUInt32LittleEndian(body) + 1;
        int last = (int)BinaryPrimitives.ReadUInt32LittleEndian(body[4..]) + 1;
        int width = (int)BinaryPrimitives.ReadUInt32LittleEndian(body[8..]);
        int styleIndex = (int)BinaryPrimitives.ReadUInt32LittleEndian(body[12..]);
        ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(body[16..]);

        last = Math.Min(last, SheetLimits.MaxColumn);
        for (int column = Math.Max(first, 1); column <= last; column++)
        {
            sink.OnColumn(new ColumnDefinition(
                Column: column,
                Width: width / 256.0,
                Hidden: (flags & 0x01) != 0,
                OutlineLevel: (flags >> 8) & 0x07,
                Collapsed: (flags & 0x1000) != 0,
                RawStyleIndex: 0,
                BestFit: (flags & 0x04) != 0));

            if (styleIndex != 0)
                sink.Sheet.ColumnTable[column] = sink.Sheet.ColumnTable[column] with { Style = globals.StyleOf(styleIndex) };
        }
    }

    private static void ReadMerge(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 16)
            return;

        sink.OnMerge(ReadRange(body));
    }

    private static void ReadHyperlink(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 16)
            return;

        RangeRef range = ReadRange(body);
        int offset = 16;
        string? relationship = Biff12Values.ReadNullableString(body, ref offset);
        string location = Biff12Values.ReadString(body, ref offset);
        string tooltip = Biff12Values.ReadString(body, ref offset);
        string display = Biff12Values.ReadString(body, ref offset);

        sink.OnHyperlink(
            range,
            string.IsNullOrEmpty(relationship) ? null : relationship,
            location.Length == 0 ? null : location,
            tooltip.Length == 0 ? null : tooltip,
            display.Length == 0 ? null : display);
    }

    /// <summary>
    /// Resolves the cells that pointed at another once the whole sheet is known. The relative
    /// references of a shared formula are distances, so each cell decodes it from where it stands.
    /// The cells of an array formula keep their values only: its text belongs to the first.
    /// </summary>
    private void Finish(WorksheetContentSink sink)
    {
        foreach ((CellRef cell, CellRef master) in _members)
        {
            if (!_arrayFormulas.Contains(master))
            {
                (byte[] Tokens, byte[] Constants) formula = _sharedFormulas.GetValueOrDefault(master, ([], []));
                Render(sink, cell, formula.Tokens, formula.Constants);
            }
        }

        _conditionalFormats.Finish(sink.Sheet, warn);
    }

    /// <summary>Gives a cell the text of its formula, or says that there is none.</summary>
    private string? Render(
        WorksheetContentSink sink, CellRef cell, ReadOnlySpan<byte> tokens, ReadOnlySpan<byte> constants)
    {
        string? text = decoder.Decode(tokens, constants, cell);
        if (text is null)
        {
            warn(new WorkbookWarning(
                "UndecodedFormula",
                $"A formula in '{sink.Sheet.Name}' uses a construct this library cannot render; its last value was kept instead.",
                cell));
            return null;
        }

        loadBudget?.AddCellText(text);
        sink.Sheet.Formulas.Set(cell.Row, cell.Column, text);
        return text;
    }

    private static RangeRef ReadRange(ReadOnlySpan<byte> body) => new(
        new CellRef((int)BinaryPrimitives.ReadUInt32LittleEndian(body) + 1,
            (int)BinaryPrimitives.ReadUInt32LittleEndian(body[8..]) + 1),
        new CellRef((int)BinaryPrimitives.ReadUInt32LittleEndian(body[4..]) + 1,
            (int)BinaryPrimitives.ReadUInt32LittleEndian(body[12..]) + 1));

    /// <summary>
    /// Resolves which cell a record is about. The column and the style come from the record's
    /// own <c>Cell</c> structure; the row is whichever header the parser last passed.
    /// </summary>
    private bool TryCell(ReadOnlySpan<byte> body, out CellRef cell, out int styleIndex)
    {
        cell = default;
        if (!_hasRow || !Biff12Values.TryReadCell(body, out int column, out styleIndex))
        {
            styleIndex = 0;
            return false;
        }

        column++;
        if (!SheetLimits.IsValidColumn(column))
            return false;

        cell = new CellRef(_row, column);
        return true;
    }

    /// <summary>
    /// Writes a number as the value its format says it is: a date in a spreadsheet is a number
    /// with a date format on it and nothing else, so the format table is the only clue.
    /// </summary>
    private void SetCell(WorksheetContentSink sink, ReadOnlySpan<byte> body, double number)
    {
        if (!TryCell(body, out CellRef cell, out int styleIndex))
            return;

        CellValue value = globals.TemporalOf(styleIndex) switch
        {
            Styles.TemporalKind.Date => TemporalValue.AsDate(number, globals.DateSystem),
            Styles.TemporalKind.Duration => TemporalValue.AsDuration(number),
            _ => CellValue.Number(number),
        };

        sink.OnPooledCell(cell, value, globals.StyleOf(styleIndex), formula: null);
    }

    private void SetCell(WorksheetContentSink sink, ReadOnlySpan<byte> body, in CellValue value)
    {
        if (TryCell(body, out CellRef cell, out int styleIndex))
            sink.OnPooledCell(cell, value, globals.StyleOf(styleIndex), formula: null);
    }

    /// <summary>Cuts text to what a cell can hold, saying so rather than dropping the cell.</summary>
    private CellValue Text(string text, bool accountText = true)
    {
        if (accountText)
            loadBudget?.AddCellText(text);

        if (text.Length <= SheetLimits.MaxCellTextLength)
            return CellValue.Text(text);

        warn(new WorkbookWarning(
            "TextTooLong",
            $"A cell holds {text.Length} characters, more than the {SheetLimits.MaxCellTextLength} a cell can carry; it was cut."));
        return CellValue.Text(text[..SheetLimits.MaxCellTextLength]);
    }
}
