using System.Buffers.Binary;
using Cellwright.Model;
using Cellwright.Streaming;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Formulas;

namespace Cellwright.Xls.Reading;

/// <summary>
/// Reads one sheet's substream — the cell table and everything around it — into a
/// <see cref="WorksheetContentSink"/>, the same receiver the xlsx reader fills.
/// </summary>
/// <param name="reader">Reader positioned just past the sheet's opening BOF.</param>
/// <param name="globals">What the workbook's global substream said.</param>
/// <param name="decoder">Renders the sheet's formulas.</param>
/// <param name="substreamEnd">
/// Where the next substream begins, which is as far as this one can possibly run. A sheet may
/// hold substreams of its own — an embedded chart is one — and telling those apart from the
/// next sheet is only possible by knowing where the next sheet starts.
/// </param>
/// <param name="warn">Reports what could be recovered but not understood.</param>
/// <param name="loadBudget">Shared resource counters for this import.</param>
/// <param name="cancellationToken">Cancels record parsing.</param>
internal sealed class SheetParser(
    BiffReader reader,
    XlsGlobals globals,
    PtgDecoder decoder,
    int substreamEnd,
    Action<WorkbookWarning> warn,
    DocumentLoadBudgetState? loadBudget = null,
    CancellationToken cancellationToken = default)
{
    /// <summary>The pending formula, waiting for the String record that may follow it.</summary>
    private CellRef _pendingStringCell;
    private bool _hasPendingString;
    private bool _isFrozen;

    /// <summary>
    /// Formulas that several cells share, by the cell that states them. It is the first of the
    /// cells and not always the corner of their range, which may have been overwritten since.
    /// </summary>
    private readonly Dictionary<CellRef, byte[]> _sharedFormulas = [];

    /// <summary>The first cells of the array formulas, whose text has been taken care of.</summary>
    private readonly HashSet<CellRef> _arrayFormulas = [];

    /// <summary>
    /// Cells that hold no formula but the cell that states it, with PtgExp. The formula comes
    /// after the first of them.
    /// </summary>
    private readonly List<(CellRef Cell, CellRef Master)> _members = [];

    /// <summary>What the sheet's formulas link to. Only Excel 5 says so in every sheet.</summary>
    private readonly List<XlsSupBook> _links = [];

    /// <summary>
    /// Collects the notes of the sheet, or <see langword="null"/> before BIFF8: the older Note
    /// record carries its text itself in a shape this reader does not take apart.
    /// </summary>
    private readonly CommentCollector? _comments =
        globals.Version >= BiffVersion.Biff8 ? new CommentCollector() : null;

    /// <summary>Collects the print settings, which arrive scattered over the whole substream.</summary>
    private readonly PageSetupCollector _pageSetup = new();

    /// <summary>The sheet's drawing layer, in the pieces it arrives in. See <see cref="EscherPictures.Join"/>.</summary>
    private readonly List<byte[]> _drawing = [];

    /// <summary>Collects conditional formatting: a range header followed by its rules.</summary>
    private readonly ConditionalFormatCollector _conditionalFormats = Attach(globals);

    private static ConditionalFormatCollector Attach(XlsGlobals globals)
    {
        var collector = new ConditionalFormatCollector();
        collector.Attach(globals);
        return collector;
    }

    /// <summary>Reads to the sheet's EOF, filling the sink.</summary>
    public void Parse(WorksheetContentSink sink)
    {
        Worksheet sheet = sink.Sheet;
        bool isBiff5 = globals.Version < BiffVersion.Biff8;
        if (isBiff5)
            decoder.Books = _links;

        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();
            ReadOnlySpan<byte> body = reader.Record.Span;
            switch (reader.RecordType)
            {
                case BiffRecordType.Eof:
                    Finish(sink);
                    return;

                case BiffRecordType.Bof:
                    // A sheet can hold substreams of its own: an embedded chart is one, and
                    // everything after it — the window, the merges, the notes — still belongs
                    // to this sheet. Only a BOF where the next sheet starts ends this one.
                    if (reader.RecordOffset < substreamEnd)
                    {
                        SkipNestedSubstream();
                        break;
                    }

                    // A substream should close with EOF, and files exist where one does not.
                    warn(new WorkbookWarning(
                        "MissingEof",
                        $"The substream of '{sheet.Name}' has no end marker; it was taken to end where the next one begins."));
                    Finish(sink);
                    return;

                case BiffRecordType.Row:
                    ReadRow(sink, body);
                    break;

                case BiffRecordType.Blank:
                    ReadBlank(sink, body);
                    break;

                case BiffRecordType.MulBlank:
                    ReadMulBlank(sink, body);
                    break;

                case BiffRecordType.Rk:
                    ReadRk(sink, body);
                    break;

                case BiffRecordType.MulRk:
                    ReadMulRk(sink, body);
                    break;

                case BiffRecordType.Number:
                    ReadNumber(sink, body);
                    break;

                case BiffRecordType.BoolErr:
                    ReadBoolErr(sink, body);
                    break;

                case BiffRecordType.LabelSst:
                    ReadLabelSst(sink, body);
                    break;

                case BiffRecordType.Label or BiffRecordType.RString:
                    ReadLabel(sink, body);
                    break;

                case BiffRecordType.Formula:
                    ReadFormula(sink, body);
                    break;

                case BiffRecordType.String:
                    ReadPendingString(sink, body, reader.ContinuationSizes);
                    break;

                case BiffRecordType.ExternSheet when isBiff5:
                    _links.Add(GlobalsParser.ReadSheetLink(body, globals.Encoding));
                    break;

                case BiffRecordType.ExternName when isBiff5:
                    GlobalsParser.ReadExternName(_links, body, globals);
                    break;

                case BiffRecordType.ShrFmla:
                    ReadSharedFormula(body);
                    break;

                case BiffRecordType.Array:
                    ReadArrayFormula(sink, body);
                    break;

                case BiffRecordType.ColInfo:
                    ReadColumnInfo(sink, body);
                    break;

                case BiffRecordType.DefColWidth or BiffRecordType.DxGCol or BiffRecordType.DefaultRowHeight:
                    ReadDefaultSize(sink.Sheet, reader.RecordType, body);
                    break;

                case BiffRecordType.MergeCells:
                    ReadMergeCells(sink, body);
                    break;

                case BiffRecordType.Window2:
                    ReadWindow2(sink, body);
                    break;

                case BiffRecordType.Scl:
                    ReadZoom(sink, body);
                    break;

                case BiffRecordType.Pane:
                    ReadPane(sink, body);
                    break;

                case BiffRecordType.HLink:
                    HyperlinkRecord.Read(body, sink, warn);
                    break;

                // The tooltip is a record of its own that follows the link it belongs to.
                case BiffRecordType.HLinkTooltip:
                    HyperlinkTooltipRecord.Read(body, sink.Sheet);
                    break;

                case BiffRecordType.Dv:
                    DataValidationRecord.Read(body, sink, decoder, warn);
                    break;

                case BiffRecordType.SheetExt:
                    ReadSheetExt(sink, body);
                    break;

                case BiffRecordType.Protect:
                    if (body.Length >= 2 && BinaryPrimitives.ReadUInt16LittleEndian(body) != 0)
                        sheet.Protection.IsEnabled = true;
                    break;

                case BiffRecordType.MsoDrawing:
                    _drawing.Add(body.ToArray());
                    break;

                case BiffRecordType.Obj:
                    _comments?.OnObj(body);
                    break;

                case BiffRecordType.TxO:
                    _comments?.OnTxO(body, reader.WasContinued ? reader.ContinuationSizes : null);
                    break;

                case BiffRecordType.Note:
                    _comments?.OnNote(body);
                    break;

                case BiffRecordType.WsBool:
                    _pageSetup.OnWsBool(body);
                    break;

                case BiffRecordType.CalcIter:
                    if (body.Length >= 2)
                        globals.IterationEnabled = BinaryPrimitives.ReadUInt16LittleEndian(body) != 0;
                    break;

                case BiffRecordType.CalcCount:
                    if (body.Length >= 2)
                        globals.IterationCount = BinaryPrimitives.ReadInt16LittleEndian(body);
                    break;

                case BiffRecordType.CalcDelta:
                    if (body.Length >= 8)
                        globals.IterationDelta = BinaryPrimitives.ReadDoubleLittleEndian(body);
                    break;

                case BiffRecordType.Setup:
                    _pageSetup.OnSetup(body);
                    break;

                case BiffRecordType.LeftMargin or BiffRecordType.RightMargin
                    or BiffRecordType.TopMargin or BiffRecordType.BottomMargin:
                    _pageSetup.OnMargin(reader.RecordType, body);
                    break;

                case BiffRecordType.Header or BiffRecordType.Footer:
                    _pageSetup.OnHeaderFooterText(reader.RecordType, body);
                    break;

                case BiffRecordType.HeaderFooter:
                    _pageSetup.OnHeaderFooterExtension(body);
                    break;

                case BiffRecordType.HCenter or BiffRecordType.VCenter
                    or BiffRecordType.PrintGrid or BiffRecordType.PrintRowCol:
                    _pageSetup.OnPrintFlag(reader.RecordType, body);
                    break;

                case BiffRecordType.HorizontalPageBreaks or BiffRecordType.VerticalPageBreaks:
                    _pageSetup.OnPageBreaks(reader.RecordType, body);
                    break;

                case BiffRecordType.CondFmt or BiffRecordType.CondFmt12:
                    _conditionalFormats.OnCondFmt(body, reader.RecordType == BiffRecordType.CondFmt12);
                    break;

                case BiffRecordType.Cf:
                    _conditionalFormats.OnCf(body, decoder);
                    break;

                case BiffRecordType.Cf12:
                    _conditionalFormats.OnCf12(body, decoder);
                    break;

                case BiffRecordType.CfEx:
                    _conditionalFormats.OnCfEx(body);
                    break;

                case BiffRecordType.AutoFilterInfo:
                    // The range itself lives in the _FilterDatabase name, applied by the loader.
                    break;

                default:
                    break;
            }
        }

        Finish(sink);
    }

    /// <summary>
    /// Reads past a substream nested in this one, leaving the reader on its end marker. The
    /// nesting is counted because a chart may hold substreams of its own.
    /// </summary>
    private void SkipNestedSubstream()
    {
        int depth = 1;
        while (depth > 0 && reader.RecordOffset < substreamEnd && reader.Read())
        {
            if (reader.RecordType == BiffRecordType.Bof)
                depth++;
            else if (reader.RecordType == BiffRecordType.Eof)
                depth--;
        }
    }

    /// <summary>Applies everything that could only be resolved once the substream ended.</summary>
    private void Finish(WorksheetContentSink sink)
    {
        FinishFormulas(sink);
        _comments?.Finish(sink.Sheet, warn);
        _pageSetup.Finish(sink.Sheet);
        _conditionalFormats.Finish(sink.Sheet, warn);
        FinishPictures(sink.Sheet);
    }

    /// <summary>
    /// Joins the sheet's drawing records and takes the pictures out of them. Nothing happens
    /// when the workbook had no drawing group: without the store there are no bytes to attach,
    /// only shapes naming images that are not there.
    /// </summary>
    private void FinishPictures(Worksheet sheet)
    {
        if (_drawing.Count == 0 || globals.Blips.Count == 0)
            return;

        var shapes = new List<EscherPictures.Shape>();
        EscherPictures.ReadShapes(EscherPictures.Join(_drawing), shapes);
        EscherPictures.Attach(sheet, globals.Blips, shapes);
        _drawing.Clear();
    }

    private void ReadRow(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 16)
            return;

        int row = BinaryPrimitives.ReadUInt16LittleEndian(body) + 1;
        ushort heightField = BinaryPrimitives.ReadUInt16LittleEndian(body[6..]);
        uint flags = BinaryPrimitives.ReadUInt32LittleEndian(body[12..]);

        // The top bit of the height says the row keeps the sheet default rather than its own.
        bool custom = (flags & 0x00000040) != 0;
        double? height = custom || (heightField & 0x8000) == 0 ? (heightField & 0x7FFF) / 20.0 : null;

        bool hasStyle = (flags & 0x00000080) != 0;
        int styleIndex = hasStyle ? (int)((flags >> 16) & 0x0FFF) : 0;

        var definition = new RowDefinition(
            Row: row,
            Height: height,
            Hidden: (flags & 0x00000020) != 0,
            OutlineLevel: (int)(flags & 0x00000007),
            Collapsed: (flags & 0x00000010) != 0,
            RawStyleIndex: 0,
            ThickTop: (flags & 0x10000000) != 0,
            ThickBottom: (flags & 0x20000000) != 0);

        if (definition.IsEmpty && !hasStyle)
            return;

        sink.OnRow(definition);
        if (hasStyle)
            sink.Sheet.RowTable[row] = sink.Sheet.RowTable[row] with { Style = globals.StyleOf(styleIndex) };
    }

    private void ReadBlank(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 6)
            return;

        SetCell(sink, ReadCellRef(body), CellValue.Blank, BinaryPrimitives.ReadUInt16LittleEndian(body[4..]));
    }

    private void ReadMulBlank(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 6)
            return;

        int row = BinaryPrimitives.ReadUInt16LittleEndian(body) + 1;
        int firstColumn = BinaryPrimitives.ReadUInt16LittleEndian(body[2..]) + 1;
        int count = (body.Length - 6) / 2;
        for (int i = 0; i < count; i++)
        {
            int xf = BinaryPrimitives.ReadUInt16LittleEndian(body[(4 + (i * 2))..]);
            SetCell(sink, new CellRef(row, firstColumn + i), CellValue.Blank, xf);
        }
    }

    private void ReadRk(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 10)
            return;

        int xf = BinaryPrimitives.ReadUInt16LittleEndian(body[4..]);
        double number = BiffValues.DecodeRk(BinaryPrimitives.ReadUInt32LittleEndian(body[6..]));
        SetCell(sink, ReadCellRef(body), MakeNumeric(number, xf), xf);
    }

    private void ReadMulRk(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 6)
            return;

        int row = BinaryPrimitives.ReadUInt16LittleEndian(body) + 1;
        int firstColumn = BinaryPrimitives.ReadUInt16LittleEndian(body[2..]) + 1;
        int count = (body.Length - 6) / 6;
        for (int i = 0; i < count; i++)
        {
            ReadOnlySpan<byte> entry = body.Slice(4 + (i * 6), 6);
            int xf = BinaryPrimitives.ReadUInt16LittleEndian(entry);
            double number = BiffValues.DecodeRk(BinaryPrimitives.ReadUInt32LittleEndian(entry[2..]));
            SetCell(sink, new CellRef(row, firstColumn + i), MakeNumeric(number, xf), xf);
        }
    }

    private void ReadNumber(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 14)
            return;

        int xf = BinaryPrimitives.ReadUInt16LittleEndian(body[4..]);
        double number = BinaryPrimitives.ReadDoubleLittleEndian(body[6..]);
        SetCell(sink, ReadCellRef(body), MakeNumeric(number, xf), xf);
    }

    private void ReadBoolErr(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 8)
            return;

        int xf = BinaryPrimitives.ReadUInt16LittleEndian(body[4..]);
        CellValue value = body[7] != 0
            ? CellValue.Error(BiffValues.DecodeError(body[6]))
            : CellValue.Boolean(body[6] != 0);
        SetCell(sink, ReadCellRef(body), value, xf);
    }

    private void ReadLabelSst(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 10)
            return;

        int xf = BinaryPrimitives.ReadUInt16LittleEndian(body[4..]);
        int index = (int)BinaryPrimitives.ReadUInt32LittleEndian(body[6..]);
        CellRef cell = ReadCellRef(body);
        if (!cell.IsValid)
            return;

        CellValue textValue = MakeText(globals.StringAt(index), cell, sink, accountText: false);
        SetCell(sink, cell, textValue, xf);
        if (globals.RichStringAt(index) is { IsFormatted: true } rich &&
            textValue.GetText().Length == rich.Text.Length)
        {
            sink.Sheet.RichStringTable[cell] = new IO.RichStringMarkup(rich.Text, Streaming.RichTextMarkup.ToMarkup(rich));
        }
    }

    /// <summary>
    /// Wraps text as a value, cutting it to what a cell can hold. Excel itself enforces the
    /// limit, but files exist that exceed it, and refusing to load one over a single long cell
    /// would be the wrong trade.
    /// </summary>
    private CellValue MakeText(
        string text, CellRef cell, WorksheetContentSink sink, bool accountText = true)
    {
        if (accountText)
            loadBudget?.AddCellText(text);

        if (text.Length <= SheetLimits.MaxCellTextLength)
            return CellValue.Text(text);

        warn(new WorkbookWarning(
            "TextTooLong",
            $"A cell of '{sink.Sheet.Name}' holds {text.Length} characters, past the {SheetLimits.MaxCellTextLength} " +
            "a cell may have; the text was cut short.",
            cell));
        return CellValue.Text(text[..SheetLimits.MaxCellTextLength]);
    }

    private void ReadLabel(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 8)
            return;

        int xf = BinaryPrimitives.ReadUInt16LittleEndian(body[4..]);
        int cursor = 6;
        string text = globals.Version >= BiffVersion.Biff8
            ? BiffStrings.ReadUnicodeString(body, ref cursor, loadBudget)
            : BiffStrings.ReadByteString(body, ref cursor, globals.Encoding, lengthBytes: 2);
        CellRef cell = ReadCellRef(body);
        if (!cell.IsValid)
            return;

        CellValue textValue = MakeText(text, cell, sink);
        SetCell(sink, cell, textValue, xf);

        if (reader.RecordType == BiffRecordType.RString &&
            globals.Version >= BiffVersion.Biff8 &&
            cursor + 2 <= body.Length)
        {
            int runCount = BinaryPrimitives.ReadUInt16LittleEndian(body[cursor..]);
            cursor += 2;
            int available = Math.Min(runCount, (body.Length - cursor) / 4);
            if (available > 0)
            {
                var runs = new (int CharPos, int FontIndex)[available];
                for (int i = 0; i < available; i++)
                {
                    runs[i] = (
                        BinaryPrimitives.ReadUInt16LittleEndian(body[cursor..]),
                        BinaryPrimitives.ReadUInt16LittleEndian(body[(cursor + 2)..]));
                    cursor += 4;
                }

                if (globals.BuildRichText(text, runs) is { IsFormatted: true } rich &&
                    textValue.GetText().Length == rich.Text.Length)
                {
                    sink.Sheet.RichStringTable[cell] = new IO.RichStringMarkup(rich.Text, Streaming.RichTextMarkup.ToMarkup(rich));
                }
            }
        }
    }

    private void ReadFormula(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 22)
            return;

        // The text of the result and a shared formula come later and are put into the sheet by
        // address, so a cell the sheet does not have must not get that far.
        CellRef cell = ReadCellRef(body);
        _hasPendingString = false;
        if (!cell.IsValid)
            return;

        int xf = BinaryPrimitives.ReadUInt16LittleEndian(body[4..]);
        bool needsString = BiffValues.TryReadCachedValue(body[6..14], out CellValue value);

        // A formula's cached number is a date exactly as often as a literal one is, and the
        // format table is the only thing that says so here too.
        if (value.Kind == CellValueKind.Number)
            value = MakeNumeric(value.GetNumber(), xf);

        ReadOnlySpan<byte> formula = body[22..];
        int length = Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(body[20..]), formula.Length);
        ReadOnlySpan<byte> tokens = formula[..length];
        string? text = null;

        // A cell that only repeats a formula stated elsewhere points at the master with PtgExp;
        // the master may not have been read yet, so the link is resolved at the end.
        if (length >= 5 && tokens[0] == 0x01)
        {
            _members.Add((cell, new CellRef(
                BinaryPrimitives.ReadUInt16LittleEndian(tokens[1..]) + 1,
                BinaryPrimitives.ReadUInt16LittleEndian(tokens[3..]) + 1)));
        }
        else if (length > 0)
        {
            text = decoder.Decode(tokens, formula[length..], cell);
            if (text is null)
                WarnUndecoded(sink, cell);
            else
                loadBudget?.AddCellText(text);
        }

        SetCell(sink, cell, value, xf, text);
        if (needsString)
            MarkPendingString(cell);
    }

    private void WarnUndecoded(WorksheetContentSink sink, CellRef cell) => warn(new WorkbookWarning(
        "UndecodedFormula",
        $"A formula in '{sink.Sheet.Name}' uses a construct this library cannot render; its last value was kept instead.",
        cell));

    private void MarkPendingString(CellRef cell)
    {
        _pendingStringCell = cell;
        _hasPendingString = true;
    }

    private void ReadPendingString(WorksheetContentSink sink, ReadOnlySpan<byte> body, IReadOnlyList<int> pieces)
    {
        if (!_hasPendingString)
            return;

        int cursor = 0;
        string text = globals.Version >= BiffVersion.Biff8
            ? new BiffStrings.SplitStringCursor(body, pieces, offset: 0, loadBudget).ReadNext()
            : BiffStrings.ReadByteString(body, ref cursor, globals.Encoding, lengthBytes: 2);
        sink.Sheet.Values.Set(
            _pendingStringCell.Row, _pendingStringCell.Column, MakeText(text, _pendingStringCell, sink));
        _hasPendingString = false;
    }

    private void ReadSharedFormula(ReadOnlySpan<byte> body)
    {
        if (body.Length < 10)
            return;

        int length = Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(body[8..]), body.Length - 10);
        byte[] tokens = body.Slice(10, length).ToArray();
        if (_members.Count > 0)
            _sharedFormulas[_members[^1].Master] = tokens;

        // In case a file by another program points at the corner of the range regardless.
        _sharedFormulas.TryAdd(new CellRef(BinaryPrimitives.ReadUInt16LittleEndian(body) + 1, body[4] + 1), tokens);
    }

    private void ReadArrayFormula(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 14)
            return;

        var range = new RangeRef(
            new CellRef(BinaryPrimitives.ReadUInt16LittleEndian(body) + 1, body[4] + 1),
            new CellRef(BinaryPrimitives.ReadUInt16LittleEndian(body[2..]) + 1, body[5] + 1));
        ReadOnlySpan<byte> formula = body[14..];
        int length = Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(body[12..]), formula.Length);
        _arrayFormulas.Add(range.Start);

        string? text = decoder.Decode(formula[..length], formula[length..], range.Start);
        if (text is null)
        {
            WarnUndecoded(sink, range.Start);
            return;
        }

        loadBudget?.AddCellText(text);
        sink.OnFormulaGroup(new FormulaGroup(FormulaGroupKind.Array, range.Start, range, text), sharedIndex: null);
        sink.Sheet.Formulas.Set(range.Start.Row, range.Start.Column, text);
    }

    /// <summary>
    /// Resolves the cells that pointed at another. The relative references of a shared formula
    /// are distances, so each cell decodes it from where it stands. The cells of an array formula
    /// keep their values only: its text belongs to the first.
    /// </summary>
    private void FinishFormulas(WorksheetContentSink sink)
    {
        foreach ((CellRef cell, CellRef master) in _members)
        {
            if (_arrayFormulas.Contains(master))
                continue;

            string? text = _sharedFormulas.TryGetValue(master, out byte[]? tokens) ? decoder.Decode(tokens, [], cell) : null;
            if (text is null)
            {
                WarnUndecoded(sink, cell);
                continue;
            }

            loadBudget?.AddCellText(text);
            sink.Sheet.Formulas.Set(cell.Row, cell.Column, text);
        }
    }

    /// <summary>
    /// The size of the columns and rows that state none: a count of digits, the width that overrides
    /// it, and a height, which counts only where the sheet insists on it.
    /// </summary>
    private static void ReadDefaultSize(Worksheet sheet, ushort type, ReadOnlySpan<byte> body)
    {
        if (body.Length < 2)
            return;

        int value = BinaryPrimitives.ReadUInt16LittleEndian(body);
        switch (type)
        {
            case BiffRecordType.DefColWidth when value <= SheetLimits.MaxColumnWidth:
                sheet.BaseColumnWidth = value;
                break;
            case BiffRecordType.DxGCol when value <= SheetLimits.MaxColumnWidth * 256:
                sheet.DefaultColumnWidth = value / 256.0;
                break;
            case BiffRecordType.DefaultRowHeight when (value & 0x0001) != 0 && body.Length >= 4:
                sheet.DefaultRowHeight = Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(body[2..]) / 20.0, SheetLimits.MaxRowHeight);
                break;
        }
    }

    private void ReadColumnInfo(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 10)
            return;

        int first = BinaryPrimitives.ReadUInt16LittleEndian(body) + 1;
        int last = BinaryPrimitives.ReadUInt16LittleEndian(body[2..]) + 1;
        int width = BinaryPrimitives.ReadUInt16LittleEndian(body[4..]);
        int xf = BinaryPrimitives.ReadUInt16LittleEndian(body[6..]);
        ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(body[8..]);

        // A file may name every column up to the grid's edge just to set a default width; the
        // model stores those per column, so the run is clipped to what a sheet can hold.
        last = Math.Min(last, SheetLimits.MaxColumn);
        if (first > last)
            return;

        for (int column = first; column <= last; column++)
        {
            sink.OnColumn(new ColumnDefinition(
                Column: column,
                Width: width / 256.0,
                Hidden: (flags & 0x0001) != 0,
                OutlineLevel: (flags >> 8) & 0x07,
                Collapsed: (flags & 0x1000) != 0,
                RawStyleIndex: 0,
                BestFit: (flags & 0x0004) != 0));

            if (xf != 0 && xf != 15)
                sink.Sheet.ColumnTable[column] = sink.Sheet.ColumnTable[column] with { Style = globals.StyleOf(xf) };
        }
    }

    private void ReadMergeCells(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 2)
            return;

        int count = BinaryPrimitives.ReadUInt16LittleEndian(body);
        for (int i = 0; i < count && 2 + (i * 8) + 8 <= body.Length; i++)
        {
            ReadOnlySpan<byte> entry = body.Slice(2 + (i * 8), 8);
            var range = new RangeRef(
                new CellRef(
                    BinaryPrimitives.ReadUInt16LittleEndian(entry) + 1,
                    BinaryPrimitives.ReadUInt16LittleEndian(entry[4..]) + 1),
                new CellRef(
                    BinaryPrimitives.ReadUInt16LittleEndian(entry[2..]) + 1,
                    BinaryPrimitives.ReadUInt16LittleEndian(entry[6..]) + 1));
            sink.OnMerge(range);
        }
    }

    private void ReadWindow2(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 2)
            return;

        ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(body);
        if ((flags & 0x0002) == 0)
            sink.OnGridLinesHidden();
        _isFrozen = (flags & 0x0008) != 0;
    }

    private static void ReadZoom(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (body.Length < 4)
            return;

        int numerator = BinaryPrimitives.ReadUInt16LittleEndian(body);
        int denominator = BinaryPrimitives.ReadUInt16LittleEndian(body[2..]);
        if (denominator == 0)
            return;

        int percent = numerator * 100 / denominator;
        if (percent is >= 10 and <= 400)
            sink.OnZoomScale(percent);
    }

    /// <summary>
    /// The record of the window, which comes first, says what the numbers are: rows and columns that
    /// stay in place, or where a window is merely split, in twentieths of a point.
    /// </summary>
    private void ReadPane(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        if (_isFrozen && body.Length >= 4)
        {
            sink.OnFrozenPane(
                rows: BinaryPrimitives.ReadUInt16LittleEndian(body[2..]),
                columns: BinaryPrimitives.ReadUInt16LittleEndian(body));
        }
    }

    private static void ReadSheetExt(WorksheetContentSink sink, ReadOnlySpan<byte> body)
    {
        // The tab color sits at the end of the record, and only when the file bothered to set
        // one: a shorter record means the tab has the theme's default color.
        if (body.Length < 22)
            return;

        int colorIndex = (int)(BinaryPrimitives.ReadUInt32LittleEndian(body[16..]) & 0x7F);
        if (colorIndex is not (0 or 0x7F))
            sink.OnTabColor(ExcelColor.FromIndexed(colorIndex));
    }

    /// <summary>Reads the row and column that open every cell record.</summary>
    private static CellRef ReadCellRef(ReadOnlySpan<byte> body) => new(
        BinaryPrimitives.ReadUInt16LittleEndian(body) + 1,
        BinaryPrimitives.ReadUInt16LittleEndian(body[2..]) + 1);

    /// <summary>
    /// Wraps a number as the value its format says it is. A date in a spreadsheet is a number
    /// with a date format on it, and nothing else, so the format table is the only clue.
    /// </summary>
    private CellValue MakeNumeric(double number, int xfIndex) => globals.TemporalOf(xfIndex) switch
    {
        Styles.TemporalKind.Date => TemporalValue.AsDate(number, globals.DateSystem),
        Styles.TemporalKind.Duration => TemporalValue.AsDuration(number),
        _ => CellValue.Number(number),
    };

    private void SetCell(WorksheetContentSink sink, CellRef cell, in CellValue value, int xfIndex, string? formula = null)
    {
        if (cell.IsValid)
            sink.OnPooledCell(cell, value, globals.StyleOf(xfIndex), formula);
    }
}
