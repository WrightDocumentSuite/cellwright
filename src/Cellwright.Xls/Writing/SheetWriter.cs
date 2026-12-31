using System.Runtime.InteropServices;
using Cellwright.Formulas.Parsing;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Formulas;

namespace Cellwright.Xls.Writing;

/// <summary>
/// Writes one sheet's substream: the cell table and the records that describe the grid around
/// it.
/// </summary>
/// <remarks>
/// Cells are grouped into blocks of 32 rows with an index record after each, which is how Excel
/// finds a row without reading the whole sheet. The grouping is not optional — a reader that
/// trusts the index would go wrong without it — so the sheet's rows are gathered first and then
/// written block by block.
/// </remarks>
internal sealed class SheetWriter(XlsWriteContext context, Worksheet sheet, int sheetIndex)
{
    /// <summary>Rows per index block (MS-XLS 2.2.1).</summary>
    private const int RowsPerBlock = 32;

    private const int MaxRow = XlsGrid.Rows;

    private const int MaxColumn = XlsGrid.Columns;

    /// <summary>The height a row is given that states none, in points. Excel measures such a row itself.</summary>
    private const double DefaultRowHeight = 12.75;

    private readonly PtgEncoder _encoder = new(context);

    /// <summary>The cells every array formula fills, as far as the grid goes, by the cell that holds it.</summary>
    private readonly Dictionary<CellRef, RangeRef> _arrays = [];

    /// <summary>The array formulas over several cells that are written and reach the current row.</summary>
    private readonly List<RangeRef> _openArrays = [];

    /// <summary>The first and the last column in use of every row the file has.</summary>
    private readonly Dictionary<int, (int First, int Last)> _spans = [];

    private int _lastColumn;

    /// <summary>Writes the whole substream, in the order the format's grammar prescribes.</summary>
    public void Write(BiffWriter writer)
    {
        WriteBof(writer);
        WriteCalculationSettings(writer);

        List<int> rows = OccupiedRows();
        PrintSettingsWriter.WriteGlobals(writer, sheet);
        PrintSettingsWriter.WritePageSetup(writer, sheet.PageSetup);
        WriteProtection(writer);
        WriteColumns(writer);
        WriteDimensions(writer, rows);
        WriteCellTable(writer, rows);
        WriteNotes(writer);
        WriteWindow(writer);
        if (sheet.DefaultColumnWidth is double width)
            WriteUInt16Record(writer, BiffRecordType.DxGCol, Units(width));

        WriteMerges(writer);
        WriteConditionalFormats(writer);
        WriteHyperlinks(writer);
        WriteValidations(writer);

        writer.WriteRecord(BiffRecordType.Eof);
    }

    private static void WriteBof(BiffWriter writer)
    {
        Span<byte> body = stackalloc byte[16];
        body.Clear();
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(body, 0x0600);      // BIFF8.
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(body[2..], 0x0010); // Worksheet.
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(body[4..], 0x0DBB);
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(body[6..], 0x07CC);
        writer.WriteRecord(BiffRecordType.Bof, body);
    }

    /// <summary>
    /// Writes the calculation settings, the workbook's iterative-calculation setting among them.
    /// </summary>
    /// <remarks>
    /// They are workbook settings, but this format states them at the head of every sheet. Excel
    /// ignores the same records in the global substream — a file that says "iterate" only there
    /// opens with iteration off — and when sheets disagree it goes by the last one. Every sheet
    /// therefore says the same thing.
    /// </remarks>
    private void WriteCalculationSettings(BiffWriter writer)
    {
        IterationSettings iteration = context.Workbook.Iteration;
        WriteUInt16Record(writer, BiffRecordType.CalcMode, 1);       // Automatic.
        WriteUInt16Record(writer, BiffRecordType.CalcCount, iteration.MaxIterations);
        WriteUInt16Record(writer, BiffRecordType.CalcRefMode, 1);    // A1 references.
        WriteUInt16Record(writer, BiffRecordType.CalcIter, iteration.Enabled ? 1 : 0);

        int start = writer.BeginRecord(BiffRecordType.CalcDelta);
        writer.AppendDouble(iteration.MaxChange);
        writer.EndRecord(start);

        WriteUInt16Record(writer, BiffRecordType.CalcSaveRecalc, 1); // Recalculate before saving.
    }

    private static void WriteUInt16Record(BiffWriter writer, ushort type, int value)
    {
        int start = writer.BeginRecord(type);
        writer.AppendUInt16(value);
        writer.EndRecord(start);
    }

    /// <summary>
    /// Collects the rows that hold anything, clipping to the grid the old format has. A row past
    /// 65536 or a column past 256 simply cannot be written, and dropping it silently would be
    /// worse than saying so.
    /// </summary>
    private List<int> OccupiedRows()
    {
        bool clipped = false;

        foreach ((int row, int column, _) in sheet.Values.EnumerateOccupied())
        {
            if (row > MaxRow || column > MaxColumn)
            {
                clipped = true;
                continue;
            }

            Occupy(row, column, column);
        }

        foreach ((int row, int column, string? formula) in sheet.Formulas.EnumerateOccupied())
        {
            if (formula is null)
                continue;
            if (row > MaxRow || column > MaxColumn)
            {
                clipped = true;
                continue;
            }

            Occupy(row, column, column);
        }

        // Every cell of an array formula has a record of its own, also where the result is empty.
        foreach ((CellRef first, RangeRef range) in sheet.CollectArrayRanges() ?? [])
        {
            if (sheet.Formulas.Get(first.Row, first.Column) is null || XlsGrid.Clip(range) is not { } filled)
                continue;

            _arrays[first] = filled;
            for (int row = filled.Start.Row; row <= filled.End.Row; row++)
                Occupy(row, filled.Start.Column, filled.End.Column);
        }

        foreach ((int row, int column, int style) in sheet.StyleIndexes.EnumerateOccupied())
        {
            if (style == 0)
                continue;
            if (row > MaxRow || column > MaxColumn)
            {
                clipped = true;
                continue;
            }

            Occupy(row, column, column);
        }

        foreach (int row in sheet.RowTable.Keys)
        {
            if (row <= MaxRow)
                _spans.TryAdd(row, default);
        }

        if (clipped)
        {
            context.Warn(new WorkbookWarning(
                "GridTooLarge",
                $"'{sheet.Name}' has content beyond row {MaxRow} or column {MaxColumn}, which is as far as the " +
                ".xls grid goes; that content is not in the file."));
        }

        return [.. _spans.Keys.Order()];
    }

    private void Occupy(int row, int first, int last)
    {
        ref (int First, int Last) span = ref CollectionsMarshal.GetValueRefOrAddDefault(_spans, row, out bool isKnown);
        span = isKnown ? (Math.Min(span.First, first), Math.Max(span.Last, last)) : (first, last);
        _lastColumn = Math.Max(_lastColumn, last);
    }

    private void WriteDimensions(BiffWriter writer, List<int> rows)
    {
        int firstRow = rows.Count > 0 ? rows[0] : 1;
        int lastRow = rows.Count > 0 ? rows[^1] : 1;

        int start = writer.BeginRecord(BiffRecordType.Dimensions);
        writer.AppendUInt32((uint)(firstRow - 1));
        writer.AppendUInt32((uint)lastRow);       // Exclusive.
        writer.AppendUInt16(0);
        writer.AppendUInt16(_lastColumn);         // Exclusive.
        writer.AppendUInt16(0);                   // Reserved.
        writer.EndRecord(start);
    }

    private void WriteColumns(BiffWriter writer)
    {
        if (sheet.BaseColumnWidth is int digits)
            WriteUInt16Record(writer, BiffRecordType.DefColWidth, digits);

        if (sheet.ColumnTable.Count == 0)
            return;

        // Neighbouring columns with the same settings share one record, which is how a file
        // that styles a hundred columns stays a few dozen bytes rather than a few thousand.
        foreach (int[] run in ColumnRuns())
        {
            int first = run[0];
            int last = run[1];
            ColumnProperties properties = sheet.ColumnTable[first];

            int start = writer.BeginRecord(BiffRecordType.ColInfo);
            writer.AppendUInt16(first - 1);
            writer.AppendUInt16(Math.Min(last, MaxColumn) - 1);
            writer.AppendUInt16(Units(properties.Width ?? ColumnWidths.Default(sheet, ColumnWidths.UsualDigit)));
            writer.AppendUInt16(context.XfFor(properties.Style.Index));

            int flags = 0;
            if (properties.Hidden)
                flags |= 0x0001;
            if (properties.Width is not null)
                flags |= 0x0002;        // Without it Excel gives the column the default width of the sheet.
            if (properties.BestFit)
                flags |= 0x0004;
            flags |= (properties.OutlineLevel & 0x07) << 8;
            if (properties.Collapsed)
                flags |= 0x1000;
            writer.AppendUInt16(flags);
            writer.AppendUInt16(0);
            writer.EndRecord(start);
        }
    }

    /// <summary>A width in the 256ths of a digit this format counts in.</summary>
    private static int Units(double width) => (int)Math.Round(width * 256);

    /// <summary>Groups the styled columns into runs sharing identical settings.</summary>
    private IEnumerable<int[]> ColumnRuns()
    {
        List<int> columns = [.. sheet.ColumnTable.Keys.Where(static c => c <= MaxColumn).Order()];
        int index = 0;
        while (index < columns.Count)
        {
            int first = columns[index];
            ColumnProperties properties = sheet.ColumnTable[first];
            int last = first;
            while (index + 1 < columns.Count &&
                   columns[index + 1] == last + 1 &&
                   sheet.ColumnTable[columns[index + 1]] == properties)
            {
                last = columns[++index];
            }

            index++;
            yield return [first, last];
        }
    }

    /// <summary>
    /// Writes the cell table: the Row records of a block, then the cells of those rows, then
    /// the DBCell that indexes back to them.
    /// </summary>
    private void WriteCellTable(BiffWriter writer, List<int> rows)
    {
        for (int blockStart = 0; blockStart < rows.Count; blockStart += RowsPerBlock)
        {
            int blockEnd = Math.Min(blockStart + RowsPerBlock, rows.Count);
            int firstRowRecord = writer.Length;

            for (int i = blockStart; i < blockEnd; i++)
                WriteRowRecord(writer, rows[i]);

            var cellOffsets = new List<int>(blockEnd - blockStart);
            for (int i = blockStart; i < blockEnd; i++)
            {
                cellOffsets.Add(writer.Length);
                WriteRowCells(writer, rows[i]);
            }

            WriteDbCell(writer, firstRowRecord, cellOffsets);
        }
    }

    private void WriteRowRecord(BiffWriter writer, int row)
    {
        sheet.RowTable.TryGetValue(row, out RowProperties properties);

        // Excel goes by these columns when a formula runs down a whole one: were they wider than
        // the row is, it would look for a cell in every row there is.
        (int first, int last) = _spans[row];
        int start = writer.BeginRecord(BiffRecordType.Row);
        writer.AppendUInt16(row - 1);
        writer.AppendUInt16(Math.Max(first - 1, 0));
        writer.AppendUInt16(last);                                // Exclusive.

        // The high bit has Excel measure the row itself, unless the sheet insists on a height for all.
        writer.AppendUInt16((properties.Height ?? sheet.DefaultRowHeight) is { } height
            ? (int)Math.Round(height * 20)
            : (int)Math.Round(DefaultRowHeight * 20) | 0x8000);
        writer.AppendUInt32(0);                                   // Reserved.

        uint flags = 0x00000100;                                  // Always 1, per the spec.
        flags |= (uint)(properties.OutlineLevel & 0x07);
        if (properties.Collapsed)
            flags |= 0x00000010;
        if (properties.Hidden)
            flags |= 0x00000020;
        if (properties.Height is not null)
            flags |= 0x00000040;
        if (properties.ThickTop)
            flags |= 0x10000000;
        if (properties.ThickBottom)
            flags |= 0x20000000;

        int styleIndex = properties.Style.Index;
        if (styleIndex != 0)
        {
            flags |= 0x00000080;                                  // The row has a format of its own.
            flags |= (uint)(context.XfFor(styleIndex) & 0x0FFF) << 16;
        }

        writer.AppendUInt32(flags);
        writer.EndRecord(start);
    }

    private void WriteRowCells(BiffWriter writer, int row)
    {
        _openArrays.RemoveAll(range => range.End.Row < row);
        (int first, int last) = _spans[row];
        for (int column = Math.Max(first, 1); column <= last; column++)
        {
            CellValue value = sheet.Values.Get(row, column);
            string? formula = sheet.Formulas.Get(row, column);
            int styleIndex = sheet.StyleIndexes.Get(row, column);
            var cell = new CellRef(row, column);
            int xf = context.XfFor(styleIndex);
            if (formula is not null)
                WriteFormulaCell(writer, cell, xf, formula, value);
            else if (_openArrays.Count > 0 && _openArrays.FindIndex(range => range.Contains(cell)) is >= 0 and var array)
                WriteFormulaRecords(writer, cell, xf, value, PointerTo(_openArrays[array].Start));
            else if (!value.IsBlank || styleIndex != 0)
                WriteValueCell(writer, cell, xf, value);
        }
    }

    private void WriteValueCell(BiffWriter writer, CellRef cell, int xf, in CellValue value)
    {
        switch (value.Kind)
        {
            case CellValueKind.Blank:
                WriteCellHeader(writer, BiffRecordType.Blank, cell, xf, bodySize: 0);
                return;

            case CellValueKind.Text:
                WriteLabelSst(writer, cell, xf, value.GetText());
                return;

            case CellValueKind.Boolean:
            case CellValueKind.Error:
                {
                    int start = writer.BeginRecord(BiffRecordType.BoolErr);
                    AppendCellHeader(writer, cell, xf);
                    if (value.Kind == CellValueKind.Boolean)
                    {
                        writer.AppendByte(value.GetBoolean() ? (byte)1 : (byte)0);
                        writer.AppendByte(0);
                    }
                    else
                    {
                        writer.AppendByte(BiffValues.EncodeError(value.GetError()));
                        writer.AppendByte(1);
                    }

                    writer.EndRecord(start);
                    return;
                }

            default:
                WriteNumericCell(writer, cell, xf, value.ToSerialNumber(context.Workbook.DateSystem));
                return;
        }
    }

    /// <summary>
    /// Writes a number as RK when it fits in four bytes, and as a full double when it does not.
    /// Most numbers in a sheet fit, so this halves the size of a numeric column.
    /// </summary>
    private static void WriteNumericCell(BiffWriter writer, CellRef cell, int xf, double number)
    {
        if (BiffValues.TryEncodeRk(number, out uint rk))
        {
            int rkStart = writer.BeginRecord(BiffRecordType.Rk);
            AppendCellHeader(writer, cell, xf);
            writer.AppendUInt32(rk);
            writer.EndRecord(rkStart);
            return;
        }

        int start = writer.BeginRecord(BiffRecordType.Number);
        AppendCellHeader(writer, cell, xf);
        writer.AppendDouble(number);
        writer.EndRecord(start);
    }

    private void WriteLabelSst(BiffWriter writer, CellRef cell, int xf, string text)
    {
        bool wasTruncated = false;
        if (text.Length > SheetLimits.MaxCellTextLength)
        {
            context.Warn(new WorkbookWarning(
                "TextTooLong",
                $"A cell of '{sheet.Name}' holds {text.Length} characters; the .xls format allows " +
                $"{SheetLimits.MaxCellTextLength}, so the text was cut short.",
                cell));
            text = text[..SheetLimits.MaxCellTextLength];
            wasTruncated = true;
        }

        int sstIndex;
        if (!wasTruncated &&
            sheet.RichStringTable.TryGetValue(cell, out IO.RichStringMarkup stored) &&
            string.Equals(stored.Text, text, StringComparison.Ordinal))
        {
            RichText rich = Streaming.RichTextMarkup.Parse(stored.Markup);
            sstIndex = rich.IsFormatted
                ? context.InternRichString(rich, stored.Markup, context.StyleTable.FontOfXf(xf))
                : context.InternString(text);
        }
        else
        {
            sstIndex = context.InternString(text);
        }

        int start = writer.BeginRecord(BiffRecordType.LabelSst);
        AppendCellHeader(writer, cell, xf);
        writer.AppendUInt32((uint)sstIndex);
        writer.EndRecord(start);
    }

    private void WriteFormulaCell(BiffWriter writer, CellRef cell, int xf, string formula, in CellValue value)
    {
        RangeRef? array = _arrays.TryGetValue(cell, out RangeRef filled) ? filled : null;
        var place = new FormulaPlace(sheet, cell, array is null ? FormulaUse.Cell : FormulaUse.Array);
        if (_encoder.Encode(formula, place) is not { } encoded)
        {
            context.Warn(new WorkbookWarning(
                "UnwritableFormula",
                $"The formula in '{sheet.Name}' has no encoding in the .xls format; its last value was written instead.",
                cell));
            WriteValueCell(writer, cell, xf, value);
            return;
        }

        if (!encoded.IsArray)
        {
            WriteFormulaRecords(writer, cell, xf, value, encoded);
            return;
        }

        // One that has not been calculated yet does not say how far it spills.
        RangeRef range = array ?? new RangeRef(cell);
        WriteFormulaRecords(writer, cell, xf, value, PointerTo(cell), range, encoded);
        if (!range.IsSingleCell)
            _openArrays.Add(range);
    }

    /// <summary>What a cell of an array formula has in place of a formula: where the first cell is.</summary>
    private static EncodedFormula PointerTo(CellRef first)
    {
        (int row, int column) = (first.Row - 1, first.Column - 1);
        return new EncodedFormula([0x01, (byte)row, (byte)(row >> 8), (byte)column, (byte)(column >> 8)]);
    }

    /// <summary>
    /// Writes a formula with its last value and, behind the first cell of an array formula, the
    /// record with the text of it and the cells it fills.
    /// </summary>
    private void WriteFormulaRecords(
        BiffWriter writer, CellRef cell, int xf, in CellValue value, EncodedFormula formula,
        RangeRef array = default, EncodedFormula? arrayFormula = null)
    {
        using var body = new BiffWriter(64);
        AppendCellHeader(body, cell, xf);

        Span<byte> cached = stackalloc byte[8];
        BiffValues.WriteCachedValue(cached, value, context.Workbook.DateSystem);
        body.Append(cached);

        body.AppendUInt16(0x0002);              // Calculate on load.
        body.AppendUInt32(0);                   // Reserved.
        body.AppendUInt16(formula.Tokens.Length);
        writer.WriteFormulaRecord(BiffRecordType.Formula, body, formula);

        if (arrayFormula is not null)
        {
            using var arrayBody = new BiffWriter(64);
            arrayBody.AppendUInt16(array.Start.Row - 1);
            arrayBody.AppendUInt16(array.End.Row - 1);
            arrayBody.AppendByte((byte)(array.Start.Column - 1));
            arrayBody.AppendByte((byte)(array.End.Column - 1));
            arrayBody.AppendUInt16(0x0002);     // Calculate on load.
            arrayBody.AppendUInt32(0);          // Reserved.
            arrayBody.AppendUInt16(arrayFormula.Tokens.Length);
            writer.WriteFormulaRecord(BiffRecordType.Array, arrayBody, arrayFormula);
        }

        // A formula whose result is text carries the text in the record that follows it.
        if (value.Kind == CellValueKind.Text && value.GetText().Length > 0)
            WriteCachedText(writer, value.GetText());
    }

    /// <summary>
    /// Writes the text a formula came to. A long one goes on in further records, each of which
    /// says again whether its characters take one byte or two.
    /// </summary>
    private static void WriteCachedText(BiffWriter writer, string text)
    {
        int room = (BiffReader.MaxRecordSize - 3) / (BiffWriter.IsCompressible(text) ? 1 : 2);
        bool isWide = !BiffWriter.IsCompressible(text);
        for (int written = 0; written < text.Length; written += room)
        {
            int start = writer.BeginRecord(written == 0 ? BiffRecordType.String : BiffRecordType.Continue);
            if (written == 0)
                writer.AppendUInt16(text.Length);
            writer.AppendCharacters(text.Substring(written, Math.Min(room, text.Length - written)), isWide);
            writer.EndRecord(start);
        }
    }

    private static void WriteCellHeader(BiffWriter writer, ushort type, CellRef cell, int xf, int bodySize)
    {
        Span<byte> body = stackalloc byte[6 + bodySize];
        body.Clear();
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(body, (ushort)(cell.Row - 1));
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(body[2..], (ushort)(cell.Column - 1));
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(body[4..], (ushort)xf);
        writer.WriteRecord(type, body);
    }

    private static void AppendCellHeader(BiffWriter writer, CellRef cell, int xf)
    {
        writer.AppendUInt16(cell.Row - 1);
        writer.AppendUInt16(cell.Column - 1);
        writer.AppendUInt16(xf);
    }

    /// <summary>
    /// Writes the index that closes a block: how far back the first Row record is, then the
    /// distance from each row's cells to the next row's.
    /// </summary>
    private static void WriteDbCell(BiffWriter writer, int firstRowRecord, List<int> cellOffsets)
    {
        int start = writer.BeginRecord(BiffRecordType.DbCell);
        writer.AppendUInt32((uint)(writer.Length - 4 - firstRowRecord));
        for (int i = 0; i < cellOffsets.Count; i++)
        {
            int next = i + 1 < cellOffsets.Count ? cellOffsets[i + 1] : start - 4;
            writer.AppendUInt16(Math.Clamp(next - cellOffsets[i], 0, ushort.MaxValue));
        }

        writer.EndRecord(start);
    }

    private void WriteWindow(BiffWriter writer)
    {
        int flags = 0x02B0;                       // Defaults: headings, zeros, outline symbols.
        if (sheet.ShowGridLines)
            flags |= 0x0002;
        if (sheetIndex == 0)
            flags |= 0x0400 | 0x0200;             // Selected and active.
        if (sheet.FrozenRows > 0 || sheet.FrozenColumns > 0)
            flags |= 0x0008 | 0x0100;             // Frozen, and frozen without splitting.

        int start = writer.BeginRecord(BiffRecordType.Window2);
        writer.AppendUInt16(flags);
        writer.AppendUInt16(0);                   // Top row.
        writer.AppendUInt16(0);                   // Left column.
        writer.AppendUInt32(0x00000040);          // Automatic grid colour.
        writer.AppendUInt16(0);                   // Page break preview magnification.
        writer.AppendUInt16(0);                   // Normal view magnification.
        writer.AppendUInt32(0);                   // Reserved.
        writer.EndRecord(start);

        if (sheet.ZoomScale > 0 && sheet.ZoomScale != 100)
        {
            int sclStart = writer.BeginRecord(BiffRecordType.Scl);
            writer.AppendUInt16(sheet.ZoomScale);
            writer.AppendUInt16(100);
            writer.EndRecord(sclStart);
        }

        if (sheet.FrozenRows == 0 && sheet.FrozenColumns == 0)
            return;

        int paneStart = writer.BeginRecord(BiffRecordType.Pane);
        writer.AppendUInt16(sheet.FrozenColumns);
        writer.AppendUInt16(sheet.FrozenRows);
        writer.AppendUInt16(sheet.FrozenRows);
        writer.AppendUInt16(sheet.FrozenColumns);
        writer.AppendUInt16(2);                   // Active pane: bottom-right.
        writer.EndRecord(paneStart);
    }

    /// <summary>
    /// Writes the merged ranges. One record holds 1027 of them at most, so a heavily merged
    /// sheet needs several.
    /// </summary>
    private void WriteMerges(BiffWriter writer)
    {
        const int PerRecord = 1027;
        List<RangeRef> merges = [.. sheet.MergedRanges.Select(XlsGrid.Clip).OfType<RangeRef>()];
        for (int offset = 0; offset < merges.Count; offset += PerRecord)
        {
            int count = Math.Min(PerRecord, merges.Count - offset);
            int start = writer.BeginRecord(BiffRecordType.MergeCells);
            writer.AppendUInt16(count);
            for (int i = 0; i < count; i++)
            {
                RangeRef range = merges[offset + i];
                writer.AppendUInt16(range.Start.Row - 1);
                writer.AppendUInt16(range.End.Row - 1);
                writer.AppendUInt16(range.Start.Column - 1);
                writer.AppendUInt16(range.End.Column - 1);
            }

            writer.EndRecord(start);
        }
    }

    private void WriteHyperlinks(BiffWriter writer)
    {
        foreach (Hyperlink hyperlink in sheet.Hyperlinks)
            HyperlinkWriter.Write(writer, hyperlink);
    }

    private void WriteProtection(BiffWriter writer)
    {
        if (!sheet.Protection.IsEnabled)
            return;

        Span<byte> body = stackalloc byte[2];
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(body, 1);
        writer.WriteRecord(BiffRecordType.Protect, body);
    }

    /// <summary>Writes the sheet's conditional formatting rules.</summary>
    private void WriteConditionalFormats(BiffWriter writer) =>
        ConditionalFormatWriter.Write(writer, sheet, _encoder, context);

    private void WriteValidations(BiffWriter writer) =>
        DataValidationWriter.Write(writer, sheet, _encoder, context.Warn);

    /// <summary>
    /// Writes the sheet's drawing layer — notes and pictures — claiming a drawing for them the
    /// first time either appears.
    /// </summary>
    private void WriteNotes(BiffWriter writer)
    {
        if (sheet.Comments.Count == 0 && sheet.Pictures.Count == 0)
            return;

        int drawingId = context.NextDrawingId();
        int shapes = EscherDrawingWriter.Write(writer, sheet, drawingId, context);
        if (shapes > 0)
            context.RegisterDrawing(drawingId, shapes);
    }
}
