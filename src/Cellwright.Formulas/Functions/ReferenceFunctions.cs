using Cellwright.Model;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions that make, move or measure references. They need the geometry of their
/// arguments, so they take references untouched.
/// </summary>
internal static class ReferenceFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("INDEX", 2, 4, Index, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("CHOOSE", 2, FunctionDefinition.Unlimited, Choose, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("OFFSET", 3, 5, Offset, wantsRawReferences: true, acceptsErrors: true, isVolatile: true);
        builder.Add("INDIRECT", 1, 2, Indirect, isVolatile: true);
        builder.Add("TRIMRANGE", 1, 3, TrimRange, wantsRawReferences: true);
        foreach (RangeTrim trim in (ReadOnlySpan<RangeTrim>)[RangeTrim.Leading, RangeTrim.Trailing, RangeTrim.All])
            builder.Add(trim.ToFunction(), 1, 1, (c, a) => WithoutEdges(c, a[0], trim, trim), wantsRawReferences: true);
        builder.Add("ROW", 0, 1, (c, a) => Position(c, a, row: true), wantsRawReferences: true);
        builder.Add("COLUMN", 0, 1, (c, a) => Position(c, a, row: false), wantsRawReferences: true);
        builder.Add("ROWS", 1, 1, (_, a) => Size(a[0], rows: true), wantsRawReferences: true);
        builder.Add("COLUMNS", 1, 1, (_, a) => Size(a[0], rows: false), wantsRawReferences: true);
        builder.Add("AREAS", 1, 1, Areas, wantsRawReferences: true);
        builder.Add("SHEET", 0, 1, SheetNumber, wantsRawReferences: true);
        builder.Add("SHEETS", 0, 1, SheetCount, wantsRawReferences: true);
        builder.Add("ADDRESS", 2, 5, Address);
        builder.Add("HYPERLINK", 1, 2, Hyperlink, wantsRawReferences: true, acceptsErrors: true);
    }

    /// <summary>
    /// <c>SHEET([reference or name])</c>: the place of a sheet among all tabs, chart sheets and
    /// hidden ones included. Any value but an array is the name of one, a number as well.
    /// </summary>
    private static FormulaValue SheetNumber(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        int number = 0;
        if (args.Length == 0)
        {
            number = NumberOf(context.Sheet, context);
        }
        else if (args[0].IsReference)
        {
            number = NumberOf(args[0].AsReference.Sheet, context);
        }
        else if (args[0].Kind == FormulaValueKind.Scalar)
        {
            string wanted = Args.Text(context, args[0]);
            number = TabOrder.NumberOf(context.Workbook, (name, _) => string.Equals(name, wanted, StringComparison.OrdinalIgnoreCase));
        }

        return number > 0 ? FormulaValue.Number(number) : FormulaValue.Error(ExcelError.NotAvailable);
    }

    /// <summary><c>SHEETS([reference])</c>: how many tabs there are, or how many a reference like <c>Jan:Mar!A1</c> reaches over.</summary>
    private static FormulaValue SheetCount(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (args.Length == 0)
            return FormulaValue.Number(TabOrder.Of(context.Workbook).Count());
        if (!args[0].IsReference)
            return FormulaValue.Error(ExcelError.NotAvailable);

        ReferenceValue first = args[0].AsReference;
        ReferenceValue last = first;
        while (last.Next is { } next)
            last = next;
        return FormulaValue.Number(NumberOf(last.Sheet, context) - NumberOf(first.Sheet, context) + 1);
    }

    private static int NumberOf(Worksheet sheet, EvalContext context) =>
        TabOrder.NumberOf(context.Workbook, (_, candidate) => ReferenceEquals(candidate, sheet));

    /// <summary>
    /// <c>INDEX(source, row, [column], [area])</c>, answering as Excel was seen to answer on a
    /// survey of some hundred forms.
    /// </summary>
    /// <remarks>
    /// Over a range the result is a reference, not a value: that is what lets
    /// <c>A1:INDEX(A:A,n)</c> be a range, <c>SUMIF(INDEX(t,0,1),…)</c> take a column,
    /// <c>ROW(INDEX(…))</c> say where the cell is, and <c>SUM(INDEX(A:A,3))</c> skip text the
    /// way it does for any cell it is pointed at. Over an array it is the element.
    /// <para>
    /// A zero or omitted index means all of them: <c>INDEX(t,0,2)</c> is the second column. A
    /// single index is enough for a single row or column; for a rectangle it cannot say which
    /// cell is meant — Excel answers <c>#REF!</c> for a range and, for an array, takes it as
    /// the row.
    /// </para>
    /// </remarks>
    private static FormulaValue Index(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (args[0].IsError)
            return args[0];

        double column = 0;
        double number = 1;
        if (!Args.TryPosition(context, args[1], out double row, out CellValue error) ||
            (args.Length > 2 && !Args.TryPosition(context, args[2], out column, out error)) ||
            (args.Length > 3 && !Args.TryPosition(context, args[3], out number, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        if (row < 0 || column < 0 || number < 1)
            return FormulaValue.Error(ExcelError.Value);

        ReferenceValue? area = null;
        ArrayValue? table = null;
        if (args[0].IsReference)
        {
            area = args[0].AsReference;
            for (int i = 1; i < number && area is not null; i++)
                area = area.Next;
            area = area?.Alone;
        }
        else if (number == 1)
        {
            Operators.TryGetElements(args[0], context, out table);
        }

        if (area is null && table is null)
            return FormulaValue.Error(ExcelError.Reference);

        int rows = area?.FullRows ?? table!.FullRows;
        int columns = area?.FullColumns ?? table!.FullColumns;
        if (args.Length < 3)
        {
            // With a single index the lone axis of a one-row source is the column, not the row.
            if (rows == 1)
                (row, column) = (1, row);
            else if (columns == 1)
                column = 1;
            else if (area is not null)
                return FormulaValue.Error(ExcelError.Reference);
        }

        if (row > rows || column > columns)
            return FormulaValue.Error(ExcelError.Reference);
        if (args[0].IsScalar)
            return args[0];

        int down = (int)row - 1;
        int across = (int)column - 1;
        if (area is not null)
        {
            return FormulaValue.Reference((row, column) switch
            {
                (0, 0) => area,
                (0, _) => area.ColumnAt(across),
                (_, 0) => area.RowAt(down),
                _ => area.CellAt(down, across),
            });
        }

        if (row > 0 && column > 0)
        {
            // What a single index picks from a column is still an array, one of a single element.
            if (args.Length < 3 && rows > 1)
                return FormulaValue.Array(table!.Take(1, 1, (_, _) => (down, across), 1, 1));
            return table!.ElementAt(down, across);
        }

        return FormulaValue.Array((row, column) switch
        {
            (0, 0) => table!,
            (0, _) => table!.ColumnAt(across),
            _ => table!.RowAt(down),
        });
    }

    private static FormulaValue Choose(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double index, out CellValue error))
            return FormulaValue.Scalar(error);

        return index >= 1 && Math.Truncate(index) < args.Length
            ? args[(int)index]
            : FormulaValue.Error(ExcelError.Value);
    }

    /// <summary>
    /// <c>OFFSET(origin, rows, columns, [height], [width])</c>. A negative size reaches up or to
    /// the left of where the move ends, and a size left out is the origin's own.
    /// </summary>
    private static FormulaValue Offset(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!args[0].IsReference)
            return args[0].IsError ? args[0] : FormulaValue.Error(ExcelError.Value);

        ReferenceValue origin = args[0].AsReference;
        double height = origin.FullRows;
        double width = origin.FullColumns;
        if (!Args.TryNumber(context, args[1], out double down, out CellValue error) ||
            !Args.TryNumber(context, args[2], out double right, out error) ||
            (Args.IsGiven(args, 3) && !Args.TryNumber(context, args[3], out height, out error)) ||
            (Args.IsGiven(args, 4) && !Args.TryNumber(context, args[4], out width, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        if (!TryMove(origin.FirstRow, down, height, SheetLimits.MaxRow, out int top, out int bottom) ||
            !TryMove(origin.FirstColumn, right, width, SheetLimits.MaxColumn, out int left, out int last))
        {
            return FormulaValue.Error(ExcelError.Reference);
        }

        return FormulaValue.Reference(new ReferenceValue(origin.Sheet, top, left, bottom, last));
    }

    /// <summary>
    /// The first and last row or column after a move, unless they fall off the sheet. The numbers
    /// lose their fractions, but only after the size was found not to be zero: a height of 0.5
    /// is none, counted upwards from the row above the start, and so makes two rows.
    /// </summary>
    private static bool TryMove(int start, double offset, double size, int limit, out int first, out int last)
    {
        double one = start + Math.Truncate(offset);
        double other = one + Math.Truncate(size) + (size > 0 ? -1 : 1);
        first = last = 0;
        if (size == 0 || Math.Min(one, other) < 1 || Math.Max(one, other) > limit)
            return false;

        first = (int)Math.Min(one, other);
        last = (int)Math.Max(one, other);
        return true;
    }

    /// <summary>
    /// <c>TRIMRANGE(range, [rows], [columns])</c>: the range without the empty rows and columns at
    /// its edges. A one leaves out those at the top or the left, a two those at the other end, and
    /// a three, which is also what an argument left out means, those at both.
    /// </summary>
    private static FormulaValue TrimRange(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryGetTrim(context, args, 1, out RangeTrim rows, out CellValue error) ||
            !TryGetTrim(context, args, 2, out RangeTrim columns, out error))
        {
            return FormulaValue.Scalar(error);
        }

        return WithoutEdges(context, args[0], rows, columns);
    }

    private static bool TryGetTrim(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int place, out RangeTrim trim, out CellValue error)
    {
        trim = RangeTrim.All;
        error = CellValue.Blank;
        if (!Args.IsGiven(args, place))
            return true;
        if (!Args.TryNumber(context, args[place], out double number, out error))
            return false;
        if (number is not (0 or 1 or 2 or 3))
        {
            error = CellValue.Error(ExcelError.Value);
            return false;
        }

        trim = (RangeTrim)number;
        return true;
    }

    /// <summary>
    /// What is left of a range or an array once its empty edges are gone. Of a range that is a
    /// smaller range. When nothing is left there is no range either, and <c>SUM(A1:.A9)</c> over
    /// empty cells is <c>#REF!</c>.
    /// </summary>
    /// <remarks>
    /// Only a cell without anything in it is empty. One that shows nothing, because there is
    /// <c>=""</c> or a space in it, stays.
    /// </remarks>
    private static FormulaValue WithoutEdges(EvalContext context, in FormulaValue source, RangeTrim rows, RangeTrim columns)
    {
        if (source.IsScalar || (rows | columns) == RangeTrim.None)
            return source;

        if (source.IsReference)
        {
            ReferenceValue range = source.AsReference;
            var used = UsedPart.Of(
                range.RowCount, range.ColumnCount,
                (row, column) => context.ReadCell(range.Sheet, range.FirstRow + row, range.FirstColumn + column).IsBlank);
            if (used.IsNothing)
                return FormulaValue.Error(ExcelError.Reference);

            (int firstRow, int rowCount) = used.Rows.Trim(rows, range.RowCount, range.FullRows);
            (int firstColumn, int columnCount) = used.Columns.Trim(columns, range.ColumnCount, range.FullColumns);
            return FormulaValue.Reference(range.Part(firstRow, firstColumn, rowCount, columnCount));
        }

        if (!Operators.TryGetElements(source, context, out ArrayValue array))
            return FormulaValue.Error(ExcelError.Value);

        var held = UsedPart.Of(array.Rows, array.Columns, (row, column) => array[row, column].IsBlank);
        if (held.IsNothing)
            return FormulaValue.Error(ExcelError.Calc);

        (int top, int height) = held.Rows.Trim(rows, array.Rows, array.FullRows);
        (int left, int width) = held.Columns.Trim(columns, array.Columns, array.FullColumns);
        return FormulaValue.Array(array.Take(
            Math.Min(height, array.Rows - top), Math.Min(width, array.Columns - left),
            (row, column) => (top + row, left + column), height, width));
    }

    /// <summary>The first and the last row or column that is not empty.</summary>
    private readonly record struct UsedLines(int First, int Last)
    {
        /// <summary>What is left after trimming: where it begins and how many there are.</summary>
        /// <param name="trim">The edges to leave out.</param>
        /// <param name="held">How many rows or columns were looked at.</param>
        /// <param name="all">How many there are with those the last one stands for.</param>
        public (int First, int Count) Trim(RangeTrim trim, int held, int all)
        {
            int first = trim.HasFlag(RangeTrim.Leading) ? First : 0;
            int end = trim.HasFlag(RangeTrim.Trailing) && Last < held - 1 ? Last + 1 : all;
            return (first, end - first);
        }
    }

    /// <summary>The smallest rectangle that holds every cell with something in it.</summary>
    private readonly record struct UsedPart(UsedLines Rows, UsedLines Columns)
    {
        public bool IsNothing => Rows.Last < 0;

        /// <summary>
        /// Looks at no more cells than it takes: rows from either end until one is in use, and in
        /// those between them only the columns that were empty so far.
        /// </summary>
        public static UsedPart Of(int rows, int columns, Func<int, int, bool> isBlank)
        {
            int top = 0;
            while (top < rows && IsBlankRow(top))
                top++;
            if (top == rows)
                return new UsedPart(new UsedLines(0, -1), default);

            int bottom = rows - 1;
            while (IsBlankRow(bottom))
                bottom--;

            int left = columns;
            int right = -1;
            for (int row = top; row <= bottom && (left > 0 || right < columns - 1); row++)
            {
                for (int column = 0; column < left; column++)
                {
                    if (!isBlank(row, column))
                        left = column;
                }

                for (int column = columns - 1; column > right; column--)
                {
                    if (!isBlank(row, column))
                        right = column;
                }
            }

            return new UsedPart(new UsedLines(top, bottom), new UsedLines(left, right));

            bool IsBlankRow(int row)
            {
                for (int column = 0; column < columns; column++)
                {
                    if (!isBlank(row, column))
                        return false;
                }

                return true;
            }
        }
    }

    private static FormulaValue Indirect(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]);
        bool isA1 = true;
        if (args.Length > 1 && !Args.TryBoolean(context, args[1], out isA1, out CellValue error))
            return FormulaValue.Scalar(error);

        // A reference longer than this is refused before it is parsed (MS-OI29500 2.1.974).
        // No real reference approaches the limit, and it caps what a hostile formula can ask
        // the parser to chew on.
        const int LongestReference = 255;
        if (text.Length > LongestReference)
            return FormulaValue.Error(ExcelError.Value);

        return ReferenceText.Read(context, text, isA1) is { } reference
            ? FormulaValue.Reference(reference)
            : FormulaValue.Error(ExcelError.Reference);
    }

    /// <summary>
    /// <c>ROW</c> and <c>COLUMN</c>: where the formula is, or a number for every row or column of
    /// a range. That is what counts from one to five in <c>SUM(LARGE(A1:A99,ROW(1:5)))</c>. A
    /// formula entered into several cells at once is in all of their rows and columns.
    /// </summary>
    private static FormulaValue Position(EvalContext context, ReadOnlySpan<FormulaValue> args, bool row)
    {
        if (args.Length == 0 || args[0].IsBlank)
        {
            return row
                ? Numbers(context.Area.Start.Row, context.Area.RowCount, down: true, context.Area.RowCount)
                : Numbers(context.Area.Start.Column, context.Area.ColumnCount, down: false, context.Area.ColumnCount);
        }

        if (!args[0].IsReference)
            return FormulaValue.Error(ExcelError.Value);

        ReferenceValue range = args[0].AsReference;
        return row
            ? Numbers(range.FirstRow, range.RowCount, down: true, range.FullRows)
            : Numbers(range.FirstColumn, range.ColumnCount, down: false, range.FullColumns);
    }

    /// <summary>Consecutive numbers in a column or a row, or the one number there is.</summary>
    private static FormulaValue Numbers(int first, int count, bool down, int fullCount)
    {
        if (fullCount == 1)
            return FormulaValue.Number(first);

        var values = new CellValue[count];
        for (int i = 0; i < count; i++)
            values[i] = CellValue.Number(first + i);

        return FormulaValue.Array(new ArrayValue(down ? count : 1, down ? 1 : count, values)
        {
            FullRows = down ? fullCount : 1,
            FullColumns = down ? 1 : fullCount,
            CountsOn = fullCount > count,
        });
    }

    /// <summary><c>ROWS</c> and <c>COLUMNS</c>: how large a range is, whatever is in it.</summary>
    private static FormulaValue Size(in FormulaValue value, bool rows)
    {
        if (value.IsReference)
            return FormulaValue.Number(rows ? value.AsReference.FullRows : value.AsReference.FullColumns);
        if (value.IsArray)
            return FormulaValue.Number(rows ? value.AsArray.FullRows : value.AsArray.FullColumns);

        return FormulaValue.Number(1);
    }

    /// <summary>How many rectangles the reference names (§18.17.7.10).</summary>
    private static FormulaValue Areas(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (args[0].Kind != FormulaValueKind.Reference)
            return FormulaValue.Error(ExcelError.Value);

        int count = 0;
        for (ReferenceValue? area = args[0].AsReference; area is not null; area = area.Next)
            count++;
        return FormulaValue.Number(count);
    }

    /// <summary>
    /// <c>HYPERLINK(location, [friendly])</c>. To a calculation this is only what the cell
    /// shows: the jump belongs to whatever opens the file, and Excel keeps no record of the
    /// link in the sheet either — the formula is the link.
    /// </summary>
    /// <remarks>
    /// A location shown for want of anything else is text whatever it was. What is shown instead
    /// of it is a value and never a reference, an empty one being a zero, or a range as a whole.
    /// </remarks>
    private static FormulaValue Hyperlink(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        CellValue location = Operators.Dereference(args[0], context);
        if (location.IsError)
            return FormulaValue.Scalar(location);
        if (args.Length < 2)
            return FormulaValue.Text(Coercion.ToText(location, context.DateSystem));

        if (args[1].IsScalar || args[1] is { IsReference: true, AsReference.IsSingleCell: true })
        {
            CellValue shown = Operators.Dereference(args[1], context);
            return FormulaValue.Scalar(shown.IsBlank ? CellValue.Number(0) : shown);
        }

        return Operators.TryGetElements(args[1], context, out ArrayValue friendly)
            ? FormulaValue.Array(friendly)
            : FormulaValue.Scalar(friendly.Values[0]);
    }

    private static FormulaValue Address(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double kind = 1;
        if (!Args.TryPosition(context, args[0], out double row, out CellValue error) ||
            !Args.TryPosition(context, args[1], out double column, out error) ||
            (Args.IsGiven(args, 2) && !Args.TryPosition(context, args[2], out kind, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        if (kind is < 1 or > 4)
            return FormulaValue.Error(ExcelError.Value);

        bool a1 = true;
        if (Args.IsGiven(args, 3) && !Args.TryBoolean(context, args[3], out a1, out error))
            return FormulaValue.Scalar(error);
        bool fixedRow = kind is 1 or 2;
        bool fixedColumn = kind is 1 or 3;
        if (!ValidCoordinate(row, a1 || fixedRow, SheetLimits.MaxRow) ||
            !ValidCoordinate(column, a1 || fixedColumn, SheetLimits.MaxColumn))
            return FormulaValue.Error(ExcelError.Value);

        string address = a1
            ? $"{(fixedColumn ? "$" : "")}{ColumnName.Format((int)column)}{(fixedRow ? "$" : "")}{(int)row}"
            : $"R{Component((int)row, fixedRow)}C{Component((int)column, fixedColumn)}";
        if (Args.IsGiven(args, 4))
        {
            string sheet = Args.Text(context, args[4]);
            if (sheet.Length > 0 && NeedsAddressQuotes(sheet))
                sheet = $"'{sheet.Replace("'", "''", StringComparison.Ordinal)}'";
            address = $"{sheet}!{address}";
        }

        return FormulaValue.Text(address);

        static bool ValidCoordinate(double n, bool positive, int limit) =>
            positive ? n >= 1 && n <= limit : n > -limit && n < limit;

        static string Component(int n, bool absolute) =>
            absolute ? n.ToString(System.Globalization.CultureInfo.InvariantCulture) : n == 0 ? "" : $"[{n}]";
    }

    /// <summary>
    /// Whether <c>ADDRESS</c> puts a sheet name in apostrophes. It asks for fewer of them than the
    /// formulas written to a file, which <see cref="FormulaText.QuoteSheetName"/> does.
    /// </summary>
    internal static bool NeedsAddressQuotes(string sheet)
    {
        bool external = sheet.StartsWith('[') && sheet.Contains(']');
        foreach (char c in sheet)
        {
            if (!char.IsLetterOrDigit(c) && !char.IsSurrogate(c) && c is not ('_' or '.' or '\\' or '?') &&
                !(external && c is '[' or ']'))
            {
                return true;
            }
        }

        if (external)
            return sheet.IndexOf(']', StringComparison.Ordinal) is var end && end + 1 < sheet.Length && char.IsAsciiDigit(sheet[end + 1]);
        return sheet[0] is '.' or '?' || char.IsAsciiDigit(sheet[0]) || CellRef.TryParse(sheet, null, out _) ||
            BeginsLikeRowAndColumn(sheet) || bool.TryParse(sheet, out _);
    }

    /// <summary>
    /// Whether a name is a row or a column in the other notation, <c>R</c>, <c>C</c> or <c>RC</c>,
    /// or begins as one with a number, <c>R1C1x</c>.
    /// </summary>
    private static bool BeginsLikeRowAndColumn(ReadOnlySpan<char> name)
    {
        bool hasNumber = false;
        int read = 0;
        if (name[0] is 'R' or 'r' && !TryReadPart(name, SheetLimits.MaxRow, ref read, ref hasNumber))
            return false;
        if (read < name.Length && name[read] is 'C' or 'c' && !TryReadPart(name, SheetLimits.MaxColumn, ref read, ref hasNumber))
            return hasNumber;
        return read > 0 && (read == name.Length || hasNumber);

        static bool TryReadPart(ReadOnlySpan<char> name, int limit, ref int read, ref bool hasNumber)
        {
            int end = read + 1;
            while (end < name.Length && char.IsAsciiDigit(name[end]))
                end++;

            ReadOnlySpan<char> digits = name[(read + 1)..end];
            if (!digits.IsEmpty && !(digits.Length < 8 && int.Parse(digits, System.Globalization.CultureInfo.InvariantCulture) is var number && number >= 1 && number <= limit))
                return false;

            read = end;
            hasNumber = !digits.IsEmpty;
            return true;
        }
    }
}
