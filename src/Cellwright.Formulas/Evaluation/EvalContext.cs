using Cellwright.Formulas.Parsing;
using Cellwright.Formulas.Patterns;

namespace Cellwright.Formulas;

/// <summary>
/// Everything a function needs to know about where it is running: the workbook, the cell that
/// owns the formula and the services for reading other cells.
/// </summary>
internal sealed class EvalContext
{
    private readonly Func<Worksheet, int, int, CellValue> _readCell;
    private readonly Dictionary<string, FormulaProgram?> _namePrograms = new(StringComparer.Ordinal);
    private readonly Dictionary<string, LinkedListNode<DynamicProgram>> _dynamicPrograms =
        new(StringComparer.Ordinal);
    private readonly LinkedList<DynamicProgram> _dynamicLru = [];
    private readonly Stack<Evaluator> _spareEvaluators = new();

    /// <summary>
    /// Maximum distinct formulas retained for dynamic text such as INDIRECT targets. A copied
    /// formula can generate one target per worksheet row, so this cache must be bounded.
    /// </summary>
    internal const int MaxDynamicPrograms = 1_024;

    public EvalContext(Workbook workbook, Func<Worksheet, int, int, CellValue> readCell)
    {
        Workbook = workbook;
        _readCell = readCell;
        Timestamp = DateTime.Now;
    }

    /// <summary>The workbook being calculated.</summary>
    public Workbook Workbook { get; }

    /// <summary>Sheet holding the formula under evaluation.</summary>
    public Worksheet Sheet { get; private set; } = null!;

    /// <summary>Cell holding the formula under evaluation.</summary>
    public CellRef Cell { get; private set; }

    /// <summary>How the formula under evaluation takes ranges and arrays.</summary>
    public FormulaReading Reading { get; private set; }

    /// <summary>
    /// The cells the formula is evaluated for at once: its own, or every cell of the range it was
    /// entered into with Ctrl+Shift+Enter.
    /// </summary>
    public RangeRef Area { get; private set; }

    /// <summary>Date system of the workbook.</summary>
    public ExcelDateSystem DateSystem => Workbook.DateSystem;

    /// <summary>
    /// The moment the calculation pass started. Frozen so that <c>NOW</c> is consistent across
    /// every formula in one pass, the way Excel behaves.
    /// </summary>
    public DateTime Timestamp { get; private set; }

    /// <summary>Cancellation for long recalculations.</summary>
    public CancellationToken CancellationToken { get; set; }

    /// <summary>Warnings raised while evaluating, e.g. clamped ranges.</summary>
    public Action<WorkbookWarning>? OnWarning { get; set; }

    /// <summary>
    /// Culture whose separators <c>TEXT</c> format strings are written in — the authoring
    /// locale of the file, invariant unless a calculation pass says otherwise.
    /// </summary>
    public System.Globalization.CultureInfo FormatCulture
    {
        get;
        set
        {
            field = value;
            _textOutputCulture = null;
        }
    } = System.Globalization.CultureInfo.InvariantCulture;

    private System.Globalization.CultureInfo? _textOutputCulture;

    /// <summary>
    /// The culture <c>TEXT</c> writes its result with: <see cref="FormatCulture"/>, adjusted to
    /// what Excel prints rather than what the platform's locale data says. Built once per pass.
    /// </summary>
    public System.Globalization.CultureInfo TextOutputCulture =>
        _textOutputCulture ??= Functions.TextOutput.For(FormatCulture);

    /// <summary>
    /// Ranges already read out of the worksheets during this session. Lives as long as the
    /// engine: entries survive between passes and are dropped the moment something is written
    /// inside them.
    /// </summary>
    public RangeCache Ranges { get; } = new();

    /// <summary>Regular expressions already read. They are the same whichever workbook they are for.</summary>
    public PatternCache Patterns { get; } = new();

    /// <summary>How deep defined-name resolution currently is; bounded to stop name cycles.</summary>
    public int NameDepth { get; set; }

    /// <summary>How deep <c>LAMBDA</c> invocation currently is; bounded to stop infinite recursion.</summary>
    public int LambdaDepth { get; set; }

    /// <summary>
    /// Compiles the formula of a defined name, reusing earlier results. This cache is naturally
    /// bounded by the workbook's finite names collection.
    /// </summary>
    internal FormulaProgram? GetNameProgram(string text)
    {
        if (!_namePrograms.TryGetValue(text, out FormulaProgram? program))
        {
            program = ParseProgram(text);
            _namePrograms[text] = program;
        }

        return program?.AtNameOrigin(Cell);
    }

    /// <summary>
    /// Compiles formula text produced dynamically by INDIRECT. Both successful and failed parses
    /// live in an exact LRU so a high-cardinality formula cannot retain a program per cell while
    /// the common repeated-target case still parses once.
    /// </summary>
    internal FormulaProgram? GetDynamicProgram(string text)
    {
        if (_dynamicPrograms.TryGetValue(text, out LinkedListNode<DynamicProgram>? cached))
        {
            _dynamicLru.Remove(cached);
            _dynamicLru.AddLast(cached);
            return cached.Value.Program;
        }

        var entry = new DynamicProgram(text, ParseProgram(text));
        LinkedListNode<DynamicProgram> node = _dynamicLru.AddLast(entry);
        _dynamicPrograms.Add(text, node);
        if (_dynamicPrograms.Count > MaxDynamicPrograms)
        {
            LinkedListNode<DynamicProgram> oldest = _dynamicLru.First!;
            _dynamicLru.RemoveFirst();
            _dynamicPrograms.Remove(oldest.Value.Text);
        }

        return entry.Program;
    }

    /// <summary>Forgets compiled nested programs, whose sheet bindings a structural change has outdated.</summary>
    internal void ClearPrograms()
    {
        _namePrograms.Clear();
        _dynamicPrograms.Clear();
        _dynamicLru.Clear();
    }

    /// <summary>Programs retained outside the engine's primary formula cache.</summary>
    internal int NestedProgramCount => _namePrograms.Count + _dynamicPrograms.Count;

    private FormulaProgram? ParseProgram(string text)
    {
        try
        {
            return FormulaParser.Parse(text, Workbook);
        }
        catch (FormulaParseException)
        {
            return null;
        }
    }

    private sealed record DynamicProgram(string Text, FormulaProgram? Program);

    /// <summary>
    /// Runs a program inside the formula currently being evaluated. Evaluators own a reusable
    /// stack, so they are pooled rather than allocated per nested call.
    /// </summary>
    internal FormulaValue EvaluateNested(FormulaProgram program)
    {
        Evaluator evaluator = _spareEvaluators.Count > 0 ? _spareEvaluators.Pop() : new Evaluator();
        try
        {
            return evaluator.EvaluateNested(program, this);
        }
        finally
        {
            _spareEvaluators.Push(evaluator);
        }
    }

    internal FormulaValue InvokeLambda(LambdaValue lambda, ReadOnlySpan<FormulaValue> args)
    {
        const int MaxLambdaDepth = 64;
        if (LambdaDepth >= MaxLambdaDepth)
            return FormulaValue.Error(ExcelError.Number);

        if (lambda.Closure is not { } closure)
        {
            return lambda.Takes(args.Length)
                ? Evaluator.Invoke(lambda.Function!, args.ToArray(), this)
                : FormulaValue.Error(ExcelError.Value);
        }

        int parameters = closure.Definition.Parameters.Length;
        if (args.Length > parameters || (args.Length == 0 && parameters > 0))
            return FormulaValue.Error(ExcelError.Value);

        LambdaDepth++;
        Evaluator evaluator = _spareEvaluators.Count > 0 ? _spareEvaluators.Pop() : new Evaluator();
        try
        {
            return evaluator.EvaluateLambda(closure, args, this);
        }
        finally
        {
            _spareEvaluators.Push(evaluator);
            LambdaDepth--;
        }
    }

    /// <summary>Points the context at the next formula to evaluate.</summary>
    /// <param name="sheet">The sheet the formula is on.</param>
    /// <param name="cell">Its cell.</param>
    /// <param name="reading">How it takes ranges and arrays.</param>
    /// <param name="area">The cells it fills, when it was entered into several at once.</param>
    public void MoveTo(
        Worksheet sheet, CellRef cell, FormulaReading reading = FormulaReading.Dynamic, RangeRef? area = null)
    {
        Sheet = sheet;
        Cell = cell;
        Reading = reading;
        Area = area ?? new RangeRef(cell, cell);
    }

    /// <summary>Restarts the frozen timestamp at the beginning of a calculation pass.</summary>
    public void BeginPass() => Timestamp = DateTime.Now;

    /// <summary>Reads a cell's current value.</summary>
    public CellValue ReadCell(Worksheet sheet, int row, int column) => _readCell(sheet, row, column);

    /// <summary>Reports a recoverable problem.</summary>
    public void Warn(string code, string message) => OnWarning?.Invoke(new WorkbookWarning(code, message, Cell));

    /// <summary>
    /// Turns a compiled reference into a concrete area. A 3-D span becomes a chain of areas, one
    /// per sheet between its endpoints in tab order.
    /// </summary>
    public ReferenceValue? Resolve(in FormulaRef reference)
    {
        Worksheet? sheet = reference.SheetId switch
        {
            FormulaRef.CurrentSheet => Sheet,
            FormulaRef.UnresolvedSheet => null,
            _ => Workbook.Sheets.FindById(reference.SheetId),
        };

        if (sheet is null)
            return null;

        // A1# names whatever the dynamic array at A1 spilled into. A cell that spilled
        // nothing has no rectangle to name, which reads as #REF! — Excel's answer too.
        if (reference.IsSpilled)
        {
            var anchor = new CellRef(reference.Start.Row, reference.Start.Column);
            return sheet.SpillTable.TryGetValue(anchor, out RangeRef spill)
                ? new ReferenceValue(sheet, spill.Start.Row, spill.Start.Column, spill.End.Row, spill.End.Column)
                : null;
        }

        if (reference.IsSheetSpan)
            return ResolveSpan(reference, sheet);

        return ResolveOnSheet(reference, sheet);
    }

    private static ReferenceValue? ResolveOnSheet(in FormulaRef reference, Worksheet sheet)
    {
        (int firstRow, int firstColumn) = Corner(reference.Start, start: true);
        (int lastRow, int lastColumn) = reference.IsRange
            ? Corner(reference.End, start: false)
            : (firstRow, firstColumn);

        if (!SheetLimits.IsValidRow(firstRow) || !SheetLimits.IsValidRow(lastRow) ||
            !SheetLimits.IsValidColumn(firstColumn) || !SheetLimits.IsValidColumn(lastColumn))
        {
            return null;
        }

        return new ReferenceValue(sheet, firstRow, firstColumn, lastRow, lastColumn);
    }

    /// <summary>
    /// The areas of a 3-D reference: every sheet from the first endpoint to the second in tab
    /// order, endpoints included, whichever way round they were written.
    /// </summary>
    private ReferenceValue? ResolveSpan(in FormulaRef reference, Worksheet firstSheet)
    {
        Worksheet? lastSheet = reference.SpanSheetId >= 0 ? Workbook.Sheets.FindById(reference.SpanSheetId) : null;
        if (lastSheet is null)
            return null;

        int firstIndex = TabIndex(firstSheet);
        int lastIndex = TabIndex(lastSheet);
        if (firstIndex < 0 || lastIndex < 0)
            return null;
        if (firstIndex > lastIndex)
            (firstIndex, lastIndex) = (lastIndex, firstIndex);

        ReferenceValue? head = null;
        ReferenceValue? tail = null;
        for (int index = firstIndex; index <= lastIndex; index++)
        {
            ReferenceValue? area = ResolveOnSheet(reference, Workbook.Sheets[index]);
            if (area is null)
                return null;

            if (tail is null)
                head = tail = area;
            else
                tail = ReferenceValue.Append(tail, area);
        }

        return head;
    }

    private int TabIndex(Worksheet sheet)
    {
        for (int i = 0; i < Workbook.Sheets.Count; i++)
        {
            if (ReferenceEquals(Workbook.Sheets[i], sheet))
                return i;
        }

        return -1;
    }

    /// <summary>
    /// Reads a reference into another workbook from the cached values its external link part
    /// carried. The cache is all there is: the engine never opens the other file, exactly like
    /// Excel with the source closed.
    /// </summary>
    /// <param name="reference">The reference to read.</param>
    /// <param name="intersecting">Whether only the cell in line with the formula's own is wanted.</param>
    public FormulaValue ResolveExternal(in FormulaRef reference, bool intersecting = false)
    {
        IReadOnlyList<ExternalBook> books = Workbook.ExternalBooks;
        if (reference.ExternalBook > books.Count || reference.SheetNameIndex < 0)
            return FormulaValue.Error(ExcelError.Reference);

        // The books list is empty when the file carried no cache (or none was loaded); the
        // reference is then unanswerable rather than broken.
        if (books.Count == 0)
            return FormulaValue.Error(ExcelError.Reference);

        ExternalBook book = books[reference.ExternalBook - 1];
        return ExternalReader.Read(book, reference, intersecting ? Cell : null);
    }

    /// <summary>
    /// Turns a structured reference into a concrete area. Unlike an A1 reference this happens
    /// against the table's current shape, so a table that gained rows moves the reference with
    /// it. What the table does not have, or a <c>[@…]</c> beside its data, yields nothing.
    /// </summary>
    public ReferenceValue? Resolve(in TableRef reference) =>
        reference.Locate(Workbook, Sheet, Cell) is var (sheet, range)
            ? new ReferenceValue(sheet, range.Start.Row, range.Start.Column, range.End.Row, range.End.Column)
            : null;

    /// <summary>What the bare name of a table stands for, its data, or nothing when there is no such table.</summary>
    public ReferenceValue? ResolveTable(string name) => Resolve(new TableRef(name, null, null, TableArea.None, name));

    private static (int Row, int Column) Corner(RefPart part, bool start) => part.Kind switch
    {
        RefPartKind.Cell => (part.Row, part.Column),
        RefPartKind.Column => (start ? 1 : SheetLimits.MaxRow, part.Column),
        RefPartKind.Row => (part.Row, start ? 1 : SheetLimits.MaxColumn),
        _ => (0, 0),
    };
}
