using System.Diagnostics;
using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas.Engine;

/// <summary>
/// Drives recalculation of a workbook: keeps the dependency graph, tracks which formulas went
/// stale and evaluates them in dependency order. One engine is attached per workbook and
/// survives between calls so repeated edits only recompute what they touched.
/// </summary>
internal sealed class CalculationEngine
{
    private readonly Workbook _workbook;
    private readonly ProgramCache _programs;
    private readonly EvalContext _context;
    private readonly Evaluator _evaluator = new();
    private readonly HashSet<int> _dirty = [];
    private readonly Dictionary<FormulaEntry, RangeRef> _blockedSpills = [];

    private DependencyIndex? _index;
    private int[] _order = [];
    private HashSet<int> _circular = [];

    /// <summary>
    /// The circular cells and every formula downstream of them. Excel does not calculate any
    /// of these in dependency order: it either leaves them alone or iterates them.
    /// </summary>
    private HashSet<int> _stalled = [];

    /// <summary>The stalled formulas in the order Excel iterates them.</summary>
    private int[] _iterationOrder = [];
    private bool _structureChanged = true;
    private bool _firstPass = true;
    private System.Globalization.CultureInfo? _calculatedCulture;

    public CalculationEngine(Workbook workbook)
    {
        _workbook = workbook;
        _programs = new ProgramCache(workbook);
        _context = new EvalContext(workbook, static (sheet, row, column) => sheet.Values.Get(row, column));
        workbook.CellChanged += OnCellChanged;
        workbook.VisibilityChanged += OnVisibilityChanged;
        workbook.StructureChanged += OnStructureChanged;
        workbook.Names.Changed += OnNamesChanged;
    }

    /// <summary>Materialized ranges retained between passes; inspected by tests and benchmarks.</summary>
    internal RangeCache Ranges => _context.Ranges;

    /// <summary>Number of distinct formula texts retained by all compiled-program caches.</summary>
    internal int ProgramCount => _programs.Count + _context.NestedProgramCount;

    /// <summary>Recalculates the workbook and reports what happened.</summary>
    public CalculationSummary Calculate(CalculateOptions options)
    {
        long start = Stopwatch.GetTimestamp();

        // Stays false unless the pass finishes, so a cancelled or failed one is not mistaken for
        // a complete result by CalculatedValue or by fullCalcOnLoad on save.
        _workbook.IsFullyCalculated = false;
        _context.BeginPass();
        _context.CancellationToken = options.CancellationToken;
        _context.OnWarning = options.OnWarning;
        _context.FormatCulture = options.FormatCulture ?? System.Globalization.CultureInfo.InvariantCulture;

        SharedFormulaExpander.Expand(_workbook, _programs, options.OnWarning);
        EnsureIndex();

        int calculated = 0;
        int errors = 0;
        // Ad-hoc evaluation changes the context, so remember the last successful workbook
        // pass separately. A mutable culture can change its separators in place.
        if (!ReferenceEquals(_calculatedCulture, _context.FormatCulture) || !_context.FormatCulture.IsReadOnly)
            _firstPass = true;

        // Everything a circular reference does not reach is calculated first, in dependency
        // order, so a cycle starts from inputs that are already final.
        bool settled = EvaluateInOrder(SelectTargetsInOrder(options.Force), options, ref calculated, ref errors);

        IterationSettings iteration = _workbook.Iteration;
        int rounds = 0;
        bool converged = true;
        if (_stalled.Count > 0)
        {
            if (iteration.Enabled)
            {
                _spilledCells.Clear();
                (rounds, converged) = Iterate(iteration, options.CancellationToken, ref calculated, ref errors);

                // An array that spilled inside the cycle may have moved under a formula the
                // cycle has no edge to; those readers go round once more, as after any spill.
                settled &= EvaluateInOrder(SpillReaders(), options, ref calculated, ref errors);
            }
            else
            {
                HoldStalled();
            }
        }

        // Only now has the work been done: until this point a retry must redo all of it.
        _firstPass = false;
        _calculatedCulture = _context.FormatCulture;
        _dirty.Clear();

        if (iteration.Enabled)
            ReportIteration(options.OnWarning, iteration, rounds, converged);
        else
            ReportCircular(options.OnWarning);

        if (!settled)
        {
            options.OnWarning?.Invoke(new WorkbookWarning(
                "SpillDidNotSettle",
                $"Dynamic arrays were still changing after {MaxSpillPasses} rounds; some formulas may hold outdated values."));
        }

        // An iterated workbook is as calculated as Excel ever makes it: another pass would
        // move the cycle on by another round, which a lazy read must not do behind the caller.
        _workbook.IsFullyCalculated = settled && (_stalled.Count == 0 || (iteration.Enabled && rounds > 0));

        return new CalculationSummary(calculated, errors, DescribeCircular(), Stopwatch.GetElapsedTime(start))
        {
            SkippedCells = iteration.Enabled && rounds > 0 ? 0 : _stalled.Count,
            Iterations = rounds,
            IterationConverged = converged,
        };
    }

    /// <summary>
    /// Evaluates formulas in dependency order, then again over the readers of whatever spilled.
    /// Returns whether the dynamic arrays settled.
    /// </summary>
    /// <remarks>
    /// A spill writes cells no edge of the graph predicted — the rectangle exists only once
    /// the formula has run — so anything reading those cells may have gone before them. The
    /// pass is repeated over just the readers of what changed. A round is only caused by a
    /// spill that changed in the round before, and the bound stops arrays that feed themselves.
    /// </remarks>
    private bool EvaluateInOrder(int[] targets, CalculateOptions options, ref int calculated, ref int errors)
    {
        for (int pass = 0; pass < MaxSpillPasses && targets.Length > 0; pass++)
        {
            _spilledCells.Clear();
            foreach (int entryIndex in targets)
            {
                options.CancellationToken.ThrowIfCancellationRequested();
                calculated++;
                if (Evaluate(_index!.Entries[entryIndex]).IsError)
                    errors++;
            }

            targets = SpillReaders();
        }

        return targets.Length == 0;
    }

    /// <summary>
    /// Repeats the circular formulas and everything downstream of them the way Excel does:
    /// one cell after another in sheet order, each reading whatever its neighbours hold at
    /// that moment, until no number moved by the configured change or the rounds run out.
    /// </summary>
    /// <remarks>
    /// Excel does not order this part by dependencies. It walks the sheets alphabetically and
    /// each sheet row by row, left to right — so a formula above the cell it reads sees that
    /// cell's value from the round before. The first round starts from the values already in
    /// the cells, which for a loaded file are the ones Excel cached: recalculating a settled
    /// workbook moves it by one round, as pressing F9 does. Only a result that is a number
    /// counts as change: text that keeps growing settles after a single round, and a cell
    /// turning into an error does not hold the others back. All of it as measured in Excel.
    /// </remarks>
    private (int Rounds, bool Converged) Iterate(
        IterationSettings iteration, CancellationToken cancellationToken, ref int calculated, ref int errors)
    {
        int rounds = 0;
        bool converged = false;
        while (rounds < iteration.MaxIterations && !converged)
        {
            double change = 0;
            foreach (int entryIndex in _iterationOrder)
            {
                cancellationToken.ThrowIfCancellationRequested();
                FormulaEntry entry = _index!.Entries[entryIndex];
                CellValue before = entry.Sheet.Values.Get(entry.Cell.Row, entry.Cell.Column);
                CellValue after = Evaluate(entry);

                // Only a numeric result is measured, against zero when the cell held anything
                // else before — text, an error, or nothing yet.
                if (after.TryGetNumber(out double current))
                {
                    before.TryGetNumber(out double previous);
                    change = Math.Max(change, Math.Abs(current - previous));
                }
            }

            rounds++;
            converged = change < iteration.MaxChange;
        }

        if (rounds == 0)
        {
            HoldStalled();
            return (0, false);
        }

        calculated += _iterationOrder.Length;
        foreach (int entryIndex in _iterationOrder)
        {
            FormulaEntry entry = _index!.Entries[entryIndex];
            if (entry.Sheet.Values.Get(entry.Cell.Row, entry.Cell.Column).IsError)
                errors++;
        }

        return (rounds, converged);
    }

    /// <summary>
    /// Leaves the circular formulas and their dependents as they are, which is what Excel does
    /// with iteration off: each keeps its last value. One that never had a value shows zero.
    /// </summary>
    private void HoldStalled()
    {
        foreach (int entryIndex in _stalled)
        {
            FormulaEntry entry = _index!.Entries[entryIndex];
            if (!entry.Sheet.Values.Get(entry.Cell.Row, entry.Cell.Column).IsBlank)
                continue;

            entry.Sheet.Cell(entry.Cell).SetComputedValue(CellValue.Number(0));
            _context.Ranges.Invalidate(entry.Sheet, entry.Cell.Row, entry.Cell.Column);
        }
    }

    /// <summary>Evaluates a formula outside any cell, as <c>Workbook.Evaluate</c> does.</summary>
    public CellValue EvaluateAdHoc(string formula, Worksheet sheet, CellRef cell)
    {
        FormulaProgram? program = _programs.GetOrParse(formula, out FormulaParseException? failure);
        if (program is null)
            throw failure!;

        BeginAdHocPass();
        _context.MoveTo(sheet, cell);
        FormulaValue value = Operators.ToShow(_evaluator.Evaluate(program, _context));
        return Operators.Dereference(Evaluator.FirstOf(value), _context);
    }

    /// <summary>
    /// Evaluates one stored formula as copied from <paramref name="source"/> to
    /// <paramref name="target"/>. The source text is the cache key, while relative references
    /// receive the copy offset only during execution.
    /// </summary>
    public CellValue EvaluateAdHocCopied(
        string formula, Worksheet sheet, CellRef source, CellRef target)
    {
        FormulaProgram? program = _programs.GetOrParse(formula, out FormulaParseException? failure);
        if (program is null)
            throw failure!;

        BeginAdHocPass();
        _context.MoveTo(sheet, target);
        FormulaValue value = Operators.ToShow(_evaluator.Evaluate(
            program,
            _context,
            rowDelta: target.Row - source.Row,
            columnDelta: target.Column - source.Column));
        return Operators.Dereference(Evaluator.FirstOf(value), _context);
    }

    /// <summary>
    /// Starts an independent one-formula calculation. A preceding workbook calculation may have
    /// carried cancellation, warning and authoring-culture options; public ad-hoc evaluation must
    /// not inherit that unrelated request's state.
    /// </summary>
    private void BeginAdHocPass()
    {
        _context.BeginPass();
        _context.CancellationToken = CancellationToken.None;
        _context.OnWarning = null;
        _context.FormatCulture = System.Globalization.CultureInfo.InvariantCulture;
    }

    /// <summary>How many rounds a pass may repeat over the readers of moved spills.</summary>
    private const int MaxSpillPasses = 32;


    /// <summary>The calculation order without the formulas a circular reference stalls.</summary>
    private int[] _acyclicOrder = [];

    /// <summary>The cells every spill of this pass wrote or vacated, for the follow-up round.</summary>
    private readonly List<(Worksheet Sheet, RangeRef Range)> _spilledCells = [];

    private CellValue Evaluate(FormulaEntry entry)
    {
        _blockedSpills.Remove(entry);
        FormulaReading reading = entry.Reading;
        _context.MoveTo(entry.Sheet, entry.Cell, reading, entry.ArrayRange);
        FormulaValue value = Operators.ToShow(_evaluator.Evaluate(entry.Program, _context));

        // A formula is a dynamic array when the file said so, or when it only means the same in
        // Excel if stored as one: it returned an array, or went on with several values in a place
        // where a plain formula takes one — or could have, had the data been different.
        bool dynamic = reading == FormulaReading.Dynamic &&
            (entry.Origin == FormulaOrigin.ImportedDynamicArray || value.IsArray ||
             _evaluator.WentOnWithSeveral || entry.Program.Readings.SpillsByDesign);

        // A formula that comes to a range shows the range, however it got there: written out,
        // named, or returned by INDEX, OFFSET or CHOOSE.
        bool showsSeveral = reading == FormulaReading.Dynamic || entry.ArrayRange is { CellCount: > 1 };
        if (showsSeveral && value.IsReference && value.AsReference is { IsSingleCell: false, Next: null } range)
        {
            value = RangeReader.ToArray(range, _context) is { } cells
                ? FormulaValue.Array(cells.CutFrom(range))
                : FormulaValue.Error(ExcelError.Spill);
        }

        if (entry.ArrayRange is { CellCount: > 1 } area)
            return Fill(entry, area, value);
        if (reading == FormulaReading.Dynamic && value.IsArray && value.AsArray is var array && (array.Count > 1 || array.IsCut))
            return Spill(entry, array);

        RichValue? rich = RichResult(value);
        CellValue result = OneValueOf(value, reading);

        // A formula never leaves a cell truly empty: pointing at a blank cell shows zero,
        // which is also what Excel caches in the file.
        if (result.IsBlank)
            result = CellValue.Number(0);

        SettleAnchor(entry, dynamic);
        entry.Sheet.Cell(entry.Cell).SetComputedValue(result);
        RememberRichValue(entry, rich, result);

        // Anything that already read a range covering this cell now holds a stale copy.
        _context.Ranges.Invalidate(entry.Sheet, entry.Cell.Row, entry.Cell.Column);
        return result;
    }

    /// <summary>
    /// What a formula shows that has only its own cell to show it in. An array formula shows the
    /// first of several values. A plain one has settled for one value long before it gets here,
    /// so where it still holds several there is none to show.
    /// </summary>
    private CellValue OneValueOf(in FormulaValue value, FormulaReading reading)
    {
        if (reading == FormulaReading.ArrayEntered)
            return Operators.Dereference(Evaluator.FirstOf(value), _context);

        return value.IsArray && value.AsArray.Count > 1
            ? CellValue.Error(ExcelError.Value)
            : Operators.Dereference(value, _context);
    }

    /// <summary>
    /// Fills the cells an array formula was entered over with Ctrl+Shift+Enter. The range is as
    /// large as it was made: a smaller array leaves <c>#N/A</c> in the rest of it, unless it is a
    /// single row, column or value, which is repeated, and a larger one is cut off.
    /// </summary>
    private CellValue Fill(FormulaEntry entry, RangeRef area, in FormulaValue value)
    {
        Worksheet sheet = entry.Sheet;
        ArrayValue array = value.IsArray ? value.AsArray : ArrayValue.Single(Operators.Dereference(value, _context));
        SettleAnchor(entry, dynamic: false);
        for (int row = 0; row < area.RowCount; row++)
        {
            for (int column = 0; column < area.ColumnCount; column++)
            {
                CellValue result = array.Count == 0 ? CellValue.Error(ExcelError.Value) : array.Broadcast(row, column);
                if (result.IsBlank)
                    result = CellValue.Number(0);

                sheet.Values.Set(area.Start.Row + row, area.Start.Column + column, result);
                _context.Ranges.Invalidate(sheet, area.Start.Row + row, area.Start.Column + column);
            }
        }

        CellValue first = sheet.Values.Get(area.Start.Row, area.Start.Column);
        RememberRichValue(entry, rich: null, first);
        return first;
    }

    /// <summary>
    /// Publishes an array over its rectangle: the anchor takes the first value, its neighbours
    /// take the rest, and the sheet records the rectangle. A cell in the way makes the whole
    /// formula <c>#SPILL!</c> rather than a partial fill — nothing of the array is shown, which
    /// is Excel's behaviour and the honest one, since a truncated array reads as the answer.
    /// </summary>
    /// <remarks>
    /// Whole columns fit nowhere but from the first row on. There they are shown as far as they
    /// are in use, without the million rows after that. So is whatever else runs on to the end
    /// of the sheet or close to it.
    /// </remarks>
    private CellValue Spill(FormulaEntry entry, ArrayValue array)
    {
        Worksheet sheet = entry.Sheet;
        CellRef anchor = entry.Cell;

        int lastRow = anchor.Row + array.FullRows - 1;
        int lastColumn = anchor.Column + array.FullColumns - 1;
        RangeRef? previous = sheet.SpillTable.TryGetValue(anchor, out RangeRef held) ? held : null;

        if (lastRow > SheetLimits.MaxRow || lastColumn > SheetLimits.MaxColumn ||
            IsBlocked(sheet, anchor, lastRow, lastColumn, previous))
        {
            // Obstructions are not formula inputs. Remember the attempted rectangle so an
            // edit inside it (or another spill shrinking) can wake the blocked formula up.
            if (lastRow <= SheetLimits.MaxRow && lastColumn <= SheetLimits.MaxColumn)
                _blockedSpills[entry] = new RangeRef(anchor, new CellRef(lastRow, lastColumn));

            // Still a dynamic array: the file has to say so, or Excel would read the formula
            // as one from before dynamic arrays and show a single cell of the range instead.
            SettleAnchor(entry, dynamic: true);
            CellValue error = CellValue.Error(ExcelError.Spill);
            sheet.Cell(anchor).SetComputedValue(error);
            RememberRichValue(entry, rich: null, error);
            _context.Ranges.Invalidate(sheet, anchor.Row, anchor.Column);
            return error;
        }

        int rows = ShownOf(array.Rows, array.FullRows, toTheEnd: lastRow == SheetLimits.MaxRow, most: 100_000);
        int columns = ShownOf(array.Columns, array.FullColumns, toTheEnd: lastColumn == SheetLimits.MaxColumn, most: 10_000);
        var target = new RangeRef(anchor, new CellRef(anchor.Row + rows - 1, anchor.Column + columns - 1));

        // Cells of the old rectangle that the new one no longer covers go back to blank.
        if (previous is { } old)
            VacateOutside(sheet, old, target);

        // No edge of the graph leads from the anchor to a reader of one of its spilled cells, so
        // new values in an unchanged rectangle need the follow-up round as much as a moved one.
        bool changed = previous != target;
        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                CellValue value = array.At(row, column);
                if (value.IsBlank)
                    value = CellValue.Number(0);

                changed |= sheet.Values.Get(anchor.Row + row, anchor.Column + column) != value;
                sheet.Values.Set(anchor.Row + row, anchor.Column + column, value);
                _context.Ranges.Invalidate(sheet, anchor.Row + row, anchor.Column + column);
            }
        }

        sheet.SpillTable[anchor] = target;
        sheet.DynamicAnchors.Remove(anchor);
        RememberRichValue(entry, rich: null, sheet.Values.Get(anchor.Row, anchor.Column));
        if (changed)
        {
            _spilledCells.Add((sheet, target));
            if (previous is { } vacated && vacated != target)
                _spilledCells.Add((sheet, vacated));
        }

        return sheet.Values.Get(anchor.Row, anchor.Column);
    }

    /// <summary>
    /// How many rows or columns of an array are written into the sheet: all of them, or just those
    /// before the last one held when that one stands for more than is worth writing.
    /// </summary>
    private static int ShownOf(int held, int all, bool toTheEnd, int most) =>
        all > held && (toTheEnd || all - held > most) ? Math.Max(held - 1, 1) : all;

    /// <summary>
    /// Records what a formula that occupies only its own cell is: a dynamic array with one
    /// value to show, or an ordinary formula. Any earlier spill is taken back first.
    /// </summary>
    private void SettleAnchor(FormulaEntry entry, bool dynamic)
    {
        RetractSpill(entry);
        if (dynamic)
            entry.Sheet.DynamicAnchors.Add(entry.Cell);
        else if (entry.Sheet.DynamicAnchors.Count > 0)
            entry.Sheet.DynamicAnchors.Remove(entry.Cell);
    }

    /// <summary>
    /// The rich value a result is, when it is one: a field that holds a data type or an image,
    /// or a plain reference to a cell that does — which shows the same thing in Excel.
    /// </summary>
    private RichValue? RichResult(in FormulaValue value)
    {
        if (value.Kind == FormulaValueKind.Scalar)
            return value.RichValue;

        if (_workbook.RichValues is { } store && value.Kind == FormulaValueKind.Reference &&
            value.AsReference is { IsSingleCell: true, Next: null } reference &&
            reference.Sheet.TryGetRichValue(new CellRef(reference.FirstRow, reference.FirstColumn), out int index))
        {
            return store.Get(index);
        }

        return null;
    }

    /// <summary>
    /// Keeps the cell's link to its rich value in step with what was just computed. A plain
    /// result lets go of a data type or an image the cell held before; an error keeps the
    /// record of its own kind, which carries the cause Excel shows for it.
    /// </summary>
    private void RememberRichValue(FormulaEntry entry, RichValue? rich, in CellValue result)
    {
        Dictionary<CellRef, Model.RichCell> table = entry.Sheet.RichValueTable;
        if (rich is not null && rich.Value == result)
        {
            table[entry.Cell] = new Model.RichCell(rich.Index, result);
            return;
        }

        if (table.Count == 0 || !table.TryGetValue(entry.Cell, out Model.RichCell held))
            return;

        if (held.Value != result || _workbook.RichValues?.TryGetError(held.Index, out _) != true)
            table.Remove(entry.Cell);
    }

    /// <summary>Whether anything stands where the array wants to land.</summary>
    private static bool IsBlocked(Worksheet sheet, CellRef anchor, int lastRow, int lastColumn, RangeRef? own)
    {
        CellRef lastUsed = sheet.UsedRange?.End ?? anchor;
        for (int row = anchor.Row; row <= Math.Min(lastRow, lastUsed.Row); row++)
        {
            for (int column = anchor.Column; column <= Math.Min(lastColumn, lastUsed.Column); column++)
            {
                var cell = new CellRef(row, column);
                if (cell == anchor)
                    continue;

                if (sheet.Formulas.Get(row, column) is not null)
                    return true;

                // A value is only in the way when it is somebody's: a cell this anchor spilled
                // into last time holds this formula's own output and may be written over.
                if (!sheet.Values.Get(row, column).IsBlank && (own is not { } held || !held.Contains(cell)))
                    return true;

                if (sheet.SpillAnchorCovering(cell) is { } owner && owner != anchor)
                    return true;
            }
        }

        // A merge anywhere in the rectangle blocks it whole, as it does in Excel.
        foreach (RangeRef merge in sheet.MergedRanges)
        {
            if (merge.Start.Row <= lastRow && merge.End.Row >= anchor.Row &&
                merge.Start.Column <= lastColumn && merge.End.Column >= anchor.Column)
                return true;
        }

        return false;
    }

    /// <summary>Takes back a formula's spill, blanking every cell of it except the anchor.</summary>
    private void RetractSpill(FormulaEntry entry)
    {
        if (!entry.Sheet.SpillTable.TryGetValue(entry.Cell, out RangeRef range))
            return;

        entry.Sheet.SpillTable.Remove(entry.Cell);
        VacateOutside(entry.Sheet, range, new RangeRef(entry.Cell, entry.Cell));
        _spilledCells.Add((entry.Sheet, range));
    }

    /// <summary>Blanks the cells of a rectangle that another rectangle does not cover.</summary>
    private void VacateOutside(Worksheet sheet, RangeRef old, RangeRef kept)
    {
        for (int row = old.Start.Row; row <= old.End.Row; row++)
        {
            for (int column = old.Start.Column; column <= old.End.Column; column++)
            {
                if (kept.Contains(new CellRef(row, column)))
                    continue;

                sheet.Values.Set(row, column, CellValue.Blank);
                _context.Ranges.Invalidate(sheet, row, column);
            }
        }
    }

    /// <summary>
    /// The formulas that read any cell a spill just wrote or vacated, in dependency order —
    /// the targets of the follow-up round.
    /// </summary>
    private int[] SpillReaders()
    {
        if (_spilledCells.Count == 0)
            return [];

        var readers = new HashSet<int>();
        foreach ((Worksheet sheet, RangeRef range) in _spilledCells)
        {
            CollectBlockedSpills(sheet, range, readers);
            for (int row = range.Start.Row; row <= range.End.Row; row++)
            {
                for (int column = range.Start.Column; column <= range.End.Column; column++)
                    _index!.CollectDependents(sheet, new CellRef(row, column), readers);
            }
        }

        if (readers.Count == 0)
            return [];

        _index!.ExpandTransitively(readers);
        return InOrder(readers);
    }

    /// <summary>
    /// The formulas to evaluate, in dependency order: everything on the first pass or when
    /// forced, otherwise the cells touched since last time, the volatile ones and whatever
    /// depends on them. The partial case never scans the whole workbook. Formulas stalled by
    /// a circular reference are never among them — those are iterated or left alone.
    /// </summary>
    private int[] SelectTargetsInOrder(bool force)
    {
        if (force || _firstPass)
            return _acyclicOrder;

        var targets = new HashSet<int>(_dirty);
        foreach (int entry in _index!.VolatileEntries)
            targets.Add(entry);
        if (targets.Count == 0)
            return [];

        _index.ExpandTransitively(targets);
        return InOrder(targets);
    }

    /// <summary>Sorts a set of formulas into dependency order, leaving out the stalled ones.</summary>
    private int[] InOrder(HashSet<int> entries)
    {
        if (_stalled.Count > 0)
            entries.ExceptWith(_stalled);
        if (entries.Count == 0)
            return [];

        int[] ordered = [.. entries];
        int[] positions = Array.ConvertAll(ordered, _index!.PositionOf);
        Array.Sort(positions, ordered);
        return ordered;
    }

    private void EnsureIndex()
    {
        if (_index is not null && !_structureChanged)
            return;

        _index = new DependencyIndex();
        _blockedSpills.Clear();
        _context.Ranges.Clear();
        foreach (Worksheet sheet in _workbook.Sheets)
        {
            RetractOrphanedSpills(sheet);
            AddSheetFormulas(sheet);
        }

        _index.Connect(_context);
        (_order, _circular) = CalculationOrder.Build(_index.Entries);
        _index.SetOrder(_order);
        PlanStalled();
        _structureChanged = false;
        _firstPass = true;
    }

    /// <summary>
    /// Splits the formulas into the ones a circular reference does not reach, kept in
    /// dependency order, and the rest, laid out in the order Excel iterates them.
    /// </summary>
    private void PlanStalled()
    {
        if (_circular.Count == 0)
        {
            _stalled = [];
            _iterationOrder = [];
            _acyclicOrder = _order;
            return;
        }

        _stalled = new HashSet<int>(_circular);
        _index!.ExpandTransitively(_stalled);
        _acyclicOrder = Array.FindAll(_order, entry => !_stalled.Contains(entry));

        _iterationOrder = [.. _stalled];
        IReadOnlyList<FormulaEntry> entries = _index.Entries;
        Array.Sort(_iterationOrder, (left, right) =>
        {
            FormulaEntry a = entries[left];
            FormulaEntry b = entries[right];
            if (!ReferenceEquals(a.Sheet, b.Sheet))
            {
                int byName = TextOrder.Compare(a.Sheet.Name, b.Sheet.Name);
                return byName != 0 ? byName : a.Sheet.Id.CompareTo(b.Sheet.Id);
            }

            int byRow = a.Cell.Row.CompareTo(b.Cell.Row);
            return byRow != 0 ? byRow : a.Cell.Column.CompareTo(b.Cell.Column);
        });
    }

    /// <summary>
    /// A spill belongs to the formula at its anchor. When that formula has been replaced by a
    /// value or cleared, nothing will ever recalculate the rectangle, so it is taken back here.
    /// </summary>
    private void RetractOrphanedSpills(Worksheet sheet)
    {
        if (sheet.SpillTable.Count == 0)
            return;

        foreach ((CellRef anchor, RangeRef range) in sheet.SpillTable.ToArray())
        {
            if (sheet.Formulas.Get(anchor.Row, anchor.Column) is not null)
                continue;

            sheet.SpillTable.Remove(anchor);
            VacateOutside(sheet, range, new RangeRef(anchor, anchor));
        }
    }

    private void AddSheetFormulas(Worksheet sheet)
    {
        foreach ((int row, int column, string? text) in sheet.Formulas.EnumerateOccupied())
        {
            if (text is null)
                continue;

            FormulaProgram? program = _programs.GetOrParse(text, out FormulaParseException? failure);
            var cell = new CellRef(row, column);
            if (program is null)
            {
                _context.OnWarning?.Invoke(new WorkbookWarning("BadFormula", failure!.Message, cell));
                sheet.Cell(cell).SetComputedValue(CellValue.Error(ExcelError.Name));
                continue;
            }

            _index!.AddFormula(
                sheet, cell, program, sheet.ArrayFormulas.TryGetValue(cell, out RangeRef range) ? range : null);
        }
    }

    private void OnCellChanged(Worksheet sheet, CellRef cell, bool structural)
    {
        // An edit through the model invalidates cached rectangles exactly like a computed
        // result does; a structural change drops the whole cache when the index is rebuilt.
        _context.Ranges.Invalidate(sheet, cell.Row, cell.Column);

        if (structural)
        {
            _structureChanged = true;
            return;
        }

        if (_index is null)
            return;

        _index.CollectDependents(sheet, cell, _dirty);
        CollectBlockedSpills(sheet, new RangeRef(cell), _dirty);
    }

    private void CollectBlockedSpills(Worksheet sheet, RangeRef changed, HashSet<int> targets)
    {
        foreach ((FormulaEntry entry, RangeRef blocked) in _blockedSpills)
        {
            if (entry.Sheet == sheet && blocked.Intersects(changed))
                targets.Add(_index!.IndexOf(sheet, entry.Cell.Row, entry.Cell.Column));
        }
    }

    /// <summary>
    /// Hiding a row writes no cell, so nothing lands in the dirty set through the usual path.
    /// Only SUBTOTAL and AGGREGATE can notice, and the index keeps a list of exactly those.
    /// </summary>
    private void OnVisibilityChanged(Worksheet sheet)
    {
        if (_index is null)
            return;

        foreach (int entry in _index.VisibilityDependentEntries)
            _dirty.Add(entry);
    }

    /// <summary>Sheet references are bound when a formula compiles, so the compiled forms go too.</summary>
    private void OnStructureChanged()
    {
        _programs.Clear();
        _context.ClearPrograms();
        _structureChanged = true;
    }

    private void OnNamesChanged()
    {
        _workbook.IsFullyCalculated = false;
        _structureChanged = true;
    }

    private void ReportCircular(Action<WorkbookWarning>? onWarning)
    {
        if (onWarning is null || _circular.Count == 0)
            return;

        foreach (int entryIndex in _circular)
        {
            FormulaEntry entry = _index!.Entries[entryIndex];
            onWarning(new WorkbookWarning(
                "CircularReference",
                $"'{entry.Sheet.Name}'!{entry.Cell} takes part in a circular reference and was not calculated; " +
                "it keeps its previous value.",
                entry.Cell));
        }

        int dependents = _stalled.Count - _circular.Count;
        if (dependents == 0)
            return;

        // One warning for all of them: a cycle at the top of a model can stall thousands.
        FormulaEntry first = _index!.Entries[Array.Find(_iterationOrder, entry => !_circular.Contains(entry))];
        onWarning(new WorkbookWarning(
            "CircularDependents",
            $"{dependents} formula(s) depend on a circular reference and were not calculated, starting with " +
            $"'{first.Sheet.Name}'!{first.Cell}; each keeps its previous value.",
            first.Cell));
    }

    private void ReportIteration(
        Action<WorkbookWarning>? onWarning, IterationSettings iteration, int rounds, bool converged)
    {
        if (onWarning is null || _stalled.Count == 0 || converged)
            return;

        onWarning(new WorkbookWarning(
            "IterationDidNotConverge",
            rounds == 0
                ? "Iterative calculation is enabled with no rounds allowed; circular formulas keep their previous values."
                : $"Iterative calculation stopped after {rounds} round(s) with numbers still changing by " +
                  $"{iteration.MaxChange.ToString(System.Globalization.CultureInfo.InvariantCulture)} or more."));
    }

    private IReadOnlyList<string> DescribeCircular()
    {
        if (_circular.Count == 0)
            return [];

        var names = new List<string>(_circular.Count);
        foreach (int entryIndex in _circular)
        {
            FormulaEntry entry = _index!.Entries[entryIndex];
            names.Add($"{entry.Sheet.Name}!{entry.Cell}");
        }

        names.Sort(StringComparer.Ordinal);
        return names;
    }
}
