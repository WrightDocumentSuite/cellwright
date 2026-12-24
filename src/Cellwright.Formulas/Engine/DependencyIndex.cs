using Cellwright.Formulas.Functions;
using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas.Engine;

/// <summary>Identity of a cell across the workbook.</summary>
internal readonly record struct CellKey(int SheetId, int Row, int Column);

/// <summary>One formula cell tracked by the engine.</summary>
/// <param name="sheet">Sheet the formula is on.</param>
/// <param name="cell">Its cell, the first one for an array formula.</param>
/// <param name="program">The compiled formula.</param>
/// <param name="arrayRange">The cells an array formula was entered over with Ctrl+Shift+Enter, if it is one.</param>
internal sealed class FormulaEntry(Worksheet sheet, CellRef cell, FormulaProgram program, RangeRef? arrayRange)
{
    public Worksheet Sheet { get; } = sheet;

    public CellRef Cell { get; } = cell;

    public FormulaProgram Program { get; } = program;

    public RangeRef? ArrayRange { get; } = arrayRange;

    public FormulaOrigin Origin { get; } = sheet.GetFormulaOrigin(cell);

    /// <summary>How the formula takes ranges.</summary>
    public FormulaReading Reading =>
        ArrayRange is not null ? FormulaReading.ArrayEntered : FormulaReadings.ReadingOf(Program, Origin);

    /// <summary>Indexes of the formula cells this one reads.</summary>
    public List<int> Precedents { get; } = [];
}

/// <summary>
/// The dependency graph of a workbook's formulas. Built in one pass after loading, because
/// walking every formula once is far cheaper than maintaining the graph cell by cell while a
/// file is being read.
/// </summary>
internal sealed class DependencyIndex
{
    private readonly List<FormulaEntry> _entries = [];
    private readonly Dictionary<CellKey, int> _byCell = [];
    private readonly Dictionary<int, Dictionary<int, List<int>>> _rowsByColumn = [];
    private readonly Dictionary<CellKey, List<int>> _pointDependents = [];
    private readonly RangeSubscriptionIndex.Builder _subscriptions = new();
    private readonly List<int> _volatile = [];
    private readonly List<int> _visibilityDependent = [];
    private RangeSubscriptionIndex? _rangeDependents;
    private List<int>?[] _dependents = [];
    private int[] _positions = [];

    /// <summary>
    /// Functions that look at where a reference points rather than at what it holds. A formula
    /// using one can name its own cell without being circular: <c>ROW(A1)</c> in A1 is ordinary,
    /// and so is <c>INDEX(A:A,ROW()-1)</c> at the bottom of a column.
    /// </summary>
    private static readonly HashSet<string> AddressOnlyFunctions = new(StringComparer.Ordinal)
    {
        "ROW", "COLUMN", "ROWS", "COLUMNS", "AREAS", "ISREF", "ISFORMULA", "FORMULATEXT",
        "INDEX", "OFFSET", "CELL", "SHEET", "SHEETS",
    };

    /// <summary>Every formula cell, in discovery order.</summary>
    public IReadOnlyList<FormulaEntry> Entries => _entries;

    /// <summary>Adds a formula before the graph is wired up.</summary>
    public void AddFormula(Worksheet sheet, CellRef cell, FormulaProgram program, RangeRef? arrayRange)
    {
        if (!TryAddCell(sheet, cell))
            return;

        _entries.Add(new FormulaEntry(sheet, cell, program, arrayRange));
        if (arrayRange is not { } range || range.Start == range.End)
            return;

        // The formula computes every cell of its range, so whoever reads one of them waits for it.
        // The entry is already in place, and the cells that follow all lead to it.
        for (int row = range.Start.Row; row <= range.End.Row; row++)
        {
            for (int column = range.Start.Column; column <= range.End.Column; column++)
                TryAddCell(sheet, new CellRef(row, column), _entries.Count - 1);
        }
    }

    private bool TryAddCell(Worksheet sheet, CellRef cell, int? entry = null)
    {
        if (!_byCell.TryAdd(new CellKey(sheet.Id, cell.Row, cell.Column), entry ?? _entries.Count))
            return false;

        Dictionary<int, List<int>> columns = _rowsByColumn.TryGetValue(sheet.Id, out Dictionary<int, List<int>>? existing)
            ? existing
            : _rowsByColumn[sheet.Id] = [];
        if (!columns.TryGetValue(cell.Column, out List<int>? rows))
            columns[cell.Column] = rows = [];
        rows.Add(cell.Row);
        return true;
    }

    /// <summary>Looks up the entry index of a formula cell, or -1.</summary>
    public int IndexOf(Worksheet sheet, int row, int column) =>
        _byCell.TryGetValue(new CellKey(sheet.Id, row, column), out int index) ? index : -1;

    /// <summary>
    /// Resolves every reference of every formula into graph edges. Ranges only produce edges
    /// for the formula cells they actually contain, found through a per-column index.
    /// </summary>
    public void Connect(EvalContext context)
    {
        foreach (Dictionary<int, List<int>> columns in _rowsByColumn.Values)
        {
            foreach (List<int> rows in columns.Values)
                rows.Sort();
        }

        var visitedNames = new HashSet<DefinedName>(ReferenceEqualityComparer.Instance);
        for (int i = 0; i < _entries.Count; i++)
        {
            FormulaEntry entry = _entries[i];
            context.MoveTo(entry.Sheet, entry.Cell);
            visitedNames.Clear();
            ConnectProgram(i, entry, entry.Program, context, visitedNames, nameDepth: 0);
        }

        _rangeDependents = _subscriptions.Build();
        BuildReverseEdges();
    }

    /// <summary>
    /// Wires one program into the graph. A defined name is part of the formula that uses it, so
    /// its references, volatility and nested names count as the formula's own; lookup follows
    /// the scope of the using cell, as evaluation does.
    /// </summary>
    private void ConnectProgram(
        int entryIndex,
        FormulaEntry entry,
        FormulaProgram program,
        EvalContext context,
        HashSet<DefinedName> visitedNames,
        int nameDepth)
    {
        HashSet<int>? met = ConnectIntersections(entryIndex, entry, program, context);
        for (int i = 0; i < program.References.Length; i++)
        {
            if (met is not null && IsOnlyMet(program, OpCode.PushReference, i, met))
                continue;

            // A spill reference names a rectangle that exists only after its anchor has
            // run, so the edge goes to the anchor cell: when the anchor recalculates and
            // its rectangle moves, the follow-up round reaches this formula through it.
            FormulaRef reference = program.References[i];
            Connect(entryIndex, entry, program, reference.IsSpilled
                ? ResolveSpillAnchor(reference, entry.Sheet, context)
                : context.Resolve(reference));
        }

        // A structured reference resolves against the table's current shape. That shape only
        // changes structurally, and a structural change rebuilds this index anyway, so the
        // area it names now is the area it will name until then.
        for (int i = 0; i < program.TableReferences.Length; i++)
        {
            if (met is null || !IsOnlyMet(program, OpCode.PushTableReference, i, met))
                Connect(entryIndex, entry, program, context.Resolve(program.TableReferences[i]));
        }

        // Entries are wired one at a time, so a repeat for this entry can only be the last item.
        if (program.IsVolatile && (_volatile.Count == 0 || _volatile[^1] != entryIndex))
            _volatile.Add(entryIndex);
        if (program.DependsOnVisibility && (_visibilityDependent.Count == 0 || _visibilityDependent[^1] != entryIndex))
            _visibilityDependent.Add(entryIndex);

        if (nameDepth >= NameResolver.MaxNameDepth)
            return;

        for (int i = 0; i < program.Instructions.Length; i++)
        {
            Instruction instruction = program.Instructions[i];
            if (instruction is { Code: OpCode.Call, ArgCount: 3 })
                Connect(entryIndex, entry, program, CellsPastTheEnd(entry, program, i, context));

            if (instruction.Code != OpCode.PushName || met?.Contains(i) == true)
                continue;

            string name = program.Strings[instruction.Operand];
            DefinedName? defined = context.Workbook.Names.Resolve(name, context.Sheet);
            if (defined is null)
                Connect(entryIndex, entry, program, context.ResolveTable(name));
            else if (visitedNames.Add(defined) && context.GetNameProgram(defined.RefersTo) is { } named)
                ConnectProgram(entryIndex, entry, named, context, visitedNames, nameDepth + 1);
        }
    }

    /// <summary>
    /// The range a function reads although the formula names a shorter one, so that an edit in the
    /// rest of it works without a forced recalculation: <c>SUMIF(A1:A5,criterion,B1)</c> adds up
    /// B1:B5, and <c>LOOKUP(key,A1:A5,B1)</c> answers with one of B1:F1.
    /// </summary>
    private static ReferenceValue? CellsPastTheEnd(FormulaEntry entry, FormulaProgram program, int call, EvalContext context)
    {
        string name = program.FunctionNames[program.Instructions[call].Operand];
        bool looksUp = name == "LOOKUP";
        if ((!looksUp && name is not ("SUMIF" or "AVERAGEIF")) ||
            !program.TryGetRangePair(call, together: looksUp, out FormulaRef test, out FormulaRef values) ||
            test.IsExternal || values.IsExternal ||
            context.Resolve(test) is not { Next: null } source ||
            context.Resolve(values) is not { Next: null } target)
        {
            return null;
        }

        if (!looksUp)
        {
            return source.FullRows > target.FullRows || source.FullColumns > target.FullColumns
                ? target.Resize(source.FullRows, source.FullColumns)
                : null;
        }

        // LOOKUP goes only as far as it finds something. That it could reach the cell it stands in
        // does not make it circular.
        int length = Math.Max(source.FullRows, source.FullColumns);
        ReferenceValue line = target.FullRows == 1 ? target.Resize(1, length) : target.Resize(length, 1);
        bool reachesItself = ReferenceEquals(line.Sheet, entry.Sheet) &&
            new RangeRef(new CellRef(line.FirstRow, line.FirstColumn), new CellRef(line.EndRow, line.EndColumn)).Contains(entry.Cell);
        return length > Math.Max(target.FullRows, target.FullColumns) && !reachesItself ? line : null;
    }

    /// <summary>
    /// Subscribes to what ranges with a space between them have in common, which is all a formula
    /// reads of them: <c>SUM(A:A 2:3)</c> standing in row 2 is not circular.
    /// </summary>
    /// <returns>The instructions that push a range, or a name for one, only for that.</returns>
    private HashSet<int>? ConnectIntersections(int entryIndex, FormulaEntry entry, FormulaProgram program, EvalContext context)
    {
        HashSet<int>? met = null;
        for (int i = program.Instructions.Length - 1; i >= 0; i--)
        {
            if (program.Instructions[i].Code != OpCode.Intersect)
                continue;

            int start = i;
            var pushes = new List<int>();
            if (!TryGetArea(program, context, ref start, pushes, out ReferenceValue? common))
                continue;

            Connect(entryIndex, entry, program, common);
            (met ??= []).UnionWith(pushes);
            i = start + 1;
        }

        return met;
    }

    /// <summary>
    /// The range an expression comes to when it is made of nothing but written ranges and names
    /// for them. The program is read backwards from <paramref name="at"/>, which is moved to
    /// before the expression.
    /// </summary>
    private static bool TryGetArea(
        FormulaProgram program, EvalContext context, ref int at, List<int> pushes, out ReferenceValue? area)
    {
        area = null;
        int position = at--;
        Instruction instruction = program.Instructions[position];
        switch (instruction.Code)
        {
            case OpCode.PushReference:
                area = RangeOf(program.References[instruction.Operand], context);
                break;

            case OpCode.PushTableReference:
                area = context.Resolve(program.TableReferences[instruction.Operand]);
                break;

            case OpCode.PushName:
                string name = program.Strings[instruction.Operand];
                DefinedName? defined = context.Workbook.Names.Resolve(name, context.Sheet);
                if (defined is null)
                    area = context.ResolveTable(name);
                else if (context.GetNameProgram(defined.RefersTo) is { Instructions: [{ Code: OpCode.PushReference }] } named)
                    area = RangeOf(named.References[0], context);

                break;

            case OpCode.Union or OpCode.Intersect:
                if (!TryGetArea(program, context, ref at, pushes, out ReferenceValue? right) ||
                    !TryGetArea(program, context, ref at, pushes, out ReferenceValue? left))
                {
                    return false;
                }

                if (left is not null && right is not null)
                {
                    area = instruction.Code == OpCode.Union
                        ? ReferenceValue.Union(left, right)
                        : ReferenceValue.Intersect(left, right);
                }

                return true;
        }

        pushes.Add(position);
        return area is not null;
    }

    private static ReferenceValue? RangeOf(in FormulaRef reference, EvalContext context) =>
        reference.IsSpilled || reference.IsExternal ? null : context.Resolve(reference);

    /// <summary>Whether a range of the formula stands nowhere but in intersections.</summary>
    private static bool IsOnlyMet(FormulaProgram program, OpCode push, int operand, HashSet<int> met)
    {
        for (int i = 0; i < program.Instructions.Length; i++)
        {
            Instruction instruction = program.Instructions[i];
            if (instruction.Code == push && instruction.Operand == operand && !met.Contains(i))
                return false;
        }

        return true;
    }

    private static bool OnlyInspectsAddresses(FormulaProgram program)
    {
        foreach (FunctionDefinition? function in program.Functions)
        {
            if (function is not null && AddressOnlyFunctions.Contains(function.Name))
                return true;
        }

        return false;
    }

    private void BuildReverseEdges()
    {
        _dependents = new List<int>?[_entries.Count];
        var seen = new HashSet<int>();
        for (int i = 0; i < _entries.Count; i++)
        {
            // A formula like SUM(A1:A5)+A3 lists A3 twice; duplicates would double the reverse
            // edges and the work of every dirty-set expansion.
            List<int> precedents = _entries[i].Precedents;
            seen.Clear();
            for (int p = precedents.Count - 1; p >= 0; p--)
            {
                if (!seen.Add(precedents[p]))
                    precedents.RemoveAt(p);
            }

            foreach (int precedent in precedents)
                (_dependents[precedent] ??= []).Add(i);
        }
    }

    /// <summary>The anchor cell of a spill reference, as the one-cell area the edge points at.</summary>
    private static ReferenceValue? ResolveSpillAnchor(in FormulaRef reference, Worksheet own, EvalContext context)
    {
        Worksheet? sheet = reference.SheetId switch
        {
            FormulaRef.CurrentSheet => own,
            FormulaRef.UnresolvedSheet => null,
            _ => context.Workbook.Sheets.FindById(reference.SheetId),
        };

        return sheet is null
            ? null
            : new ReferenceValue(
                sheet, reference.Start.Row, reference.Start.Column, reference.Start.Row, reference.Start.Column);
    }

    private void Connect(int entryIndex, FormulaEntry entry, FormulaProgram program, ReferenceValue? reference)
    {
        // A 3-D reference resolves to a chain of areas, one per spanned sheet; each of them
        // subscribes on its own.
        for (ReferenceValue? area = reference; area is not null; area = area.Next)
            ConnectArea(entryIndex, entry, program, area);
    }

    private void ConnectArea(int entryIndex, FormulaEntry entry, FormulaProgram program, ReferenceValue area)
    {
        if (area.FullRows == 1 && area.FullColumns == 1)
        {
            var key = new CellKey(area.Sheet.Id, area.FirstRow, area.FirstColumn);
            AddDependent(_pointDependents, key, entryIndex);

            // A self-edge is kept on purpose: it is exactly how a cell like =A1+1 in A1
            // announces its own circular reference to the ordering pass.
            int precedent = IndexOf(area.Sheet, area.FirstRow, area.FirstColumn);
            if (precedent >= 0 && (precedent != entryIndex || !OnlyInspectsAddresses(program)))
                entry.Precedents.Add(precedent);
            return;
        }

        // Whole columns also mean the rows below the ones in use now, where a value may turn up later.
        _subscriptions.Add(
            new RangeKey(area.Sheet.Id, area.FirstRow, area.FirstColumn, area.EndRow, area.EndColumn), entryIndex);

        if (!_rowsByColumn.TryGetValue(area.Sheet.Id, out Dictionary<int, List<int>>? columns))
            return;

        for (int column = area.FirstColumn; column <= area.LastColumn; column++)
        {
            if (!columns.TryGetValue(column, out List<int>? rows))
                continue;

            int start = rows.BinarySearch(area.FirstRow);
            if (start < 0)
                start = ~start;

            for (int r = start; r < rows.Count && rows[r] <= area.LastRow; r++)
            {
                int precedent = IndexOf(area.Sheet, rows[r], column);
                if (precedent >= 0 && (precedent != entryIndex || !OnlyInspectsAddresses(program)))
                    entry.Precedents.Add(precedent);
            }
        }
    }

    /// <summary>Collects the formulas that must be recalculated after a cell changes.</summary>
    public void CollectDependents(Worksheet sheet, CellRef cell, HashSet<int> destination)
    {
        var key = new CellKey(sheet.Id, cell.Row, cell.Column);
        if (_pointDependents.TryGetValue(key, out List<int>? direct))
        {
            foreach (int entry in direct)
                destination.Add(entry);
        }

        _rangeDependents?.Collect(sheet.Id, cell.Row, cell.Column, destination);
    }

    /// <summary>
    /// Adds every entry that transitively depends on the ones already in the set. Walking the
    /// reverse edges keeps the cost proportional to the affected subgraph rather than to the
    /// size of the workbook, which is the whole point of recalculating incrementally.
    /// </summary>
    public void ExpandTransitively(HashSet<int> dirty)
    {
        var queue = new Queue<int>(dirty);
        while (queue.Count > 0)
        {
            int entry = queue.Dequeue();
            if (_dependents[entry] is not { } dependents)
                continue;

            foreach (int dependent in dependents)
            {
                if (dirty.Add(dependent))
                    queue.Enqueue(dependent);
            }
        }
    }

    /// <summary>Entries whose formulas must be recomputed on every pass.</summary>
    public IReadOnlyList<int> VolatileEntries => _volatile;

    /// <summary>Entries whose result depends on which rows are hidden.</summary>
    public IReadOnlyList<int> VisibilityDependentEntries => _visibilityDependent;

    /// <summary>Position of an entry in the calculation order, for cheap ordered iteration.</summary>
    public int PositionOf(int entry) => _positions[entry];

    /// <summary>Records the calculation order so dirty subsets can be walked without a full scan.</summary>
    public void SetOrder(int[] order)
    {
        _positions = new int[_entries.Count];
        for (int position = 0; position < order.Length; position++)
            _positions[order[position]] = position;
    }

    private static void AddDependent(Dictionary<CellKey, List<int>> map, CellKey key, int entry)
    {
        if (!map.TryGetValue(key, out List<int>? list))
            map[key] = list = [];
        list.Add(entry);
    }
}
