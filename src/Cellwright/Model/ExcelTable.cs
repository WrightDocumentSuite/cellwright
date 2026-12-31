using System.Collections;
using Cellwright.Model;

namespace Cellwright;

/// <summary>
/// A named table over a rectangle of cells — what Excel calls "Format as Table". The model
/// covers the range, the column names and the banded-style flags; filter state and calculated
/// column formulas stay in the file's own markup and are carried through untouched.
/// </summary>
public sealed class ExcelTable
{
    /// <summary>Table name, unique within the workbook and usable in structured references.</summary>
    public required string Name { get; init; }

    private RangeRef _range;
    private IReadOnlyList<string> _columns = [];
    private bool _hasHeaderRow = true;
    private bool _hasTotalsRow;

    /// <summary>The collection told about edits, so a loaded table is not saved as it was read.</summary>
    internal TableCollection? Owner { get; set; }

    /// <summary>Cells the table covers, header row included.</summary>
    /// <exception cref="ArgumentException">The new range is not as wide as <see cref="Columns"/>.</exception>
    public required RangeRef Range
    {
        get => _range;
        set
        {
            if (_range == value)
                return;

            if (Owner is not null && value.ColumnCount != _columns.Count)
            {
                throw new ArgumentException(
                    $"Table '{Name}' has {_columns.Count} column(s), so its range cannot become {value.ColumnCount} wide.",
                    nameof(value));
            }

            _range = value;
            Owner?.MarkModified();
        }
    }

    /// <summary>Column names, left to right. One per column of <see cref="Range"/>.</summary>
    public required IReadOnlyList<string> Columns
    {
        get => _columns;
        init => _columns = value;
    }

    /// <summary>Changes the range and the columns together, as a structural edit has to.</summary>
    internal void Reshape(RangeRef range, IReadOnlyList<string> columns)
    {
        _range = range;
        _columns = columns;
    }

    /// <summary>
    /// Changes the shape after rows were inserted or deleted, which can take the header or the
    /// totals row away.
    /// </summary>
    internal void Reshape(RangeRef range, IReadOnlyList<string> columns, bool hasHeaderRow, bool hasTotalsRow)
    {
        Reshape(range, columns);
        _hasHeaderRow = hasHeaderRow;
        _hasTotalsRow = hasTotalsRow;
    }

    /// <summary>Whether the first row of the range holds the column names.</summary>
    public bool HasHeaderRow
    {
        get => _hasHeaderRow;
        init => _hasHeaderRow = value;
    }

    /// <summary>Whether the last row of the range holds totals.</summary>
    public bool HasTotalsRow
    {
        get => _hasTotalsRow;
        init => _hasTotalsRow = value;
    }

    /// <summary>What the loaded part declares about the totals row, or null when there is no such row or no part.</summary>
    internal TableTotals? LoadedTotals { get; set; }

    /// <summary>
    /// Name of the table style, e.g. <c>TableStyleMedium2</c>: one built into Excel or one the loaded file
    /// defines. <see langword="null"/> leaves the table without one.
    /// </summary>
    public string? StyleName { get; init; } = "TableStyleMedium2";

    /// <summary>Whether rows are banded.</summary>
    public bool ShowRowStripes { get; init; } = true;

    /// <summary>Whether columns are banded.</summary>
    public bool ShowColumnStripes { get; init; }

    /// <summary>Whether the first column stands out, as row names do.</summary>
    public bool ShowFirstColumn { get; init; }

    /// <summary>Whether the last column stands out, as row totals do.</summary>
    public bool ShowLastColumn { get; init; }

    /// <summary>Display name shown in the UI; defaults to <see cref="Name"/>.</summary>
    public string? DisplayName { get; init; }

    /// <summary>Identifier within the workbook; assigned on save when the table is new.</summary>
    internal int Id { get; set; }

    /// <summary>Whether the loaded table part carried filter criteria, hiding the rows they reject.</summary>
    internal bool FilterIsActive { get; init; }

    /// <summary>
    /// Whether the loaded table part has a filter but no header row to hold its buttons. Excel
    /// refuses such a file; this library wrote them up to version 0.2.0.
    /// </summary>
    internal bool HasStrayFilter { get; init; }

    /// <inheritdoc/>
    public override string ToString() => $"{Name} over {Range}";
}

/// <summary>The tables of one worksheet.</summary>
public sealed class TableCollection : IReadOnlyList<ExcelTable>
{
    private readonly Worksheet _sheet;
    private readonly List<ExcelTable> _tables = [];
    private bool _isModified;

    internal TableCollection(Worksheet sheet) => _sheet = sheet;

    /// <inheritdoc/>
    public int Count => _tables.Count;

    /// <inheritdoc/>
    public ExcelTable this[int index] => _tables[index];

    /// <summary>
    /// Whether the model, rather than the loaded file, owns the sheet's tables. Until
    /// something changes, the original table parts are copied through with their filter state
    /// and calculated columns intact.
    /// </summary>
    /// <remarks>
    /// An edit to a totals row counts only when the original part no longer fits the cells.
    /// Excel would refuse that file, while most edits there — a number written over a sum, a
    /// label cleared — leave a part it still accepts. A part it refuses as it is counts as well.
    /// </remarks>
    internal bool IsModified => _isModified ||
        _tables.Exists(table => table.HasStrayFilter || table.LoadedTotals?.Describe(_sheet, table.Range) == false);

    /// <summary>Finds a table by name (case-insensitive), or <see langword="null"/>.</summary>
    public ExcelTable? Find(string name)
    {
        foreach (ExcelTable table in _tables)
        {
            if (string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase) ||
                (table.DisplayName is { } display && string.Equals(display, name, StringComparison.OrdinalIgnoreCase)))
                return table;
        }

        return null;
    }

    /// <summary>
    /// Creates a table over a range, taking the column names from its header row. Cells of
    /// the header row that are blank get a generated name, as Excel does.
    /// </summary>
    public ExcelTable Add(string name, RangeRef range, bool hasHeaderRow = true)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        return Add(new ExcelTable
        {
            Name = name,
            Range = range,
            Columns = ReadColumnNames(range, hasHeaderRow),
            HasHeaderRow = hasHeaderRow,
        });
    }

    /// <summary>Creates a table over an A1 range like <c>A1:D100</c>.</summary>
    public ExcelTable Add(string name, string range, bool hasHeaderRow = true) =>
        Add(name, RangeRef.Parse(range), hasHeaderRow);

    /// <summary>Adds a fully described table.</summary>
    public ExcelTable Add(ExcelTable table)
    {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentException.ThrowIfNullOrWhiteSpace(table.Name);
        if (table.DisplayName is not null)
            ArgumentException.ThrowIfNullOrWhiteSpace(table.DisplayName);
        if (table.Owner is not null || _sheet.Workbook.LocateTable(table.Name) is not null ||
            (table.DisplayName is { } display && _sheet.Workbook.LocateTable(display) is not null))
        {
            throw new ArgumentException($"The table name or display name of '{table.Name}' is already in use.", nameof(table));
        }

        if (table.Columns.Count != table.Range.ColumnCount)
        {
            throw new ArgumentException(
                $"Table '{table.Name}' declares {table.Columns.Count} column(s) over a range {table.Range.ColumnCount} wide.",
                nameof(table));
        }

        table.Owner = this;
        _tables.Add(table);
        MarkModified();
        return table;
    }

    /// <summary>Removes a table by name. Returns whether one was removed.</summary>
    public bool Remove(string name)
    {
        if (Find(name) is not { } table)
            return false;

        _tables.Remove(table);
        table.Owner = null;
        MarkModified();
        return true;
    }

    /// <summary>Adds a table read from a file without marking the collection as edited.</summary>
    internal void AddFromFile(ExcelTable table)
    {
        table.Owner = this;
        _tables.Add(table);
    }

    internal void RenameHeader(CellRef cell, string header)
    {
        if (_tables.Count == 0 || string.IsNullOrWhiteSpace(header))
            return;
        foreach (ExcelTable table in _tables)
        {
            if (!table.HasHeaderRow || cell.Row != table.Range.Start.Row || !table.Range.Contains(cell))
                continue;
            int index = cell.Column - table.Range.Start.Column;
            string original = table.Columns[index];
            if (header == original)
                return;
            for (int i = 0; i < table.Columns.Count; i++)
            {
                if (i != index && string.Equals(header, table.Columns[i], StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException($"Table '{table.Name}' already has a column named '{header}'.", nameof(header));
            }

            string from = FormulaText.EscapeColumn(original);
            string to = FormulaText.EscapeColumn(header);
            foreach (Worksheet sheet in _sheet.Workbook.Sheets)
                sheet.RewriteFormulas(formula => FormulaText.RenameColumn(formula, table, from, to));
            foreach (DefinedName name in _sheet.Workbook.Names)
                name.RefersTo = FormulaText.RenameColumn(name.RefersTo, table, from, to)!;
            foreach ((int row, int column, string? formula) in _sheet.Formulas.EnumerateOccupied(table.Range))
            {
                string? local = FormulaText.RenameColumn(formula, null, from, to);
                if (local != formula)
                    _sheet.Formulas.Set(row, column, local);
            }
            string[] columns = [.. table.Columns];
            columns[index] = header;
            table.Reshape(table.Range, columns);
            MarkModified();
            return;
        }
    }

    /// <summary>Marks the collection as owned by the model, e.g. after a structural edit moved a table.</summary>
    internal void MarkModified()
    {
        _isModified = true;
        // Structured references bind both to the table and to its current rectangle.
        _sheet.Workbook.NotifyStructureChanged();
    }

    /// <inheritdoc/>
    public IEnumerator<ExcelTable> GetEnumerator() => _tables.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    private List<string> ReadColumnNames(RangeRef range, bool hasHeaderRow)
    {
        List<string> names = new(range.ColumnCount);
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < range.ColumnCount; i++)
        {
            string name = hasHeaderRow
                ? _sheet[range.Start.Row, range.Start.Column + i].ToString()
                : "";
            if (string.IsNullOrWhiteSpace(name))
                name = $"Column{i + 1}";
            for (int suffix = 2; !used.Add(name); suffix++)
                name = $"Column{i + 1}_{suffix}";
            names.Add(name);
        }

        return names;
    }
}
