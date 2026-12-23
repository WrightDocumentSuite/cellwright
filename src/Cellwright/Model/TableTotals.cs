namespace Cellwright.Model;

/// <summary>What a table part declares about the cell a column has in the totals row.</summary>
internal enum TotalsKind : byte
{
    /// <summary>Nothing: the cell is empty or holds text.</summary>
    None,

    /// <summary>A label: the cell is empty or holds exactly that text.</summary>
    Label,

    /// <summary>
    /// A built-in total such as <c>sum</c>: the cell holds the formula Excel derives from it,
    /// or no formula at all.
    /// </summary>
    BuiltIn,

    /// <summary>A formula of the author's own: the cell holds a formula, whichever it is.</summary>
    Custom,
}

/// <summary>
/// The agreement between a table and its totals row. The table part says of every column what
/// the cell in the totals row is, and Excel refuses the whole workbook when a cell is something
/// else: a formula nobody declared, a label that was reworded, a plain number.
/// </summary>
/// <remarks>
/// The standard describes the attributes but not this requirement. What agrees with what comes
/// from trying each combination in Excel 16.
/// </remarks>
internal sealed class TableTotals
{
    private readonly TotalsKind[] _kinds;
    private readonly string?[] _contents;

    /// <summary>Records what a loaded part declares, next to what its cells hold at that moment.</summary>
    /// <param name="kinds">What the part says of each column, left to right.</param>
    /// <param name="range">Cells the table covers; the totals are its last row.</param>
    /// <param name="sheet">Sheet the table is on, with its cells already read.</param>
    public TableTotals(TotalsKind[] kinds, RangeRef range, Worksheet sheet)
    {
        _kinds = kinds;
        _contents = new string?[kinds.Length];
        for (int i = 0; i < kinds.Length; i++)
        {
            var cell = new CellRef(range.End.Row, range.Start.Column + i);
            _contents[i] = kinds[i] switch
            {
                TotalsKind.Label => sheet.Values.Get(cell.Row, cell.Column).TryGetText(out string label) ? label : null,
                TotalsKind.BuiltIn => LoadedFormula(sheet, cell),
                _ => null,
            };
        }
    }

    /// <summary>Whether the loaded part still describes the totals row as the sheet has it now.</summary>
    public bool Describe(Worksheet sheet, RangeRef range)
    {
        for (int i = 0; i < _kinds.Length; i++)
        {
            int row = range.End.Row;
            int column = range.Start.Column + i;
            string? formula = sheet.Formulas.Get(row, column);
            CellValue value = sheet.Values.Get(row, column);
            bool agrees = _kinds[i] switch
            {
                TotalsKind.Custom => formula is not null,
                TotalsKind.BuiltIn => formula is null || formula == _contents[i],
                TotalsKind.Label => formula is null &&
                    (value.IsBlank || (value.TryGetText(out string label) && label == _contents[i])),
                _ => !NeedsFormula(formula, value),
            };

            if (!agrees)
                return false;
        }

        return true;
    }

    /// <summary>
    /// Whether the part has to declare a formula for a cell of the totals row. Text and empty
    /// cells need no word about them. A constant that is not text does: Excel accepts it there
    /// only as a formula, which is how <see cref="XlsxSheetWriter"/> writes it.
    /// </summary>
    public static bool NeedsFormula(string? formula, in CellValue value) =>
        formula is not null || !(value.IsBlank || value.IsText);

    /// <summary>The formula of a cell just read, whose shared formula may not be expanded yet.</summary>
    private static string? LoadedFormula(Worksheet sheet, CellRef cell)
    {
        if (sheet.Formulas.Get(cell.Row, cell.Column) is { } formula)
            return formula;

        foreach (FormulaGroup group in sheet.FormulaGroups)
        {
            if (group.Kind == FormulaGroupKind.Shared && group.Members.Contains(cell))
                return FormulaText.Translate(group.Text, group.Master, cell);
        }

        return null;
    }
}
