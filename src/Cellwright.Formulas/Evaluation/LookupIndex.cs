namespace Cellwright.Formulas;

/// <summary>Which line of a materialized rectangle a lookup searches.</summary>
internal enum LookupAxis
{
    /// <summary>The first column, as <c>VLOOKUP</c> searches it.</summary>
    FirstColumn = 0,

    /// <summary>The first row, as <c>HLOOKUP</c> searches it.</summary>
    FirstRow = 1,
}

/// <summary>
/// Position of the first occurrence of each value along one axis of a range, so that an exact
/// lookup answers in constant time instead of scanning.
/// </summary>
/// <remarks>
/// The index has to agree with <see cref="LookupSearch.Equal"/> exactly. Only numbers, text and
/// logicals are ever equal to a key there, so blank cells and errors are left out of it.
/// </remarks>
internal sealed class LookupIndex
{
    /// <summary>Shorter lines are scanned instead: building a dictionary would cost more.</summary>
    public const int MinLength = 64;

    private readonly Dictionary<double, int> _numbers = [];
    private readonly Dictionary<string, int> _texts = new(StringComparer.OrdinalIgnoreCase);
    private int _trueIndex = -1;
    private int _falseIndex = -1;

    private LookupIndex()
    {
    }

    /// <summary>
    /// Builds an index over one axis, or returns <see langword="null"/> when the line is too
    /// short to be worth one.
    /// </summary>
    public static LookupIndex? TryBuild(ArrayValue array, LookupAxis axis, ExcelDateSystem dateSystem)
    {
        var line = new LookupLine(array, axis);
        if (line.Count < MinLength)
            return null;

        var index = new LookupIndex();
        for (int position = 0; position < line.Count; position++)
            index.Add(line[position], position, dateSystem);

        return index;
    }

    /// <summary>Whether a key can be answered from the index at all.</summary>
    public static bool CanSearch(in CellValue key) => !key.IsBlank && !key.IsError;

    /// <summary>Finds the first position holding the key.</summary>
    public bool TryFind(in CellValue key, ExcelDateSystem dateSystem, out int position)
    {
        switch (key.Kind)
        {
            case CellValueKind.Text:
                return _texts.TryGetValue(key.GetText(), out position);

            case CellValueKind.Boolean:
                position = key.GetBoolean() ? _trueIndex : _falseIndex;
                return position >= 0;

            case CellValueKind.Blank or CellValueKind.Error:
                position = -1;
                return false;

            default:
                return _numbers.TryGetValue(key.ToSerialNumber(dateSystem), out position);
        }
    }

    private void Add(in CellValue value, int position, ExcelDateSystem dateSystem)
    {
        switch (value.Kind)
        {
            case CellValueKind.Text:
                _texts.TryAdd(value.GetText(), position);
                break;

            case CellValueKind.Boolean when value.GetBoolean():
                _trueIndex = _trueIndex < 0 ? position : _trueIndex;
                break;

            case CellValueKind.Boolean:
                _falseIndex = _falseIndex < 0 ? position : _falseIndex;
                break;

            case CellValueKind.Blank or CellValueKind.Error:
                break;

            default:
                _numbers.TryAdd(value.ToSerialNumber(dateSystem), position);
                break;
        }
    }
}
