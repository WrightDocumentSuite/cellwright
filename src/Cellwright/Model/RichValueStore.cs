using System.Globalization;

namespace Cellwright.Model;

/// <summary>
/// The shape of a kind of rich value: its type name and the keys every value of that shape
/// fills in, in order (<c>rdrichvaluestructure.xml</c>).
/// </summary>
/// <param name="Type">The type name, such as <c>_error</c> or <c>_linkedentity2core</c>.</param>
/// <param name="Keys">The key names, in the order values list them.</param>
/// <param name="KeyTypes">
/// The type of each key: <c>d</c> decimal (the default), <c>i</c> integer, <c>b</c> logical,
/// <c>e</c> error, <c>s</c> string, <c>r</c> another rich value, <c>a</c> an array,
/// <c>spb</c> a supporting property bag.
/// </param>
internal sealed record RichStructure(string Type, string[] Keys, string[] KeyTypes)
{
    /// <summary>Position of a key, or -1. Field names are matched without regard to case.</summary>
    public int IndexOf(string key)
    {
        for (int i = 0; i < Keys.Length; i++)
        {
            if (string.Equals(Keys[i], key, StringComparison.OrdinalIgnoreCase))
                return i;
        }

        return -1;
    }
}

/// <summary>One array of the rich value store (<c>rdarray.xml</c>), row-major.</summary>
internal sealed record RichArrayData(int Rows, int Columns, string[] Values, string[] ValueTypes);

/// <summary>What a cell remembers about its rich value: which one, and the value it stood for.</summary>
/// <param name="Index">Index of the rich value in the workbook's store.</param>
/// <param name="Value">
/// The cell value that went with it. A cell whose value has since changed no longer holds
/// the rich value, which is how an edit lets go of it without anything having to be told.
/// </param>
internal readonly record struct RichCell(int Index, CellValue Value);

/// <summary>
/// The rich values of a workbook, as its <c>xl/richData</c> parts list them. Cells point here
/// through their value metadata; errors newer than the file format, linked data types, images
/// in cells and formatted numbers all live in this one list.
/// </summary>
internal sealed class RichValueStore
{
    private readonly List<int> _structureOf = [];
    private readonly List<string[]> _values = [];
    private readonly List<(string? Text, string? Type)> _fallbacks = [];
    private RichValue?[]? _facades;
    private Dictionary<string, int>? _coreByEntity;

    /// <summary>The shapes values are stored in.</summary>
    public List<RichStructure> Structures { get; } = [];

    /// <summary>The arrays values refer to.</summary>
    public List<RichArrayData> Arrays { get; } = [];

    /// <summary>How many rich values the store holds.</summary>
    public int Count => _structureOf.Count;

    /// <summary>Appends a value as it is read from the part.</summary>
    public void Add(int structure, string[] values, string? fallback, string? fallbackType)
    {
        _structureOf.Add(structure);
        _values.Add(values);
        _fallbacks.Add((fallback, fallbackType));
    }

    /// <summary>The shape of a value, or null when the index or its structure is out of range.</summary>
    public RichStructure? StructureOf(int index) =>
        (uint)index < (uint)Count && (uint)_structureOf[index] < (uint)Structures.Count
            ? Structures[_structureOf[index]]
            : null;

    /// <summary>The raw value a rich value holds for a key, or null.</summary>
    public string? RawValue(int index, string key) =>
        StructureOf(index) is { } structure && structure.IndexOf(key) is >= 0 and int position &&
        position < _values[index].Length
            ? _values[index][position]
            : null;

    /// <summary>The raw value at a key position.</summary>
    public string? RawValue(int index, int position) =>
        (uint)index < (uint)Count && (uint)position < (uint)_values[index].Length ? _values[index][position] : null;

    /// <summary>
    /// The error an <c>_error</c> rich value stands for, when it is one Excel shows as itself
    /// rather than as the cell's fallback.
    /// </summary>
    public bool TryGetError(int index, out ExcelError error)
    {
        error = ExcelError.Value;
        return StructureOf(index) is { Type: "_error" } &&
            int.TryParse(RawValue(index, "errorType"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int type) &&
            ExcelErrorText.TryFromRichErrorType(type, out error);
    }

    /// <summary>
    /// What the rich value is to anything that only understands plain values: its error, its
    /// fallback number or text, or <c>#VALUE!</c> — which is what Excel writes in the cell for
    /// a reader that predates rich values.
    /// </summary>
    public CellValue BasicValue(int index)
    {
        if (TryGetError(index, out ExcelError error))
            return CellValue.Error(error);
        if ((uint)index >= (uint)Count || _fallbacks[index].Text is not { } text)
            return CellValue.Error(ExcelError.Value);

        return ParseScalar(text, _fallbacks[index].Type ?? "d");
    }

    /// <summary>Reads a stored scalar of the given key type.</summary>
    public static CellValue ParseScalar(string text, string type) => type switch
    {
        "s" => text.Length <= SheetLimits.MaxCellTextLength ? CellValue.Text(text) : CellValue.Error(ExcelError.Value),
        "b" => CellValue.Boolean(text is "1" or "true"),
        "e" => CellValue.Error(ExcelErrorText.TryParse(text, out ExcelError error) ? error : ExcelError.Value),
        _ => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            ? CellValue.Number(number)
            : CellValue.Error(ExcelError.Value),
    };

    /// <summary>The public view of a rich value; one instance per value, created on first use.</summary>
    public RichValue? Get(int index)
    {
        if ((uint)index >= (uint)Count || StructureOf(index) is null)
            return null;

        _facades ??= new RichValue?[Count];
        return _facades[index] ??= new RichValue(this, index);
    }

    /// <summary>
    /// The rich value that holds an entity's fields. A linked entity in a cell is only a handle:
    /// the older form points at its core through <c>%cvi</c>, the newer one shares an identifier
    /// with it.
    /// </summary>
    public int CoreOf(int index)
    {
        RichStructure? structure = StructureOf(index);
        switch (structure?.Type)
        {
            case "_linkedentity":
                return int.TryParse(RawValue(index, "%cvi"), NumberStyles.None, CultureInfo.InvariantCulture, out int core) &&
                    StructureOf(core) is not null
                    ? core
                    : -1;

            case "_linkedentity2":
                if (RawValue(index, "%EntityId") is not { } id)
                    return -1;

                if (_coreByEntity is null)
                {
                    _coreByEntity = new Dictionary<string, int>(StringComparer.Ordinal);
                    for (int i = 0; i < Count; i++)
                    {
                        if (StructureOf(i) is { Type: "_linkedentity2core" } && RawValue(i, "%EntityId") is { } coreId)
                            _coreByEntity.TryAdd(coreId, i);
                    }
                }

                return _coreByEntity.GetValueOrDefault(id, -1);

            case "_linkedentitycore" or "_linkedentity2core" or "_entity":
                return index;

            default:
                return -1;
        }
    }
}
