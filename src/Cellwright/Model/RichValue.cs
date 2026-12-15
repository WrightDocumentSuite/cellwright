using System.Globalization;
using Cellwright.Model;

namespace Cellwright;

/// <summary>What a <see cref="RichValue"/> is.</summary>
public enum RichValueKind
{
    /// <summary>A shape this library has no name for. Its fields are still readable.</summary>
    Other = 0,

    /// <summary>
    /// An error with detail a plain error cell cannot carry — and every error newer than the
    /// file format's own list, such as <c>#SPILL!</c> or <c>#FIELD!</c>.
    /// </summary>
    Error,

    /// <summary>A linked data type: a stock, a place, an organization record.</summary>
    Entity,

    /// <summary>A number that carries its own number format.</summary>
    FormattedNumber,

    /// <summary>A picture held as a cell's value.</summary>
    Image,

    /// <summary>A link held as a value.</summary>
    Hyperlink,

    /// <summary>A rectangle of values held inside another rich value.</summary>
    Array,
}

/// <summary>
/// A value richer than a cell can spell on its own, read from the workbook's rich data: a
/// linked data type with its fields, an error with its cause, an image in a cell.
/// </summary>
/// <remarks>
/// A file shows such a cell twice. Its ordinary value is a fallback for readers that do not
/// know rich values — <c>#VALUE!</c> for a data type — and its value metadata points at the
/// real thing. <see cref="Cell.Value"/> is the plain view; this is the other one. Formulas
/// reach the fields through <c>FIELDVALUE</c> and the dot notation Excel stores as <c>_FV</c>.
/// The rich data of a loaded workbook is read-only here and is written back unchanged.
/// </remarks>
public sealed class RichValue
{
    private readonly RichValueStore _store;
    private readonly int _fieldSource;
    private readonly RichStructure _fields;
    private string[]? _fieldNames;
    private RichField[]? _items;

    internal RichValue(RichValueStore store, int index)
    {
        _store = store;
        Index = index;
        RichStructure structure = store.StructureOf(index)!;
        TypeName = structure.Type;
        Kind = structure.Type switch
        {
            "_error" => RichValueKind.Error,
            "_linkedentity" or "_linkedentity2" or "_linkedentitycore" or "_linkedentity2core" or "_entity" => RichValueKind.Entity,
            "_formattednumber" => RichValueKind.FormattedNumber,
            "_webimage" or "_localImage" or "_imageurl" => RichValueKind.Image,
            "_hyperlink" => RichValueKind.Hyperlink,
            "_array" => RichValueKind.Array,
            _ => RichValueKind.Other,
        };

        // An entity in a cell is a handle; the fields are on the record it stands for.
        int core = Kind == RichValueKind.Entity ? store.CoreOf(index) : index;
        _fieldSource = core >= 0 ? core : index;
        _fields = store.StructureOf(_fieldSource)!;
        Value = store.BasicValue(index);
    }

    internal int Index { get; }

    /// <summary>What the value is.</summary>
    public RichValueKind Kind { get; }

    /// <summary>
    /// The name of the value's shape in the file, such as <c>_linkedentity2</c>, <c>_error</c>
    /// or <c>_webimage</c>. Useful for telling apart shapes <see cref="Kind"/> lumps together.
    /// </summary>
    public string TypeName { get; }

    /// <summary>
    /// The value as anything without rich data sees it: the error for an error, the number for
    /// a formatted number, and <c>#VALUE!</c> for a data type or an image — the fallback Excel
    /// itself writes into the cell.
    /// </summary>
    public CellValue Value { get; }

    /// <summary>
    /// The text the value shows: the name of a data type, the alternative text of an image,
    /// the caption of a link. <see langword="null"/> when the value has none.
    /// </summary>
    public string? Text =>
        _store.RawValue(Index, "_DisplayString") ?? _store.RawValue(_fieldSource, "_DisplayString") ??
        _store.RawValue(Index, "Text");

    /// <summary>
    /// Where a link or a web image points. <see langword="null"/> for everything else.
    /// </summary>
    public string? Address => _store.RawValue(Index, "Address");

    /// <summary>
    /// The fields a formula can ask for by name, in the file's order. Keys Excel keeps for
    /// itself — the ones starting with <c>_</c> or <c>%</c> — are left out.
    /// </summary>
    public IReadOnlyList<string> FieldNames =>
        _fieldNames ??= [.. _fields.Keys.Where(IsField)];

    private static bool IsField(string key) => key.Length > 0 && key[0] is not ('_' or '%');

    /// <summary>
    /// Reads a field by name, without regard to case. Answers <see langword="false"/> when the
    /// value has no such field — the case <c>FIELDVALUE</c> reports as <c>#FIELD!</c>.
    /// </summary>
    public bool TryGetField(string name, out RichField field)
    {
        ArgumentNullException.ThrowIfNull(name);
        int position = IsField(name) ? _fields.IndexOf(name) : -1;
        if (position < 0 || _store.RawValue(_fieldSource, position) is not { } raw)
        {
            field = default;
            return false;
        }

        string type = position < _fields.KeyTypes.Length ? _fields.KeyTypes[position] : "d";

        // A property bag describes how the value is shown; it is not something to read.
        if (type is "spb" or "spba")
        {
            field = default;
            return false;
        }

        field = Resolve(raw, type);
        return true;
    }

    /// <summary>Number of rows of an <see cref="RichValueKind.Array"/>; zero for anything else.</summary>
    public int Rows => ArrayData?.Rows ?? 0;

    /// <summary>Number of columns of an <see cref="RichValueKind.Array"/>; zero for anything else.</summary>
    public int Columns => ArrayData?.Columns ?? 0;

    /// <summary>The elements of an <see cref="RichValueKind.Array"/>, row by row. Empty for anything else.</summary>
    public IReadOnlyList<RichField> Items
    {
        get
        {
            if (_items is not null)
                return _items;
            if (ArrayData is not { } data)
                return _items = [];

            var items = new RichField[data.Values.Length];
            for (int i = 0; i < items.Length; i++)
                items[i] = Resolve(data.Values[i], data.ValueTypes[i]);
            return _items = items;
        }
    }

    private RichArrayData? ArrayData =>
        Kind == RichValueKind.Array &&
        int.TryParse(_store.RawValue(Index, "array"), NumberStyles.None, CultureInfo.InvariantCulture, out int array) &&
        (uint)array < (uint)_store.Arrays.Count
            ? _store.Arrays[array]
            : null;

    private RichField Resolve(string raw, string type)
    {
        if (type == "r")
        {
            return int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int nested) &&
                _store.Get(nested) is { } rich
                ? new RichField(rich.Value, rich)
                : new RichField(CellValue.Error(ExcelError.Value), null);
        }

        return new RichField(RichValueStore.ParseScalar(raw, type), null);
    }

    /// <inheritdoc/>
    public override string ToString() => Text ?? Value.ToString();
}

/// <summary>
/// One field of a <see cref="RichValue"/>, or one element of a rich array: a plain value, or
/// another rich value nested inside.
/// </summary>
public readonly struct RichField
{
    internal RichField(CellValue value, RichValue? richValue)
    {
        Value = value;
        RichValue = richValue;
    }

    /// <summary>
    /// The field as a plain value: text, a number, a logical value or an error. For a nested
    /// rich value this is that value's own <see cref="RichValue.Value"/>.
    /// </summary>
    public CellValue Value { get; }

    /// <summary>The nested rich value — a data type, an image, an array — or <see langword="null"/>.</summary>
    public RichValue? RichValue { get; }

    /// <inheritdoc/>
    public override string ToString() => RichValue?.ToString() ?? Value.ToString();
}
