using System.Xml;
using Cellwright.IO;
using Cellwright.Model;

namespace Cellwright.Streaming;

/// <summary>
/// Hands out the <c>cm</c> and <c>vm</c> indexes of one save and writes the parts behind them:
/// the cell metadata, and the rich values an error newer than the file format needs.
/// </summary>
/// <remarks>
/// Excel refuses a workbook whose cell spells <c>#SPILL!</c> or <c>#CALC!</c> as text. Such a
/// cell says <c>#VALUE!</c> and points, through a value metadata record, at an <c>_error</c>
/// rich value naming the real error. This class keeps that chain consistent: it starts from
/// whatever the loaded package carried, appends to it, and writes a part only when something
/// was added — an untouched workbook keeps its own bytes.
/// </remarks>
internal sealed class RichDataWriter
{
    private readonly PreservedPackage? _preserved;
    private readonly string? _metadataPath;
    private readonly string? _valuesPath;
    private readonly string? _structuresPath;
    private readonly string? _typesPath;
    private readonly CellMetadata? _metadata;
    private readonly List<(int Structure, int ErrorType)> _addedValues = [];
    private readonly Dictionary<ExcelError, int> _errorIndexes = [];
    private RichValueStore? _store;
    private int _loadedValues = -1;
    private int _loadedStructures;
    private int _errorStructure = -1;
    private bool _structureAdded;

    /// <summary>Creates the allocator for a save.</summary>
    /// <param name="preserved">The loaded package, or <see langword="null"/> for a new workbook.</param>
    /// <param name="workbookPartPath">Where the workbook part lives; its relationships name the parts.</param>
    /// <param name="loadedMetadata">The metadata summary read at load, when there is one.</param>
    /// <param name="loadedStore">The rich values read at load, when they were needed then.</param>
    public RichDataWriter(
        PreservedPackage? preserved, string workbookPartPath, CellMetadata? loadedMetadata, RichValueStore? loadedStore)
    {
        _preserved = preserved;
        _store = loadedStore;
        if (preserved is not null)
        {
            _metadataPath = Find(preserved, workbookPartPath, XlsxSchema.RelSheetMetadata);
            _valuesPath = Find(preserved, workbookPartPath, RichValueParts.RelValues);
            _structuresPath = Find(preserved, workbookPartPath, RichValueParts.RelStructures);
            _typesPath = Find(preserved, workbookPartPath, RichValueParts.RelTypes);
        }

        if (_metadataPath is null)
        {
            _metadata = new CellMetadata();
        }
        else if (loadedMetadata is not null)
        {
            _metadata = loadedMetadata.Clone();
        }
        else
        {
            // The part is there but would not parse at load. It still travels with the file;
            // nothing can be added to it, so new marks are simply not written.
            _metadata = TryRead(preserved!.Parts[_metadataPath]);
        }
    }

    /// <summary>
    /// Whether the <c>cm</c> and <c>vm</c> attributes cells were loaded with are written back.
    /// They are when the loaded package is carried along, whatever they pointed at there, and
    /// mean nothing in a package assembled from the model alone.
    /// </summary>
    public bool KeepsLoadedIndexes => _preserved is not null;

    /// <summary>Whether loaded rich values other than errors survive this save.</summary>
    public bool KeepsLoadedValues => _valuesPath is not null && _metadata is not null;

    /// <summary>The <c>cm</c> index marking a dynamic array, or 0 when none can be given.</summary>
    public int DynamicArrayIndex() => _metadata?.DynamicArrayIndex() ?? 0;

    /// <summary>The <c>vm</c> index of a loaded rich value, or 0 when it is not being carried.</summary>
    public int ValueIndexOf(int richValue) => KeepsLoadedValues ? _metadata!.ValueIndexOf(richValue) : 0;

    /// <summary>
    /// The <c>vm</c> index for an error the cell's own <c>v</c> element cannot spell, adding
    /// the rich value on first use. Zero when the loaded parts cannot be extended; the cell
    /// then shows its <c>#VALUE!</c> fallback, which Excel at least opens.
    /// </summary>
    public int ErrorValueIndex(ExcelError error)
    {
        if (_errorIndexes.TryGetValue(error, out int known))
            return known;

        int index = 0;
        if (_metadata is not null && EnsureStore())
        {
            int richValue = _loadedValues + _addedValues.Count;
            _addedValues.Add((_errorStructure, error.RichErrorType()));
            index = _metadata.ValueIndexOf(richValue);
        }

        _errorIndexes[error] = index;
        return index;
    }

    /// <summary>
    /// Counts what the loaded rich value parts hold and finds, or plans, the plain error
    /// structure. False when the parts are there but cannot be read.
    /// </summary>
    private bool EnsureStore()
    {
        if (_loadedValues >= 0)
            return true;

        if (_valuesPath is null && _structuresPath is null)
        {
            // No rich values yet: the new parts hold nothing but what this save adds.
            _loadedValues = 0;
            _loadedStructures = 0;
            _errorStructure = 0;
            _structureAdded = true;
            return true;
        }

        // Values without their structures, or the reverse, are not a list anything can join.
        if (_valuesPath is null || _structuresPath is null)
            return false;

        if (_store is null)
        {
            var store = new RichValueStore();
            try
            {
                using var structures = new MemoryStream(_preserved!.Parts[_structuresPath], writable: false);
                RichValueParts.ReadStructures(structures, store);
                using var values = new MemoryStream(_preserved.Parts[_valuesPath], writable: false);
                RichValueParts.ReadValues(values, store);
            }
            catch (XmlException)
            {
                return false;
            }

            _store = store;
        }

        _loadedValues = _store.Count;
        _loadedStructures = _store.Structures.Count;
        _errorStructure = _store.Structures.FindIndex(static structure =>
            structure is { Type: RichValueParts.ErrorType, Keys: ["errorType", "subType"], KeyTypes: ["i", "i"] });
        if (_errorStructure < 0)
        {
            _errorStructure = _loadedStructures;
            _structureAdded = true;
        }

        return true;
    }

    /// <summary>Whether this save produced a part that differs from what the package carried.</summary>
    public bool HasParts => (_metadata is { IsModified: true, IsEmpty: false }) || _addedValues.Count > 0;

    /// <summary>
    /// The parts to write, each with the relationship type to add to the workbook when the
    /// loaded package had no part in that role.
    /// </summary>
    public IEnumerable<(string Path, string ContentType, byte[] Content, string? NewRelationship)> Parts()
    {
        if (_metadata is { IsModified: true, IsEmpty: false })
        {
            byte[]? original = _metadataPath is null ? null : _preserved!.Parts[_metadataPath];
            yield return (
                _metadataPath ?? XlsxSchema.PartMetadata,
                XlsxSchema.ContentTypeSheetMetadata,
                _metadata.Write(original),
                _metadataPath is null ? XlsxSchema.RelSheetMetadata : null);
        }

        if (_addedValues.Count == 0)
            yield break;

        bool fresh = _valuesPath is null;
        yield return (
            fresh ? RichValueParts.PartValues : _valuesPath!,
            RichValueParts.ContentTypeValues,
            RichValueParts.WriteValues(
                fresh ? null : _preserved!.Parts[_valuesPath!], _loadedValues + _addedValues.Count, _addedValues),
            fresh ? RichValueParts.RelValues : null);

        if (_structureAdded)
        {
            yield return (
                fresh ? RichValueParts.PartStructures : _structuresPath!,
                RichValueParts.ContentTypeStructures,
                RichValueParts.WriteStructures(
                    fresh ? null : _preserved!.Parts[_structuresPath!], _loadedStructures + 1),
                fresh ? RichValueParts.RelStructures : null);
        }

        if (_typesPath is null)
        {
            yield return (
                RichValueParts.PartTypes,
                RichValueParts.ContentTypeTypes,
                RichValueParts.WriteTypes(),
                RichValueParts.RelTypes);
        }
    }

    private static string? Find(PreservedPackage preserved, string workbookPartPath, string type)
    {
        foreach (OpcRelationship relationship in preserved.RelationshipsOf(workbookPartPath))
        {
            if (relationship.Type != type || relationship.IsExternal)
                continue;

            string path = OpcPath.Resolve(workbookPartPath, relationship.Target);
            if (preserved.Parts.ContainsKey(path))
                return path;
        }

        return null;
    }

    private static CellMetadata? TryRead(byte[] content)
    {
        try
        {
            using var stream = new MemoryStream(content, writable: false);
            return CellMetadata.Read(stream);
        }
        catch (XmlException)
        {
            return null;
        }
    }
}
