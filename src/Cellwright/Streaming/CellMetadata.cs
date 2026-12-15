using System.Globalization;
using System.Text;
using System.Xml;
using Cellwright.IO;
using Cellwright.Xml;

namespace Cellwright.Streaming;

/// <summary>
/// The cell metadata part: what a cell's <c>cm</c> and <c>vm</c> attributes point into.
/// </summary>
/// <remarks>
/// The part is two levels of indirection. A cell's <c>cm</c> (cell metadata) or <c>vm</c>
/// (value metadata) is a 1-based position in a list of records; each record names a metadata
/// type and a block of that type. Two types matter here. <c>XLDAPR</c> carries
/// <c>xda:dynamicArrayProperties</c> and is what marks a formula as a dynamic array rather than
/// a legacy CSE one — both spell their formula the same way, so without this part the two are
/// indistinguishable. <c>XLRICHVALUE</c> carries <c>xlrd:rvb</c>, the index of a rich value:
/// that is how a cell holds an error newer than the format's own list, or a linked data type.
/// <para>
/// An instance is a summary of the part, enough to resolve indexes and to hand out new ones.
/// Records are only ever appended, so every index a loaded cell carries stays valid; the part
/// itself is rewritten from the original bytes with the additions slotted in, and everything
/// this class does not understand travels through untouched.
/// </para>
/// </remarks>
internal sealed class CellMetadata
{
    /// <summary>Name of the metadata type behind dynamic arrays.</summary>
    public const string DynamicArrayType = "XLDAPR";

    /// <summary>Name of the metadata type behind rich values.</summary>
    public const string RichValueType = "XLRICHVALUE";

    private const string DynamicArrayNamespace =
        "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

    private const string RichDataNamespace =
        "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

    /// <summary>Extension identifier Excel writes for the dynamic array properties.</summary>
    private const string DynamicArrayExtension = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";

    /// <summary>Extension identifier Excel writes for a rich value block.</summary>
    private const string RichValueExtension = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}";

    private readonly List<string> _typeNames = [];
    private readonly List<bool> _dynamicBlocks = [];
    private readonly List<int> _richValueBlocks = [];
    private readonly List<Record> _cellRecords = [];
    private readonly List<Record> _valueRecords = [];

    // What the loaded part held; everything past these counts was added for this save.
    private int _loadedTypes;
    private int _loadedDynamicBlocks;
    private int _loadedRichValueBlocks;
    private int _loadedCellRecords;
    private int _loadedValueRecords;
    private bool _wasLoaded;

    private Dictionary<int, int>? _valueIndexByRichValue;

    private readonly record struct Record(int Type, int Value);

    /// <summary>Whether anything was added since the part was read, or there was no part.</summary>
    public bool IsModified =>
        !_wasLoaded ||
        _typeNames.Count != _loadedTypes ||
        _dynamicBlocks.Count != _loadedDynamicBlocks ||
        _richValueBlocks.Count != _loadedRichValueBlocks ||
        _cellRecords.Count != _loadedCellRecords ||
        _valueRecords.Count != _loadedValueRecords;

    /// <summary>Whether the part has any content worth writing.</summary>
    public bool IsEmpty => _cellRecords.Count == 0 && _valueRecords.Count == 0;

    /// <summary>Reads the summary of a metadata part.</summary>
    /// <exception cref="XmlException">The part is not well-formed.</exception>
    public static CellMetadata Read(Stream stream)
    {
        var metadata = new CellMetadata { _wasLoaded = true };
        using var xml = XmlReader.Create(stream, XmlDefaults.ReaderSettings);
        string? futureName = null;
        List<Record>? records = null;
        bool recordPending = false;
        while (xml.Read())
        {
            if (xml.NodeType == XmlNodeType.EndElement)
            {
                switch (xml.LocalName)
                {
                    case "futureMetadata":
                        futureName = null;
                        break;
                    case "cellMetadata" or "valueMetadata":
                        records = null;
                        break;
                    case "bk" when futureName is not null:
                        metadata.CloseFutureBlock(futureName);
                        break;
                    case "bk" when records is not null && recordPending:
                        // A block with no record still occupies its position.
                        records.Add(default);
                        recordPending = false;
                        break;
                    default:
                        break;
                }

                continue;
            }

            if (xml.NodeType != XmlNodeType.Element)
                continue;

            switch (xml.LocalName)
            {
                case "metadataType":
                    metadata._typeNames.Add(xml.GetAttribute("name") ?? string.Empty);
                    break;

                case "futureMetadata":
                    futureName = xml.IsEmptyElement ? null : xml.GetAttribute("name");
                    break;

                case "cellMetadata" when !xml.IsEmptyElement:
                    records = metadata._cellRecords;
                    break;

                case "valueMetadata" when !xml.IsEmptyElement:
                    records = metadata._valueRecords;
                    break;

                case "bk" when futureName is not null:
                    metadata.OpenFutureBlock(futureName);
                    if (xml.IsEmptyElement)
                        metadata.CloseFutureBlock(futureName);
                    break;

                case "bk" when records is not null:
                    if (xml.IsEmptyElement)
                        records.Add(default);
                    else
                        recordPending = true;
                    break;

                // Only the first record of a block is the one a cell's index resolves through.
                case "rc" when records is not null && recordPending:
                    records.Add(new Record(Integer(xml, "t"), Integer(xml, "v", -1)));
                    recordPending = false;
                    break;

                case "dynamicArrayProperties" when futureName == DynamicArrayType:
                    metadata._openDynamic = xml.GetAttribute("fDynamic") is "1" or "true";
                    break;

                case "rvb" when futureName == RichValueType:
                    metadata._openRichValue = Integer(xml, "i", -1);
                    break;

                default:
                    break;
            }
        }

        metadata._loadedTypes = metadata._typeNames.Count;
        metadata._loadedDynamicBlocks = metadata._dynamicBlocks.Count;
        metadata._loadedRichValueBlocks = metadata._richValueBlocks.Count;
        metadata._loadedCellRecords = metadata._cellRecords.Count;
        metadata._loadedValueRecords = metadata._valueRecords.Count;
        return metadata;
    }

    private bool _openDynamic;
    private int _openRichValue = -1;

    private void OpenFutureBlock(string name)
    {
        if (name == DynamicArrayType)
            _openDynamic = false;
        else if (name == RichValueType)
            _openRichValue = -1;
    }

    private void CloseFutureBlock(string name)
    {
        if (name == DynamicArrayType)
            _dynamicBlocks.Add(_openDynamic);
        else if (name == RichValueType)
            _richValueBlocks.Add(_openRichValue);
    }

    private static int Integer(XmlReader xml, string name, int fallback = 0) =>
        int.TryParse(xml.GetAttribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out int value)
            ? value
            : fallback;

    /// <summary>A copy to allocate into, so that one save's additions do not leak into the next.</summary>
    public CellMetadata Clone()
    {
        var copy = new CellMetadata
        {
            _wasLoaded = _wasLoaded,
            _loadedTypes = _loadedTypes,
            _loadedDynamicBlocks = _loadedDynamicBlocks,
            _loadedRichValueBlocks = _loadedRichValueBlocks,
            _loadedCellRecords = _loadedCellRecords,
            _loadedValueRecords = _loadedValueRecords,
        };
        copy._typeNames.AddRange(_typeNames);
        copy._dynamicBlocks.AddRange(_dynamicBlocks);
        copy._richValueBlocks.AddRange(_richValueBlocks);
        copy._cellRecords.AddRange(_cellRecords);
        copy._valueRecords.AddRange(_valueRecords);
        return copy;
    }

    /// <summary>Whether a cell's <c>cm</c> index marks a dynamic array.</summary>
    public bool IsDynamicArray(int cellIndex)
    {
        if (cellIndex < 1 || cellIndex > _cellRecords.Count)
            return false;

        Record record = _cellRecords[cellIndex - 1];
        return TypeName(record.Type) == DynamicArrayType &&
            (uint)record.Value < (uint)_dynamicBlocks.Count && _dynamicBlocks[record.Value];
    }

    /// <summary>The rich value a cell's <c>vm</c> index points at, or -1.</summary>
    public int RichValueOf(int valueIndex)
    {
        if (valueIndex < 1 || valueIndex > _valueRecords.Count)
            return -1;

        Record record = _valueRecords[valueIndex - 1];
        return TypeName(record.Type) == RichValueType && (uint)record.Value < (uint)_richValueBlocks.Count
            ? _richValueBlocks[record.Value]
            : -1;
    }

    private string? TypeName(int type) => type >= 1 && type <= _typeNames.Count ? _typeNames[type - 1] : null;

    /// <summary>
    /// The <c>cm</c> index that marks a dynamic array: the one the part already has, or a new
    /// record appended for it.
    /// </summary>
    public int DynamicArrayIndex()
    {
        for (int i = 0; i < _cellRecords.Count; i++)
        {
            if (IsDynamicArray(i + 1))
                return i + 1;
        }

        int type = EnsureType(DynamicArrayType);
        int block = _dynamicBlocks.IndexOf(true);
        if (block < 0)
        {
            block = _dynamicBlocks.Count;
            _dynamicBlocks.Add(true);
        }

        _cellRecords.Add(new Record(type, block));
        return _cellRecords.Count;
    }

    /// <summary>
    /// The <c>vm</c> index that points at a rich value: an existing record when the part has
    /// one for it, otherwise a new one.
    /// </summary>
    public int ValueIndexOf(int richValue)
    {
        if (_valueIndexByRichValue is null)
        {
            _valueIndexByRichValue = [];
            for (int i = 0; i < _valueRecords.Count; i++)
            {
                int existing = RichValueOf(i + 1);
                if (existing >= 0)
                    _valueIndexByRichValue.TryAdd(existing, i + 1);
            }
        }

        if (_valueIndexByRichValue.TryGetValue(richValue, out int index))
            return index;

        int type = EnsureType(RichValueType);
        _richValueBlocks.Add(richValue);
        _valueRecords.Add(new Record(type, _richValueBlocks.Count - 1));
        _valueIndexByRichValue[richValue] = _valueRecords.Count;
        return _valueRecords.Count;
    }

    private int EnsureType(string name)
    {
        int index = _typeNames.IndexOf(name);
        if (index >= 0)
            return index + 1;

        _typeNames.Add(name);
        return _typeNames.Count;
    }

    /// <summary>
    /// Produces the part: the original with the additions slotted into their lists, or a new
    /// document when there was none.
    /// </summary>
    /// <param name="original">The loaded part's bytes, or <see langword="null"/>.</param>
    public byte[] Write(byte[]? original)
    {
        using var output = new MemoryStream();
        var settings = new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            Indent = false,
            CloseOutput = false,
        };

        using (XmlWriter writer = XmlWriter.Create(output, settings))
        {
            writer.WriteStartDocument(standalone: true);
            if (original is null || !_wasLoaded)
                WriteNew(writer);
            else
                Rewrite(writer, original);
            writer.WriteEndDocument();
        }

        return output.ToArray();
    }

    private void WriteNew(XmlWriter writer)
    {
        const string ns = XlsxSchema.NsSpreadsheetMain;
        writer.WriteStartElement("metadata", ns);
        writer.WriteAttributeString("xmlns", "xlrd", null, RichDataNamespace);
        writer.WriteAttributeString("xmlns", "xda", null, DynamicArrayNamespace);

        writer.WriteStartElement("metadataTypes", ns);
        writer.WriteAttributeString("count", Text(_typeNames.Count));
        foreach (string name in _typeNames)
            WriteType(writer, ns, name);
        writer.WriteEndElement();

        WriteFuture(writer, ns, DynamicArrayType, 0);
        WriteFuture(writer, ns, RichValueType, 0);
        WriteRecords(writer, ns, "cellMetadata", _cellRecords, 0);
        WriteRecords(writer, ns, "valueMetadata", _valueRecords, 0);
        writer.WriteEndElement();
    }

    /// <summary>
    /// Copies the loaded part node for node and appends what was added: new types at the end
    /// of the type list, new blocks at the end of their type's list, new records at the end of
    /// theirs. A list the part did not have is created where the schema puts it.
    /// </summary>
    private void Rewrite(XmlWriter writer, byte[] original)
    {
        using var input = new MemoryStream(original, writable: false);
        using var xml = XmlReader.Create(input, XmlDefaults.ReaderSettings);
        xml.MoveToContent();
        string ns = xml.NamespaceURI;
        writer.WriteStartElement(xml.Prefix, xml.LocalName, ns);
        writer.WriteAttributes(xml, defattr: false);
        xml.MoveToElement();

        // What still has to be created because the part had no list of that kind.
        bool typesPending = _typeNames.Count > _loadedTypes;
        bool dynamicPending = _dynamicBlocks.Count > _loadedDynamicBlocks;
        bool richPending = _richValueBlocks.Count > _loadedRichValueBlocks;
        bool cellPending = _cellRecords.Count > _loadedCellRecords;
        bool valuePending = _valueRecords.Count > _loadedValueRecords;

        void Flush(int beforeRank)
        {
            if (typesPending && beforeRank > 1)
            {
                writer.WriteStartElement("metadataTypes", ns);
                writer.WriteAttributeString("count", Text(_typeNames.Count - _loadedTypes));
                for (int i = _loadedTypes; i < _typeNames.Count; i++)
                    WriteType(writer, ns, _typeNames[i]);
                writer.WriteEndElement();
                typesPending = false;
            }

            if (beforeRank > 4)
            {
                if (dynamicPending)
                    WriteFuture(writer, ns, DynamicArrayType, _loadedDynamicBlocks);
                if (richPending)
                    WriteFuture(writer, ns, RichValueType, _loadedRichValueBlocks);
                dynamicPending = richPending = false;
            }

            if (cellPending && beforeRank > 5)
            {
                WriteRecords(writer, ns, "cellMetadata", _cellRecords, _loadedCellRecords);
                cellPending = false;
            }

            if (valuePending && beforeRank > 6)
            {
                WriteRecords(writer, ns, "valueMetadata", _valueRecords, _loadedValueRecords);
                valuePending = false;
            }
        }

        if (!xml.IsEmptyElement)
        {
            xml.Read();
            while (xml.NodeType != XmlNodeType.EndElement && !xml.EOF)
            {
                if (xml.NodeType != XmlNodeType.Element)
                {
                    xml.Read();
                    continue;
                }

                int rank = xml.LocalName switch
                {
                    "metadataTypes" => 1,
                    "metadataStrings" => 2,
                    "mdxMetadata" => 3,
                    "futureMetadata" => 4,
                    "cellMetadata" => 5,
                    "valueMetadata" => 6,
                    _ => 7,
                };
                Flush(rank);

                switch (xml.LocalName)
                {
                    case "metadataTypes" when typesPending:
                        CopyWithAdditions(writer, xml, _typeNames.Count, () =>
                        {
                            for (int i = _loadedTypes; i < _typeNames.Count; i++)
                                WriteType(writer, ns, _typeNames[i]);
                        });
                        typesPending = false;
                        break;

                    case "futureMetadata" when dynamicPending && xml.GetAttribute("name") == DynamicArrayType:
                        CopyWithAdditions(writer, xml, _dynamicBlocks.Count, () =>
                            WriteBlocks(writer, ns, DynamicArrayType, _loadedDynamicBlocks));
                        dynamicPending = false;
                        break;

                    case "futureMetadata" when richPending && xml.GetAttribute("name") == RichValueType:
                        CopyWithAdditions(writer, xml, _richValueBlocks.Count, () =>
                            WriteBlocks(writer, ns, RichValueType, _loadedRichValueBlocks));
                        richPending = false;
                        break;

                    case "cellMetadata" when cellPending:
                        CopyWithAdditions(writer, xml, _cellRecords.Count, () =>
                            WriteRecordItems(writer, ns, _cellRecords, _loadedCellRecords));
                        cellPending = false;
                        break;

                    case "valueMetadata" when valuePending:
                        CopyWithAdditions(writer, xml, _valueRecords.Count, () =>
                            WriteRecordItems(writer, ns, _valueRecords, _loadedValueRecords));
                        valuePending = false;
                        break;

                    default:
                        writer.WriteNode(xml, defattr: false);
                        break;
                }
            }
        }

        Flush(int.MaxValue);
        writer.WriteEndElement();
    }

    /// <summary>
    /// Copies the list the reader stands on, with its <c>count</c> brought up to date and the
    /// additions written before its end tag. Leaves the reader on the following node.
    /// </summary>
    private static void CopyWithAdditions(XmlWriter writer, XmlReader xml, int count, Action writeAdditions)
    {
        bool empty = xml.IsEmptyElement;
        writer.WriteStartElement(xml.Prefix, xml.LocalName, xml.NamespaceURI);
        if (xml.MoveToFirstAttribute())
        {
            do
            {
                if (xml.Prefix.Length == 0 && xml.LocalName == "count")
                    continue;
                writer.WriteAttributeString(xml.Prefix, xml.LocalName, xml.NamespaceURI, xml.Value);
            }
            while (xml.MoveToNextAttribute());
            xml.MoveToElement();
        }

        writer.WriteAttributeString("count", Text(count));
        xml.Read();
        if (!empty)
        {
            while (xml.NodeType != XmlNodeType.EndElement && !xml.EOF)
            {
                if (xml.NodeType == XmlNodeType.Element)
                    writer.WriteNode(xml, defattr: false);
                else
                    xml.Read();
            }

            xml.Read();
        }

        writeAdditions();
        writer.WriteEndElement();
    }

    /// <summary>
    /// Writes a metadata type with the flags Excel writes for it. They say what happens to the
    /// mark when the cell is copied, pasted or shifted, and a reader that honours them expects
    /// exactly this set.
    /// </summary>
    private static void WriteType(XmlWriter writer, string ns, string name)
    {
        writer.WriteStartElement("metadataType", ns);
        writer.WriteAttributeString("name", name);
        writer.WriteAttributeString("minSupportedVersion", "120000");
        foreach (string flag in (ReadOnlySpan<string>)["copy", "pasteAll", "pasteValues", "merge", "splitFirst",
                     "rowColShift", "clearFormats", "clearComments", "assign", "coerce"])
        {
            writer.WriteAttributeString(flag, "1");
        }

        // Only cell metadata says so: a rich value belongs to the value, not to the cell.
        if (name == DynamicArrayType)
            writer.WriteAttributeString("cellMeta", "1");
        writer.WriteEndElement();
    }

    private void WriteFuture(XmlWriter writer, string ns, string name, int from)
    {
        int count = name == DynamicArrayType ? _dynamicBlocks.Count : _richValueBlocks.Count;
        if (count - from <= 0)
            return;

        writer.WriteStartElement("futureMetadata", ns);
        writer.WriteAttributeString("name", name);
        writer.WriteAttributeString("count", Text(count - from));
        WriteBlocks(writer, ns, name, from);
        writer.WriteEndElement();
    }

    private void WriteBlocks(XmlWriter writer, string ns, string name, int from)
    {
        bool dynamic = name == DynamicArrayType;
        int count = dynamic ? _dynamicBlocks.Count : _richValueBlocks.Count;
        for (int i = from; i < count; i++)
        {
            writer.WriteStartElement("bk", ns);
            writer.WriteStartElement("extLst", ns);
            writer.WriteStartElement("ext", ns);
            writer.WriteAttributeString("uri", dynamic ? DynamicArrayExtension : RichValueExtension);
            if (dynamic)
            {
                writer.WriteStartElement("xda", "dynamicArrayProperties", DynamicArrayNamespace);
                writer.WriteAttributeString("fDynamic", _dynamicBlocks[i] ? "1" : "0");
                writer.WriteAttributeString("fCollapsed", "0");
            }
            else
            {
                writer.WriteStartElement("xlrd", "rvb", RichDataNamespace);
                writer.WriteAttributeString("i", Text(_richValueBlocks[i]));
            }

            writer.WriteEndElement();
            writer.WriteEndElement();
            writer.WriteEndElement();
            writer.WriteEndElement();
        }
    }

    private static void WriteRecords(XmlWriter writer, string ns, string name, List<Record> records, int from)
    {
        if (records.Count - from <= 0)
            return;

        writer.WriteStartElement(name, ns);
        writer.WriteAttributeString("count", Text(records.Count - from));
        WriteRecordItems(writer, ns, records, from);
        writer.WriteEndElement();
    }

    private static void WriteRecordItems(XmlWriter writer, string ns, List<Record> records, int from)
    {
        for (int i = from; i < records.Count; i++)
        {
            writer.WriteStartElement("bk", ns);
            writer.WriteStartElement("rc", ns);
            writer.WriteAttributeString("t", Text(records[i].Type));
            writer.WriteAttributeString("v", Text(records[i].Value));
            writer.WriteEndElement();
            writer.WriteEndElement();
        }
    }

    private static string Text(int value) => value.ToString(CultureInfo.InvariantCulture);
}
