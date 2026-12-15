using System.Globalization;
using System.Text;
using System.Xml;
using Cellwright.Model;
using Cellwright.Xml;

namespace Cellwright.Streaming;

/// <summary>
/// Reading and extending the <c>xl/richData</c> parts (MS-XLSX 2.3.6): the list of rich
/// values, the structures that give them their keys, and the arrays they refer to.
/// </summary>
/// <remarks>
/// Nothing here regenerates a loaded part. The values a workbook arrived with are somebody
/// else's data — stock quotes, geography records — and are kept byte for byte; saving only
/// ever appends, which is all a new error value needs.
/// </remarks>
internal static class RichValueParts
{
    public const string RelValues = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue";
    public const string RelStructures = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure";
    public const string RelTypes = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes";
    public const string RelArrays = "http://schemas.microsoft.com/office/2017/06/relationships/rdArray";

    public const string ContentTypeValues = "application/vnd.ms-excel.rdrichvalue+xml";
    public const string ContentTypeStructures = "application/vnd.ms-excel.rdrichvaluestructure+xml";
    public const string ContentTypeTypes = "application/vnd.ms-excel.rdrichvaluetypes+xml";

    public const string PartValues = "/xl/richData/rdrichvalue.xml";
    public const string PartStructures = "/xl/richData/rdrichvaluestructure.xml";
    public const string PartTypes = "/xl/richData/rdRichValueTypes.xml";

    private const string NsRichData = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

    /// <summary>Name of the structure every error value uses.</summary>
    public const string ErrorType = "_error";

    /// <summary>Reads the structures into the store.</summary>
    /// <exception cref="XmlException">The part is not well-formed.</exception>
    public static void ReadStructures(Stream stream, RichValueStore store)
    {
        using var xml = XmlReader.Create(stream, XmlDefaults.ReaderSettings);
        string? type = null;
        var keys = new List<string>();
        var keyTypes = new List<string>();
        while (xml.Read())
        {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "s")
            {
                type = xml.GetAttribute("t") ?? string.Empty;
                keys.Clear();
                keyTypes.Clear();
                if (xml.IsEmptyElement)
                {
                    store.Structures.Add(new RichStructure(type, [], []));
                    type = null;
                }
            }
            else if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "k" && type is not null)
            {
                keys.Add(xml.GetAttribute("n") ?? string.Empty);
                keyTypes.Add(xml.GetAttribute("t") ?? "d");
            }
            else if (xml.NodeType == XmlNodeType.EndElement && xml.LocalName == "s" && type is not null)
            {
                store.Structures.Add(new RichStructure(type, [.. keys], [.. keyTypes]));
                type = null;
            }
        }
    }

    /// <summary>Reads the values into the store.</summary>
    /// <exception cref="XmlException">The part is not well-formed.</exception>
    public static void ReadValues(Stream stream, RichValueStore store)
    {
        using var xml = XmlReader.Create(stream, XmlDefaults.ReaderSettings);
        var values = new List<string>();
        xml.MoveToContent();
        if (xml.IsEmptyElement)
            return;

        xml.Read();
        while (!xml.EOF && xml.NodeType != XmlNodeType.EndElement)
        {
            if (xml.NodeType != XmlNodeType.Element)
            {
                xml.Read();
                continue;
            }

            if (xml.LocalName != "rv")
            {
                xml.Skip();
                continue;
            }

            int structure = int.TryParse(xml.GetAttribute("s"), NumberStyles.None, CultureInfo.InvariantCulture, out int s) ? s : -1;
            values.Clear();
            string? fallback = null;
            string? fallbackType = null;
            if (xml.IsEmptyElement)
            {
                xml.Read();
            }
            else
            {
                xml.Read();
                while (!xml.EOF && xml.NodeType != XmlNodeType.EndElement)
                {
                    if (xml.NodeType != XmlNodeType.Element)
                    {
                        xml.Read();
                    }
                    else if (xml.LocalName == "v")
                    {
                        values.Add(xml.ReadElementContentAsString());
                    }
                    else if (xml.LocalName == "fb")
                    {
                        fallbackType = xml.GetAttribute("t");
                        fallback = xml.ReadElementContentAsString();
                    }
                    else
                    {
                        xml.Skip();
                    }
                }

                xml.Read();
            }

            store.Add(structure, [.. values], fallback, fallbackType);
        }
    }

    /// <summary>Reads the arrays into the store.</summary>
    /// <exception cref="XmlException">The part is not well-formed.</exception>
    public static void ReadArrays(Stream stream, RichValueStore store)
    {
        using var xml = XmlReader.Create(stream, XmlDefaults.ReaderSettings);
        var values = new List<string>();
        var types = new List<string>();
        xml.MoveToContent();
        if (xml.IsEmptyElement)
            return;

        xml.Read();
        while (!xml.EOF && xml.NodeType != XmlNodeType.EndElement)
        {
            if (xml.NodeType != XmlNodeType.Element)
            {
                xml.Read();
                continue;
            }

            if (xml.LocalName != "a")
            {
                xml.Skip();
                continue;
            }

            int rows = int.TryParse(xml.GetAttribute("r"), NumberStyles.None, CultureInfo.InvariantCulture, out int r) ? r : 0;
            int columns = int.TryParse(xml.GetAttribute("c"), NumberStyles.None, CultureInfo.InvariantCulture, out int c) ? c : 0;
            values.Clear();
            types.Clear();
            if (xml.IsEmptyElement)
            {
                xml.Read();
            }
            else
            {
                xml.Read();
                while (!xml.EOF && xml.NodeType != XmlNodeType.EndElement)
                {
                    if (xml.NodeType != XmlNodeType.Element)
                    {
                        xml.Read();
                    }
                    else if (xml.LocalName == "v")
                    {
                        types.Add(xml.GetAttribute("t") ?? "d");
                        values.Add(xml.ReadElementContentAsString());
                    }
                    else
                    {
                        xml.Skip();
                    }
                }

                xml.Read();
            }

            // The part gives the row count and leaves the columns to be worked out. A count
            // that does not divide the values evenly is somebody's mistake; the values are
            // then shown as one column rather than dropped.
            if (rows <= 0 || values.Count % rows != 0)
                rows = values.Count;
            if (columns <= 0 || rows * columns != values.Count)
                columns = rows == 0 ? 0 : values.Count / rows;
            store.Arrays.Add(new RichArrayData(rows, columns, [.. values], [.. types]));
        }
    }

    /// <summary>
    /// The values part with error values appended, or a new part holding just those.
    /// </summary>
    /// <param name="original">The loaded part, or <see langword="null"/>.</param>
    /// <param name="total">How many values the part holds once the additions are in.</param>
    /// <param name="added">Structure index and <c>errorType</c> of each value to append.</param>
    public static byte[] WriteValues(byte[]? original, int total, IReadOnlyList<(int Structure, int ErrorType)> added) =>
        Append(original, "rvData", total, writer =>
        {
            foreach ((int structure, int errorType) in added)
            {
                writer.WriteStartElement("rv", NsRichData);
                writer.WriteAttributeString("s", structure.ToString(CultureInfo.InvariantCulture));
                writer.WriteElementString("v", NsRichData, errorType.ToString(CultureInfo.InvariantCulture));

                // The subtype says why — which cell blocked a spill, say. Zero is "no detail".
                writer.WriteElementString("v", NsRichData, "0");
                writer.WriteEndElement();
            }
        });

    /// <summary>
    /// The structures part with the plain error structure appended, or a new part holding it.
    /// </summary>
    /// <param name="original">The loaded part, or <see langword="null"/>.</param>
    /// <param name="total">How many structures the part holds once the addition is in.</param>
    public static byte[] WriteStructures(byte[]? original, int total) =>
        Append(original, "rvStructures", total, writer =>
        {
            writer.WriteStartElement("s", NsRichData);
            writer.WriteAttributeString("t", ErrorType);
            foreach (string key in (ReadOnlySpan<string>)["errorType", "subType"])
            {
                writer.WriteStartElement("k", NsRichData);
                writer.WriteAttributeString("n", key);
                writer.WriteAttributeString("t", "i");
                writer.WriteEndElement();
            }

            writer.WriteEndElement();
        });

    /// <summary>
    /// The types part Excel writes beside every rich value list: which keys of a value are
    /// bookkeeping rather than content. The same text for every workbook.
    /// </summary>
    public static byte[] WriteTypes()
    {
        var text = new StringBuilder(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" +
            "<rvTypesInfo xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2\" " +
            "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x\" " +
            "xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><global><keyFlags>" +
            "<key name=\"_Self\"><flag name=\"ExcludeFromFile\" value=\"1\"/><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>");
        foreach (string key in (ReadOnlySpan<string>)["_DisplayString", "_Flags", "_Format", "_SubLabel", "_Attribution",
                     "_Icon", "_Display", "_CanonicalPropertyNames", "_ClassificationId"])
        {
            text.Append("<key name=\"").Append(key).Append("\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>");
        }

        text.Append("</keyFlags></global></rvTypesInfo>");
        return Encoding.UTF8.GetBytes(text.ToString());
    }

    /// <summary>
    /// Copies a list part node for node, brings its <c>count</c> up to date and writes the
    /// additions before the end tag. Without an original the list holds only the additions.
    /// </summary>
    private static byte[] Append(byte[]? original, string rootName, int total, Action<XmlWriter> writeAdditions)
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
            if (original is null)
            {
                writer.WriteStartElement(rootName, NsRichData);
                writer.WriteAttributeString("count", total.ToString(CultureInfo.InvariantCulture));
            }
            else
            {
                using var input = new MemoryStream(original, writable: false);
                using var xml = XmlReader.Create(input, XmlDefaults.ReaderSettings);
                xml.MoveToContent();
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

                writer.WriteAttributeString("count", total.ToString(CultureInfo.InvariantCulture));
                if (!empty)
                {
                    xml.Read();
                    while (!xml.EOF && xml.NodeType != XmlNodeType.EndElement)
                    {
                        if (xml.NodeType == XmlNodeType.Element)
                            writer.WriteNode(xml, defattr: false);
                        else
                            xml.Read();
                    }
                }
            }

            writeAdditions(writer);
            writer.WriteEndElement();
            writer.WriteEndDocument();
        }

        return output.ToArray();
    }
}
