using System.Globalization;
using System.Xml;
using Cellwright.Xml;

namespace Cellwright.Styles;

/// <summary>
/// The parts a table style formats (<c>ST_TableStyleType</c>, §18.18.77), the strongest first: where two of
/// them say something about the same cell or the same line, Excel follows the one that comes earlier here.
/// </summary>
internal enum TableStylePart
{
    LastHeaderCell,
    FirstHeaderCell,
    LastTotalCell,
    FirstTotalCell,
    HeaderRow,
    TotalRow,
    FirstColumn,
    LastColumn,
    FirstRowStripe,
    SecondRowStripe,
    FirstColumnStripe,
    SecondColumnStripe,
    WholeTable,
}

/// <summary>How a table style formats a table: a partial format for each part it speaks of (§18.8.83).</summary>
internal sealed class TableStyle
{
    /// <summary>How many parts there are.</summary>
    public const int PartCount = (int)TableStylePart.WholeTable + 1;

    /// <summary>The parts in the order the formats number them, with the names OOXML spells them by.</summary>
    private static readonly (string Name, TableStylePart Part)[] Parts =
    [
        ("wholeTable", TableStylePart.WholeTable),
        ("headerRow", TableStylePart.HeaderRow),
        ("totalRow", TableStylePart.TotalRow),
        ("firstColumn", TableStylePart.FirstColumn),
        ("lastColumn", TableStylePart.LastColumn),
        ("firstRowStripe", TableStylePart.FirstRowStripe),
        ("secondRowStripe", TableStylePart.SecondRowStripe),
        ("firstColumnStripe", TableStylePart.FirstColumnStripe),
        ("secondColumnStripe", TableStylePart.SecondColumnStripe),
        ("firstHeaderCell", TableStylePart.FirstHeaderCell),
        ("lastHeaderCell", TableStylePart.LastHeaderCell),
        ("firstTotalCell", TableStylePart.FirstTotalCell),
        ("lastTotalCell", TableStylePart.LastTotalCell),
    ];

    private readonly DifferentialStyle?[] _formats = new DifferentialStyle?[PartCount];
    private readonly int[] _sizes = new int[PartCount];

    /// <summary>The format of a part, or <see langword="null"/> when the style leaves the part alone.</summary>
    public DifferentialStyle? this[TableStylePart part]
    {
        get => _formats[(int)part];
        init => _formats[(int)part] = value;
    }

    /// <summary>How many rows or columns one stripe takes. A stripe the style does not mention takes one.</summary>
    public int StripeSize(TableStylePart stripe) => Math.Clamp(_sizes[(int)stripe], 1, SheetLimits.MaxRow);

    /// <summary>
    /// Finds the style a table names: one of the workbook's own, or one of the sixty built into Excel, which
    /// a file only names and never states.
    /// </summary>
    public static TableStyle? Find(Workbook workbook, string? name)
    {
        if (string.IsNullOrEmpty(name))
            return null;

        return workbook.LoadedTableStyles.TryGetValue(name, out TableStyle? own) ? own : BuiltInTableStyles.Find(name);
    }

    /// <summary>Puts a style together from what a file says about its parts.</summary>
    /// <param name="elements">
    /// The parts by their number, the sizes of stripes and the indexes of partial formats. A style of pivot
    /// tables has parts that no table has, and those are left out.
    /// </param>
    /// <param name="formats">The partial formats of the file.</param>
    public static TableStyle From(
        IEnumerable<(int Part, int Size, int Format)> elements, IReadOnlyList<DifferentialStyle> formats)
    {
        var style = new TableStyle();
        foreach ((int number, int size, int format) in elements)
        {
            if ((uint)number >= (uint)Parts.Length)
                continue;

            TableStylePart part = Parts[number].Part;
            style._sizes[(int)part] = size;
            if ((uint)format < (uint)formats.Count)
                style._formats[(int)part] = formats[format];
        }

        return style;
    }

    /// <summary>Reads the <c>tableStyles</c> element of a styles part.</summary>
    /// <param name="markup">The element, or <see langword="null"/> when the part has none.</param>
    /// <param name="formats">The partial formats of the same part.</param>
    public static IReadOnlyDictionary<string, TableStyle> Read(string? markup, IReadOnlyList<DifferentialStyle> formats)
    {
        Dictionary<string, TableStyle> styles = new(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrEmpty(markup))
            return styles;

        try
        {
            using var xml = XmlReader.Create(new StringReader(markup), XmlDefaults.ReaderSettings);
            string? name = null;
            List<(int, int, int)> elements = [];
            while (xml.Read())
            {
                if (xml.NodeType != XmlNodeType.Element)
                    continue;

                if (xml.LocalName == "tableStyle")
                {
                    Keep();
                    name = xml.GetAttribute("name");
                }
                else if (xml.LocalName == "tableStyleElement")
                {
                    string? type = xml.GetAttribute("type");
                    int part = Array.FindIndex(Parts, known => known.Name == type);
                    elements.Add((part, Number(xml, "size", 1), Number(xml, "dxfId", -1)));
                }
            }

            Keep();

            void Keep()
            {
                if (!string.IsNullOrEmpty(name))
                    styles.TryAdd(name, From(elements, formats));
                elements.Clear();
            }
        }
        catch (XmlException)
        {
            // The markup is written back as it is; only what it says about printing is lost.
        }

        return styles;
    }

    private static int Number(XmlReader xml, string name, int missing) =>
        int.TryParse(xml.GetAttribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : missing;
}
