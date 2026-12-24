namespace Cellwright.Xls.Writing;

/// <summary>
/// The tables the writer builds up front and every part of the write then indexes into: the
/// shared strings, the style table, the sheet list and the defined names.
/// </summary>
/// <remarks>
/// It exists because BIFF is written back to front: a formula names a sheet by its position in
/// a table that appears earlier in the file, so the sheets are written first and the tables grow
/// as they need them.
/// </remarks>
internal sealed class XlsWriteContext
{
    /// <summary>The number that stands for no sheet in particular in a link to the names.</summary>
    private const int AllNames = -2;

    private readonly Workbook _workbook;
    private readonly Action<WorkbookWarning> _warn;
    private readonly Dictionary<string, int> _sharedStrings = new(StringComparer.Ordinal);
    private readonly Dictionary<(string Text, string Markup, int DefaultFont), int> _sharedRichStrings = [];
    private readonly List<string> _sharedStringList = [];
    private readonly List<(ushort CharPos, ushort FontIndex)[]?> _sharedStringRuns = [];
    private readonly Dictionary<string, int> _sheets = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<(int First, int Last), int> _links = [];
    private readonly List<(int First, int Last)> _linkList = [];

    /// <summary>Creates the tables of a workbook that is about to be written.</summary>
    public XlsWriteContext(Workbook workbook, Action<WorkbookWarning> warn)
    {
        _workbook = workbook;
        _warn = warn;
        for (int i = 0; i < workbook.Sheets.Count; i++)
            _sheets[workbook.Sheets[i].Name] = i;
        Names = new NameTable(this);
    }

    /// <summary>The workbook being written.</summary>
    public Workbook Workbook => _workbook;

    /// <summary>The names of the file, those of the workbook and those of later functions.</summary>
    public NameTable Names { get; }

    /// <summary>
    /// The style table, for the parts of a sheet that need a palette slot of their own — a
    /// conditional formatting rule paints in colours no cell style names.
    /// </summary>
    public required StyleTable StyleTable { get; init; }

    /// <summary>Reports something the format cannot carry.</summary>
    public void Warn(WorkbookWarning warning) => _warn(warning);

    /// <summary>Total number of times a shared string was referenced, which the SST records.</summary>
    public int TotalStringReferences { get; private set; }

    /// <summary>The unique shared strings, in the order the SST will write them.</summary>
    public IReadOnlyList<string> SharedStrings => _sharedStringList;

    /// <summary>Character-formatting runs parallel to <see cref="SharedStrings"/>.</summary>
    public IReadOnlyList<(ushort CharPos, ushort FontIndex)[]?> SharedStringRuns => _sharedStringRuns;

    /// <summary>
    /// What the entries of the link table lead to, in order: the first and the last of a run of
    /// sheets, or <see cref="AllNames"/> twice.
    /// </summary>
    public IReadOnlyList<(int First, int Last)> Links => _linkList;

    /// <summary>Style handles mapped to XF indexes in the file's own table.</summary>
    public required IReadOnlyDictionary<int, int> XfByStyle { get; init; }

    /// <summary>Whether a style index carries a date or duration format, deciding how to write a value.</summary>
    public required IReadOnlyList<Styles.TemporalKind> TemporalByXf { get; init; }

    /// <summary>Interns a string into the shared table and returns its index.</summary>
    public int InternString(string text)
    {
        TotalStringReferences++;
        if (_sharedStrings.TryGetValue(text, out int index))
            return index;

        index = _sharedStringList.Count;
        _sharedStrings[text] = index;
        _sharedStringList.Add(text);
        _sharedStringRuns.Add(null);
        return index;
    }

    /// <summary>Interns a rich-text string and its formatting runs into the shared table.</summary>
    public int InternRichString(RichText richText, string markup, int defaultFontIndex)
    {
        TotalStringReferences++;
        string text = richText.Text;
        var key = (text, markup, defaultFontIndex);
        if (_sharedRichStrings.TryGetValue(key, out int index))
            return index;

        var runs = new List<(ushort CharPos, ushort FontIndex)>(richText.Count);
        int charPos = 0;
        foreach (RichTextRun run in richText)
        {
            if (run.Text.Length == 0)
                continue;

            int fontIndex = run.Font is { } font
                ? StyleTable.FontIndex(font)
                : defaultFontIndex;
            runs.Add(((ushort)charPos, (ushort)fontIndex));
            charPos += run.Text.Length;
        }

        index = _sharedStringList.Count;
        _sharedRichStrings[key] = index;
        _sharedStringList.Add(text);
        _sharedStringRuns.Add(runs.Count > 0 ? [.. runs] : null);
        return index;
    }

    /// <summary>Returns the XF index a style handle maps to, or the default format.</summary>
    public int XfFor(int styleIndex) => XfByStyle.TryGetValue(styleIndex, out int xf) ? xf : DefaultCellXf;

    /// <summary>Index of the first cell XF, which follows the fifteen style XFs Excel expects.</summary>
    public const int DefaultCellXf = 15;

    /// <summary>Whether an XF index formats its number as a date or a duration.</summary>
    public Styles.TemporalKind TemporalOf(int xfIndex) =>
        (uint)xfIndex < (uint)TemporalByXf.Count ? TemporalByXf[xfIndex] : Styles.TemporalKind.None;

    /// <summary>
    /// Returns the position in the link table of a run of sheets, given by its first and last
    /// name, adding an entry on first use. A formula naming another sheet points at this table
    /// rather than at the sheet directly. Nothing for a sheet that does not exist.
    /// </summary>
    public int? ExternSheetFor(string firstSheet, string lastSheet)
    {
        if (!_sheets.TryGetValue(firstSheet, out int first) || !_sheets.TryGetValue(lastSheet, out int last))
            return null;

        return LinkTo((Math.Min(first, last), Math.Max(first, last)));
    }

    /// <summary>
    /// Returns the position in the link table of the names of this workbook, the way to one that
    /// belongs to another sheet than the formula.
    /// </summary>
    public int ExternSheetForNames() => LinkTo((AllNames, AllNames));

    private int LinkTo((int First, int Last) target)
    {
        if (!_links.TryGetValue(target, out int index))
        {
            _links[target] = index = _linkList.Count;
            _linkList.Add(target);
        }

        return index;
    }

    /// <summary>
    /// The drawings the sheets created, in order. Notes live in a drawing, and the workbook-wide
    /// record that has to account for every shape is written after the sheets that made them.
    /// </summary>
    public IReadOnlyList<(int DrawingId, int ShapeCount)> Drawings => _drawings;

    private readonly List<(int DrawingId, int ShapeCount)> _drawings = [];

    /// <summary>Claims the next drawing id, which decides the range its shape ids come from.</summary>
    public int NextDrawingId() => _drawings.Count + 1;

    /// <summary>Records how many shapes a drawing ended up with.</summary>
    public void RegisterDrawing(int drawingId, int shapeCount) => _drawings.Add((drawingId, shapeCount));

    /// <summary>
    /// The images of the workbook's pictures, in store order. The store is workbook-wide while
    /// the shapes that use it are per-sheet, which is why it lives here: a sheet registers its
    /// images while being written, and the globals emit the store afterwards.
    /// </summary>
    public IReadOnlyList<(ReadOnlyMemory<byte> Content, PictureFormat Format, int References)> Blips => _blips;

    private readonly List<(ReadOnlyMemory<byte> Content, PictureFormat Format, int References)> _blips = [];
    private readonly Dictionary<int, int> _blipByHash = [];

    /// <summary>
    /// Places an image in the store, reusing the entry when the same bytes are already there,
    /// and returns its 1-based index — the value the shape's <c>pib</c> property carries.
    /// </summary>
    public int RegisterBlip(ReadOnlyMemory<byte> content, PictureFormat format)
    {
        // Content-hash dedup, the same idea the modern writer applies to image parts: ten
        // shapes of one logo cost one store entry with a reference count of ten.
        var hash = new HashCode();
        hash.AddBytes(content.Span);
        int key = hash.ToHashCode();

        if (_blipByHash.TryGetValue(key, out int index) &&
            _blips[index - 1].Content.Span.SequenceEqual(content.Span))
        {
            (ReadOnlyMemory<byte> stored, PictureFormat storedFormat, int references) = _blips[index - 1];
            _blips[index - 1] = (stored, storedFormat, references + 1);
            return index;
        }

        _blips.Add((content, format, 1));
        _blipByHash[key] = _blips.Count;
        return _blips.Count;
    }
}
