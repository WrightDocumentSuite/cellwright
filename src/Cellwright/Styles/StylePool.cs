using System.Runtime.InteropServices;

namespace Cellwright.Styles;

/// <summary>
/// Interns immutable <see cref="CellStyle"/> records into stable cell-format indexes.
/// Record value equality makes deduplication free. The first three entries are fixed:
/// default, date-time and duration formats used for automatic temporal styling.
/// </summary>
internal sealed class StylePool
{
    private readonly Dictionary<CellStyle, int> _index = [];
    private readonly List<CellStyle> _styles = [];
    private int _statedDefault;

    /// <summary>Index of the fixed style applied to date-time values without an explicit style.</summary>
    public const int DateTimeStyleIndex = 1;

    /// <summary>Index of the fixed style applied to duration values without an explicit style.</summary>
    public const int TimeSpanStyleIndex = 2;

    public StylePool() => StartFrom(CellStyle.Default);

    /// <summary>All interned styles; the list index is the cell-format index.</summary>
    public IReadOnlyList<CellStyle> Styles => _styles;

    /// <summary>
    /// Empties the pool and fills the fixed entries anew from the default format of a file that is
    /// being read, before any other style of the file gets an index. A cell without a style wears that
    /// format, and it need not be Calibri 11: a workbook may start from Arial 10 or Aptos Narrow.
    /// </summary>
    /// <param name="normal">The first cell format of the file.</param>
    public void StartFrom(CellStyle normal)
    {
        _index.Clear();
        _styles.Clear();
        _statedDefault = 0;

        // Added whatever they are: should the default format itself be a date, the indexes stay fixed.
        foreach (CellStyle style in (CellStyle[])
            [normal, normal with { NumberFormat = "m/d/yy h:mm" }, normal with { NumberFormat = "[h]:mm:ss" }]) // Builtin 22 and 46.
        {
            _index.TryAdd(style, _styles.Count);
            _styles.Add(style);
        }
    }

    /// <summary>
    /// Index of a second copy of the default format, for an empty cell that a file states with that
    /// format. Index zero means that nothing is there, while Excel counts such a cell as used.
    /// </summary>
    public int StatedDefaultIndex
    {
        get
        {
            if (_statedDefault == 0)
            {
                _statedDefault = _styles.Count;
                _styles.Add(_styles[0]);
            }

            return _statedDefault;
        }
    }

    /// <summary>Returns the stable index of the style, adding it on first use.</summary>
    public int Intern(CellStyle style)
    {
        ref int slot = ref CollectionsMarshal.GetValueRefOrAddDefault(_index, style, out bool exists);
        if (!exists)
        {
            slot = _styles.Count;
            _styles.Add(style);
        }

        return slot;
    }
}
