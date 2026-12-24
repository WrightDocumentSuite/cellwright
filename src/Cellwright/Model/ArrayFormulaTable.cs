using System.Collections;

namespace Cellwright.Model;

/// <summary>
/// The array formulas of a sheet that were entered with Ctrl+Shift+Enter: the first cell, which
/// holds the text, and the cells the formula fills. The others have values and no formula of
/// their own.
/// </summary>
/// <remarks>
/// An old workbook can have tens of thousands of them, nearly all over a single cell. The few over
/// several cells are listed a second time on their own, since every edit of the sheet has to find
/// out whether it lands in one of those.
/// </remarks>
internal sealed class ArrayFormulaTable : IEnumerable<KeyValuePair<CellRef, RangeRef>>
{
    private readonly Dictionary<CellRef, RangeRef> _all = [];
    private readonly Dictionary<CellRef, RangeRef> _overSeveral = [];

    public int Count => _all.Count;

    /// <summary>The cells filled by the formula in a first cell.</summary>
    public RangeRef this[CellRef first]
    {
        get => _all[first];
        set
        {
            _all[first] = value;
            if (value.CellCount > 1)
                _overSeveral[first] = value;
            else
                _overSeveral.Remove(first);
        }
    }

    public bool TryGetValue(CellRef first, out RangeRef range) => _all.TryGetValue(first, out range);

    public bool Remove(CellRef first)
    {
        _overSeveral.Remove(first);
        return _all.Remove(first);
    }

    public void Clear()
    {
        _all.Clear();
        _overSeveral.Clear();
    }

    /// <summary>The first cell of the array formula that fills a cell, or null. It fills itself.</summary>
    public CellRef? FirstCellOver(CellRef cell)
    {
        if (_all.ContainsKey(cell))
            return cell;

        foreach ((CellRef first, RangeRef range) in _overSeveral)
        {
            if (range.Contains(cell))
                return first;
        }

        return null;
    }

    public IEnumerator<KeyValuePair<CellRef, RangeRef>> GetEnumerator() => _all.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
