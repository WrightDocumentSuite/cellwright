namespace Cellwright.Formulas.Patterns;

/// <summary>A set of characters, as the places in the list of all of them where it begins and ends.</summary>
internal sealed class CharSet
{
    /// <summary>The first character that <see cref="Contains"/> does not answer from the bits.</summary>
    private const int Mapped = 256;

    // Ascending: the set holds what lies between the first and the second, the third and the fourth…
    private readonly int[] _bounds;
    private readonly ulong[] _bits = new ulong[Mapped / 64];

    public CharSet(params int[] bounds)
    {
        _bounds = bounds;
        for (int i = 0; i < bounds.Length; i += 2)
        {
            int end = Math.Min(bounds[i + 1], Mapped);
            for (int character = bounds[i]; character < end; character++)
                _bits[character >> 6] |= 1UL << character;
        }
    }

    public static CharSet Empty { get; } = new();

    public static CharSet All { get; } = new(0, UnicodeData.CodePoints);

    public bool IsEmpty => _bounds.Length == 0;

    public bool IsAll => _bounds is [0, UnicodeData.CodePoints];

    /// <summary>How many stretches of neighbours the set consists of.</summary>
    public int RangeCount => _bounds.Length / 2;

    /// <summary>The first and the last character of a stretch.</summary>
    public (int First, int Last) Range(int index) => (_bounds[index * 2], _bounds[index * 2 + 1] - 1);

    public static CharSet Of(params ReadOnlySpan<int> characters)
    {
        CharSetBuilder builder = new();
        foreach (int character in characters)
            builder.Add(character);
        return builder.ToSet();
    }

    public static CharSet Between(int first, int last) => new(first, last + 1);

    public bool Contains(int character)
    {
        if (character < Mapped)
            return (_bits[character >> 6] >> character & 1) != 0;

        int index = Array.BinarySearch(_bounds, character);
        return ((index >= 0 ? index + 1 : ~index) & 1) != 0;
    }

    public CharSet Union(CharSet other) => Combine(other, static (left, right) => left | right);

    public CharSet Intersect(CharSet other) => Combine(other, static (left, right) => left & right);

    public CharSet Except(CharSet other) => Combine(other, static (left, right) => left & !right);

    public CharSet ExceptBoth(CharSet other) => Combine(other, static (left, right) => left ^ right);

    /// <summary>Every character that is not in the set.</summary>
    public CharSet Negate()
    {
        if (IsEmpty)
            return All;

        int skip = _bounds[0] == 0 ? 1 : 0;
        int drop = _bounds[^1] == UnicodeData.CodePoints ? 1 : 0;
        int[] bounds = new int[_bounds.Length + 2 - 2 * skip - 2 * drop];
        int count = 0;
        if (skip == 0)
            bounds[count++] = 0;
        for (int i = skip; i < _bounds.Length - drop; i++)
            bounds[count++] = _bounds[i];
        if (drop == 0)
            bounds[count] = UnicodeData.CodePoints;
        return new CharSet(bounds);
    }

    /// <summary>Whether the sets have a character in common.</summary>
    public bool Overlaps(CharSet other)
    {
        int left = 0;
        int right = 0;
        while (left < _bounds.Length && right < other._bounds.Length)
        {
            if (_bounds[left + 1] <= other._bounds[right])
                left += 2;
            else if (other._bounds[right + 1] <= _bounds[left])
                right += 2;
            else
                return true;
        }

        return false;
    }

    private CharSet Combine(CharSet other, Func<bool, bool, bool> rule)
    {
        List<int> bounds = new(_bounds.Length + other._bounds.Length);
        int left = 0;
        int right = 0;
        bool inside = false;
        while (left < _bounds.Length || right < other._bounds.Length)
        {
            int at = Math.Min(
                left < _bounds.Length ? _bounds[left] : int.MaxValue,
                right < other._bounds.Length ? other._bounds[right] : int.MaxValue);
            if (left < _bounds.Length && _bounds[left] == at)
                left++;
            if (right < other._bounds.Length && other._bounds[right] == at)
                right++;
            if (rule((left & 1) != 0, (right & 1) != 0) != inside)
            {
                bounds.Add(at);
                inside = !inside;
            }
        }

        return new CharSet([.. bounds]);
    }
}

/// <summary>Collects characters and stretches of them, in any order, into one set.</summary>
internal sealed class CharSetBuilder
{
    private readonly List<(int First, int Last)> _ranges = [];
    private CharSet? _others;

    public void Add(int character) => Add(character, character);

    public void Add(int first, int last) => _ranges.Add((first, last));

    public void Add(CharSet set) => _others = _others is null ? set : _others.Union(set);

    public CharSet ToSet()
    {
        _ranges.Sort();
        List<int> bounds = [];
        foreach ((int first, int last) in _ranges)
        {
            if (bounds.Count > 0 && first <= bounds[^1])
                bounds[^1] = Math.Max(bounds[^1], last + 1);
            else
                bounds.AddRange([first, last + 1]);
        }

        CharSet set = bounds.Count == 0 ? CharSet.Empty : new CharSet([.. bounds]);
        return _others is null ? set : _others.Union(set);
    }
}
