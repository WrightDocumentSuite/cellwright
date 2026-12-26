namespace Cellwright.Formulas.Patterns;

/// <summary>
/// The regular expressions that formulas have used. A pattern is read once however many cells have
/// it, and one with a mistake is remembered too.
/// </summary>
internal sealed class PatternCache
{
    /// <summary>How many are kept. A pattern can be put together anew in each cell.</summary>
    private const int MaxPatterns = 256;

    private readonly Dictionary<(string Text, bool IgnoresCase), Pattern?> _patterns = [];

    /// <summary>The pattern of a text, or <see langword="null"/> if the text is none.</summary>
    public Pattern? Find(string text, bool ignoreCase)
    {
        if (_patterns.TryGetValue((text, ignoreCase), out Pattern? pattern))
            return pattern;

        pattern = Pattern.TryCompile(text, ignoreCase);
        if (_patterns.Count == MaxPatterns)
            _patterns.Clear();
        _patterns.Add((text, ignoreCase), pattern);
        return pattern;
    }
}
