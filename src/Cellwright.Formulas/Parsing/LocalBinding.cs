namespace Cellwright.Formulas.Parsing;

/// <summary>A name <c>LET</c> or <c>LAMBDA</c> has introduced, while the parser is in its scope.</summary>
/// <param name="Name">The name itself, without the prefix of a file.</param>
/// <param name="Slot">The local slot that holds its value.</param>
/// <param name="IsPrefixed">
/// Whether the text introduced it as <c>_xlpm.name</c>. A file does, and may then use the bare
/// word beside it for something else, such as the column of the same letters.
/// </param>
internal readonly record struct LocalBinding(string Name, int Slot, bool IsPrefixed)
{
    /// <summary>Whether a word in the formula, prefixed or not, is this name.</summary>
    public bool IsNamedBy(ReadOnlySpan<char> word)
    {
        ReadOnlySpan<char> bare = FormulaLocals.WithoutPrefix(word, FormulaLocals.Prefix);
        return (bare.Length < word.Length || !IsPrefixed) && bare.Equals(Name, StringComparison.OrdinalIgnoreCase);
    }
}
