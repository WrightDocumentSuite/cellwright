using System.Globalization;

namespace Cellwright.Formulas.Engine;

/// <summary>
/// The order in which Excel walks the sheets while iterating circular references: by name,
/// alphabetically, whatever the tab order is.
/// </summary>
/// <remarks>
/// Measured in Excel: case is ignored (<c>a</c> before <c>Z</c>), accented letters sort with
/// their base letter (<c>é</c> before <c>f</c>), a space sorts before letters, digits compare
/// one by one (<c>a10</c> before <c>a9</c>), Latin comes before Cyrillic, and a hyphen is
/// looked at only to break a tie (<c>ab</c> before <c>a-b</c>) — the word sort of the Windows
/// collation. Excel takes the collation from the user's locale; this comparison is the
/// invariant one, so it does not vary with the machine. Alphabets that order letters their own
/// way, such as Swedish <c>å</c> after <c>z</c>, are the difference.
/// </remarks>
internal static class SheetNameOrder
{
    private static readonly CompareInfo Invariant = CultureInfo.InvariantCulture.CompareInfo;

    /// <summary>Compares two sheet names the way the iteration order needs.</summary>
    public static int Compare(string left, string right)
    {
        // The hyphen and the apostrophe carry almost no weight in a word sort. The collation a
        // runtime ships may or may not agree, so they are taken out before it is asked.
        string leftWords = StripWordBreaks(left);
        string rightWords = StripWordBreaks(right);
        int byWords = Invariant.Compare(leftWords, rightWords, CompareOptions.IgnoreCase);
        if (byWords != 0)
            return byWords;

        // Equal but for the hyphens: the plainer name goes first.
        int byPunctuation = (left.Length - leftWords.Length).CompareTo(right.Length - rightWords.Length);
        return byPunctuation != 0 ? byPunctuation : string.Compare(left, right, StringComparison.OrdinalIgnoreCase);
    }

    private static string StripWordBreaks(string name) =>
        name.AsSpan().ContainsAny('-', '\'') ? name.Replace("-", string.Empty, StringComparison.Ordinal).Replace("'", string.Empty, StringComparison.Ordinal) : name;
}
