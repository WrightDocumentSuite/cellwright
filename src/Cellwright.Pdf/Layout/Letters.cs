using System.Globalization;

namespace Cellwright.Pdf.Layout;

/// <summary>Where text may be cut.</summary>
/// <remarks>
/// A string counts UTF-16 units, and a reader sees letters: an emoji takes two units, a letter with
/// an accent may take two, a family emoji eleven. A line that ends in the middle of one would show
/// something the cell does not say, and half of a surrogate pair is no character at all.
/// </remarks>
internal static class Letters
{
    /// <summary>How many characters of the string the letter at an index takes, its marks included.</summary>
    /// <param name="text">The text.</param>
    /// <param name="index">Where the letter begins.</param>
    public static int LengthAt(string text, int index) => StringInfo.GetNextTextElementLength(text, index);

    /// <summary>The letters of the text, one after another.</summary>
    /// <param name="text">The text to walk.</param>
    public static IEnumerable<string> Of(string text)
    {
        for (int index = 0; index < text.Length;)
        {
            int length = LengthAt(text, index);
            yield return text.Substring(index, length);
            index += length;
        }
    }
}
