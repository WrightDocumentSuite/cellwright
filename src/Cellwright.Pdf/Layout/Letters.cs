using System.Globalization;
using System.Text;

namespace Cellwright.Pdf.Layout;

/// <summary>Where text may be cut, and what is drawn for text that already was cut wrongly.</summary>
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

    /// <summary>
    /// The text with U+FFFD in place of every half of a surrogate pair. Cells do hold such halves:
    /// <c>MID</c> counts an emoji as two characters, so <c>=MID("😀",1,1)</c> is one. No font can be
    /// asked for it, and one such cell must not stop the whole workbook from printing.
    /// </summary>
    /// <param name="text">The text as the cell holds it.</param>
    public static string WellFormed(string text)
    {
        if (text.AsSpan().IndexOfAnyInRange('\uD800', '\uDFFF') < 0)
            return text;

        var whole = new StringBuilder(text.Length);
        foreach (Rune rune in text.EnumerateRunes())
            whole.Append(rune.ToString());

        return whole.ToString();
    }
}
