using System.Globalization;
using System.Text;
using Inkwright.Fonts;

namespace Cellwright.Pdf.Render;

/// <summary>The characters that were drawn and that no font has.</summary>
/// <remarks>
/// They print as empty boxes, and the page then looks finished while a word on it cannot be read. They
/// are gathered over the whole render because one line naming all of them is worth more than one line
/// naming the first.
/// </remarks>
internal sealed class GlyphGaps
{
    /// <summary>How many characters a warning spells out before it only counts them.</summary>
    private const int Shown = 8;

    private readonly Dictionary<PdfFont, SortedSet<int>> _missing = [];

    /// <summary>Notes what is missing from a piece of text about to be drawn.</summary>
    /// <param name="piece">The piece, with the font chosen for it.</param>
    public void Note(PdfTextPiece piece)
    {
        foreach (Rune rune in piece.Text.EnumerateRunes())
        {
            if (rune.Value == ' ' || piece.Font.Supports(rune.Value))
                continue;

            if (!_missing.TryGetValue(piece.Font, out SortedSet<int>? characters))
                _missing[piece.Font] = characters = [];

            characters.Add(rune.Value);
        }
    }

    /// <summary>Says what was missing, one warning for each font the text was set in.</summary>
    /// <param name="diagnostics">Where to say it.</param>
    public void Report(PdfExportDiagnostics diagnostics)
    {
        foreach ((PdfFont font, SortedSet<int> characters) in _missing)
        {
            (string one, string many) = font is Standard14PdfFont ? ("a question mark", "question marks") : ("an empty box", "empty boxes");
            var message = new StringBuilder()
                .Append(CultureInfo.InvariantCulture, $"No available font has a glyph for {characters.Count} ")
                .Append(characters.Count == 1 ? $"character of the text in '{font.BaseFont}', which prints as {one}: "
                    : $"characters of the text in '{font.BaseFont}', which print as {many}: ")
                .AppendJoin(", ", characters.Take(Shown).Select(Name));

            if (characters.Count > Shown)
                message.Append(", \u2026");

            diagnostics.Add(PdfExportWarningKind.ContentSkipped, message.Append('.').ToString(), font.BaseFont);
        }
    }

    private static string Name(int codePoint) =>
        string.Create(CultureInfo.InvariantCulture, $"U+{codePoint:X4}");
}
