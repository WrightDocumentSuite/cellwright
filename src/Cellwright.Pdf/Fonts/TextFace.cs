using Inkwright.Fonts;

namespace Cellwright.Pdf.Fonts;

/// <summary>
/// The font text is set in, together with the fonts that draw what it lacks: an emoji in Calibri
/// comes from an emoji font, as it does in Excel. Measuring and drawing both cut the text here, so a
/// column is fitted to the letters that get printed.
/// </summary>
internal sealed class TextFace
{
    private readonly PdfFontFallback _fallback;
    private readonly IReadOnlyList<string> _lookAlikes;
    private readonly bool _coversAscii;

    /// <param name="font">The font the text is set in.</param>
    /// <param name="fallback">Where the other fonts come from, one for the whole document.</param>
    /// <param name="lookAlikes">
    /// The families to try first. The same list for the same family: what was found is kept by it.
    /// </param>
    internal TextFace(PdfFont font, PdfFontFallback fallback, IReadOnlyList<string> lookAlikes)
    {
        Font = font;
        _fallback = fallback;
        _lookAlikes = lookAlikes;
        _coversAscii = Enumerable.Range(' ', '~' - ' ' + 1).All(font.Supports);
    }

    /// <summary>The font the text is set in, which decides how tall its lines are.</summary>
    public PdfFont Font { get; }

    /// <summary>How wide a stretch of text is, every character in the font that draws it.</summary>
    /// <param name="text">The text to measure.</param>
    /// <param name="size">The size in points.</param>
    public double Measure(string text, double size)
    {
        // Most cells hold digits and Latin letters, and a dense sheet measures every one of them.
        if (_coversAscii && !text.AsSpan().ContainsAnyExceptInRange(' ', '~'))
            return Font.Measure(text, size);

        return _fallback.Measure(Font, text, size, _lookAlikes);
    }

    /// <summary>The text cut into pieces of one font each. There are none when it shows nothing.</summary>
    /// <param name="text">The text to draw.</param>
    public IReadOnlyList<PdfTextPiece> Pieces(string text) => _fallback.Split(Font, text, _lookAlikes);
}
