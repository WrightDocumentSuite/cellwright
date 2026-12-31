using System.Buffers.Binary;
using Inkwright.Fonts;

namespace Cellwright.Pdf.Fonts;

/// <summary>
/// How far one line of a font reaches above and below its baseline, in ems, by the figures Excel
/// goes by.
/// </summary>
/// <remarks>
/// Those are the Windows figures of the <c>OS/2</c> table, not the ones of <c>hhea</c> that a PDF
/// states: for Calibri they make a line 1.22 em tall rather than 1. Where the font asks for a gap
/// between lines that the Windows figures do not cover yet, Windows adds the rest above the line.
/// </remarks>
/// <param name="Above">Above the baseline.</param>
/// <param name="Below">Below it.</param>
internal readonly record struct LineMetrics(double Above, double Below)
{
    /// <summary>The metrics of a font.</summary>
    /// <param name="font">The font a line is set in.</param>
    public static LineMetrics Of(PdfFont font) =>
        font is EmbeddedTrueTypeFont embedded ? Of(embedded.Program) : BuiltIn(font.BaseFont);

    private static LineMetrics Of(TrueTypeFont font)
    {
        // The table itself: the ascent the font program reports may be the typographic one.
        ReadOnlySpan<byte> hhea = font.GetTable("hhea");
        double above = 0, below = 0, gap = 0;
        if (hhea.Length >= 10)
        {
            above = BinaryPrimitives.ReadInt16BigEndian(hhea[4..]);
            below = -BinaryPrimitives.ReadInt16BigEndian(hhea[6..]);
            gap = BinaryPrimitives.ReadInt16BigEndian(hhea[8..]);
        }

        ReadOnlySpan<byte> os2 = font.GetTable("OS/2");
        if (os2.Length >= 78)
        {
            int windowsAscent = BinaryPrimitives.ReadUInt16BigEndian(os2[74..]);
            int windowsDescent = BinaryPrimitives.ReadUInt16BigEndian(os2[76..]);
            if (windowsAscent + windowsDescent > 0)
            {
                gap = Math.Max(0, gap - (windowsAscent + windowsDescent - (above + below)));
                above = windowsAscent + gap;
                below = windowsDescent + Math.Max(0, windowsAscent - font.UnitsPerEm);
            }
        }

        // A font that states nothing usable still needs lines that do not fall on each other.
        return above + below > 0
            ? new LineMetrics(above / font.UnitsPerEm, below / font.UnitsPerEm)
            : BuiltIn("Helvetica");
    }

    /// <summary>
    /// The fonts every reader carries have no file to ask, so a line of theirs is as tall as one of
    /// the Windows font each stands for.
    /// </summary>
    private static LineMetrics BuiltIn(string name) => name switch
    {
        _ when name.StartsWith("Times", StringComparison.Ordinal) => new(0.934, 0.216),
        _ when name.StartsWith("Courier", StringComparison.Ordinal) => new(0.833, 0.300),
        "Symbol" => new(1.005, 0.225),
        "ZapfDingbats" => new(0.899, 0.211),
        _ => new(0.938, 0.212),
    };
}
