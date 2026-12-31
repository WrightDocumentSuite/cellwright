using System.Buffers.Binary;
using Inkwright.Fonts;

namespace Cellwright.Pdf.Fonts;

/// <summary>
/// How wide the digits of a font are in whole pixels, which is how Windows gives them to Excel.
/// </summary>
internal sealed class DigitMetrics
{
    /// <summary>The dots of the printer for which Excel lays out what it exports, per inch.</summary>
    public const double PrinterResolution = 600;

    private const double ScreenResolution = 96;
    private const double PointsPerInch = 72;

    private readonly TrueTypeFont? _program;
    private readonly double _width;

    /// <param name="font">The font.</param>
    public DigitMetrics(PdfFont font)
    {
        _program = (font as EmbeddedTrueTypeFont)?.Program;
        _width = Enumerable.Range('0', 10).Max(digit => _program is null
            ? font.Measure(((char)digit).ToString(), 1)
            : _program.GetAdvanceWidth(_program.GetGlyph(digit)) / (double)_program.UnitsPerEm);
    }

    private DigitMetrics(double width) => _width = width;

    /// <summary>
    /// The digits of a font that is not here: half an em, which is about right for most fonts and exact
    /// for Chinese, Japanese and Korean ones.
    /// </summary>
    public static DigitMetrics Unknown { get; } = new(0.5);

    /// <summary>The width of the widest digit on a screen at 100 %, in pixels.</summary>
    /// <param name="size">The size of the font, in points.</param>
    public int OnScreen(double size)
    {
        // The size is rounded first: 11 points are 15 pixels, and the digits belong to those.
        int em = Pixels(size * ScreenResolution / PointsPerInch);
        return Tuned(em) ?? Pixels(_width * em);
    }

    /// <summary>The width of the widest digit in print, in points.</summary>
    /// <param name="size">The size of the font, in points.</param>
    public double InPrint(double size) => ToDots(_width * SizeInPrint(size));

    /// <summary>The size a font is printed at: it has a whole number of dots too.</summary>
    /// <param name="size">The size, in points.</param>
    public static double SizeInPrint(double size) => ToDots(size);

    /// <summary>The nearest length of a whole number of dots, in points.</summary>
    /// <param name="points">The length, in points.</param>
    public static double ToDots(double points) =>
        Pixels(points * PrinterResolution / PointsPerInch) * PointsPerInch / PrinterResolution;

    private static int Pixels(double length) => Math.Max(1, (int)Math.Round(length, MidpointRounding.AwayFromZero));

    /// <summary>The width a font has chosen for its digits at a size, where it lists its choices or is known for one.</summary>
    private int? Tuned(int em)
    {
        if (_program is null)
            return null;

        // A record of the table is the size, the greatest width, and the widths of all glyphs.
        ReadOnlySpan<byte> table = _program.GetTable("hdmx");
        if (table.Length > 8)
        {
            int count = BinaryPrimitives.ReadUInt16BigEndian(table[2..]);
            long length = BinaryPrimitives.ReadUInt32BigEndian(table[4..]);
            for (int i = 0; i < count && length > 2 && 8 + ((i + 1) * length) <= table.Length; i++)
            {
                ReadOnlySpan<byte> record = table.Slice(8 + (int)(i * length), (int)length);
                if (record[0] != em)
                    continue;

                int widest = 0;
                for (int digit = '0'; digit <= '9'; digit++)
                {
                    int glyph = _program.GetGlyph(digit);
                    if (glyph + 2 < record.Length)
                        widest = Math.Max(widest, record[glyph + 2]);
                }

                return widest > 0 ? widest : null;
            }
        }

        // Calibri has no such table, and its instructions make the digit of 11 points, on which most
        // workbooks stand, 7 pixels wide and not the 7.6 of its outline. Carlito has the same widths.
        return em == 15 && _width is > 0.506 and < 0.508 ? 7 : null;
    }
}
