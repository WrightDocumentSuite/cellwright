using Cellwright.Styles;
using Inkwright;

namespace Cellwright.Pdf.Layout;

/// <summary>
/// What a cell shows and how: the text a number format renders, the colour that format may
/// override, and which way the text lines up in the cell.
/// </summary>
/// <param name="Text">
/// The characters the cell shows: none when it shows nothing, and <see langword="null"/> when it is filled
/// with hashes, for a number that does not fit or a date no calendar has.
/// </param>
/// <param name="Alignment">Where the text sits across the cell, already resolved from General.</param>
/// <param name="Color">The colour to draw it in, which a format section may have overridden.</param>
/// <param name="HasToFit">
/// Whether a value too wide for its column prints as hashes, where text spills or is clipped.
/// </param>
internal readonly record struct CellText(
    string? Text, HorizontalAlignment Alignment, PdfColor Color, bool HasToFit)
{
    /// <summary>Whether the cell shows nothing at all.</summary>
    public bool IsEmpty => Text is { Length: 0 };
}

/// <summary>Turns a cell's value and style into the text the page shows.</summary>
internal static class CellContent
{
    /// <summary>
    /// The colours a number format can name in brackets, which override the font's own
    /// (ISO/IEC 29500-1 §18.8.31). The eight names are the only ones a format may use;
    /// <c>[Color n]</c> indexes the legacy palette instead.
    /// </summary>
    private static readonly Dictionary<string, uint> NamedColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Black"] = 0x000000,
        ["White"] = 0xFFFFFF,
        ["Red"] = 0xFF0000,
        ["Green"] = 0x00B050,
        ["Blue"] = 0x0000FF,
        ["Yellow"] = 0xFFFF00,
        ["Magenta"] = 0xFF00FF,
        ["Cyan"] = 0x00FFFF,
    };

    /// <summary>Reads what a cell shows.</summary>
    /// <param name="context">The render in progress.</param>
    /// <param name="value">The cell's value.</param>
    /// <param name="style">The cell's style.</param>
    /// <param name="fallback">The colour the font would draw in.</param>
    /// <param name="placesBeside">
    /// How many digits the cell has room for beside a text, for a number without a format of its own.
    /// </param>
    public static CellText Of(
        PdfExportContext context, in CellValue value, CellStyle style, PdfColor fallback, Func<string, int> placesBeside)
    {
        ArgumentNullException.ThrowIfNull(style);

        if (value.IsBlank)
            return new CellText("", HorizontalAlignment.General, fallback, HasToFit: false);

        string? text = NumberFormatRenderer.FormatToFit(
            value, style.NumberFormat, context.Culture, context.Source.DateSystem, placesBeside);

        PdfColor color = SectionColor(style.NumberFormat, value, context.Source.DateSystem) is { } named
            ? PdfColor.FromRgb(named)
            : fallback;

        return new CellText(text, Resolve(style.Alignment.Horizontal, value), color, HasToFit(value));
    }

    /// <summary>
    /// Whether a value is shown whole or not at all, which is everything but text. It is not broken into
    /// lines either: a low row would show its first digits, and that is another number.
    /// </summary>
    /// <param name="value">The cell's value.</param>
    public static bool HasToFit(in CellValue value) => !value.IsBlank && !value.IsText;

    private static bool IsNumeric(in CellValue value) => value.IsNumber || value.IsDateTime || value.IsTimeSpan;

    /// <summary>
    /// Where the text sits when the style leaves it to the value: numbers and dates to the
    /// right, text to the left, and the values that are neither in the middle.
    /// </summary>
    private static HorizontalAlignment Resolve(HorizontalAlignment stated, in CellValue value)
    {
        if (stated != HorizontalAlignment.General)
            return stated;

        if (IsNumeric(value))
            return HorizontalAlignment.Right;

        return value.IsBoolean || value.IsError ? HorizontalAlignment.Center : HorizontalAlignment.Left;
    }

    /// <summary>
    /// The colour the section that rendered this value names, if it names one. The sections are
    /// picked the same way the renderer picks them, so the colour belongs to the text on show.
    /// </summary>
    private static uint? SectionColor(string code, in CellValue value, ExcelDateSystem dateSystem)
    {
        if (code.Length == 0 || code.IndexOf('[') < 0)
            return null;

        string[] sections = code.Split(';');
        int index = IsNumeric(value)
            ? NumericSection(sections.Length, value.ToSerialNumber(dateSystem))
            : Math.Min(3, sections.Length - 1);
        if (index < 0 || index >= sections.Length)
            return null;

        return Named(sections[index]);
    }

    private static int NumericSection(int count, double number) => count switch
    {
        1 => 0,
        2 => number < 0 ? 1 : 0,
        _ => number < 0 ? 1 : number == 0 ? 2 : 0,
    };

    /// <summary>The colour a section names in brackets, or null when it names none.</summary>
    private static uint? Named(string section)
    {
        int open = section.IndexOf('[');
        while (open >= 0)
        {
            int close = section.IndexOf(']', open);
            if (close < 0)
                return null;

            string inside = section[(open + 1)..close].Trim();
            if (NamedColors.TryGetValue(inside, out uint color))
                return color;

            if (inside.StartsWith("Color", StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(inside.AsSpan(5).Trim(), out int slot))
            {
                ExcelColor indexed = ExcelColor.FromIndexed(slot);
                return indexed.IsAuto ? null : indexed.Argb & 0x00FFFFFFu;
            }

            open = section.IndexOf('[', close);
        }

        return null;
    }
}
