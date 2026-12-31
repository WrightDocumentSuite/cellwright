using System.Buffers.Binary;
using Cellwright.Styles;
using Cellwright.Xls.Biff;

namespace Cellwright.Xls.Writing;

/// <summary>
/// Writes a DXFN block — the formatting a conditional formatting rule paints over a cell that
/// matches (MS-XLS 2.5.95).
/// </summary>
/// <remarks>
/// A differential format is an override rather than a style, and the record says so twice: a
/// header flag per block saying whether the block is there at all, and, inside the blocks, a bit
/// per property saying whether that property means anything. The two run opposite ways: a set bit in
/// the header means the block follows, while a set bit inside means the property is left alone. Getting
/// that backwards produces a file that reads back as a rule which resets every property it never
/// mentioned. The bytes are the ones Excel writes for the same rule.
/// </remarks>
internal static class DifferentialFormatWriter
{
    /// <summary>Size of the font block, whatever of it is filled in.</summary>
    private const int FontBlockSize = 118;

    private const uint HasNumberFormat = 0x02000000;
    private const uint HasFont = 0x04000000;
    private const uint HasBorder = 0x10000000;
    private const uint HasPattern = 0x20000000;

    /// <summary>The bits that say a property is <em>not</em> part of the override, all of them.</summary>
    private const uint AllUnused = 0x803FFFFF;

    private const uint BorderLeftUnused = 0x00000400;
    private const uint BorderRightUnused = 0x00000800;
    private const uint BorderTopUnused = 0x00001000;
    private const uint BorderBottomUnused = 0x00002000;
    private const uint PatternUnused = 0x00010000;
    private const uint BackgroundUnused = 0x00040000;
    private const uint NumberFormatUnused = 0x00080000;

    /// <summary>What Excel sets in the second word: the block was zeroed before it was filled in.</summary>
    private const int ZeroInitialised = 0x8002;

    /// <summary>Writes the block for a rule's format, or an empty one when it has none.</summary>
    /// <param name="body">Where to write.</param>
    /// <param name="style">The format to write.</param>
    /// <param name="context">The write context, for the palette.</param>
    public static void Write(BiffWriter body, DifferentialStyle? style, XlsWriteContext context)
    {
        if (style is null || style.IsEmpty)
        {
            // A rule that paints nothing still needs a well-formed block saying so.
            body.AppendUInt32(0);
            body.AppendUInt16(0);
            return;
        }

        bool hasFont = style.Bold is not null || style.Italic is not null ||
            style.Underline is not null || style.Strikethrough is not null || !style.FontColor.IsAuto;
        bool hasBorder = style.Border is not null;
        bool hasFill = !style.FillColor.IsAuto;
        bool hasFormat = style.NumberFormat is not null;

        uint flags = AllUnused;
        if (hasFormat)
            flags = (flags | HasNumberFormat) & ~NumberFormatUnused;
        if (hasFont)
            flags |= HasFont;
        if (hasBorder)
            flags = (flags | HasBorder) & ~StatedEdges(style.Border!);

        // A rule paints with the background of its pattern, solid or not, where a cell paints with the
        // foreground. Excel shows a rule that states only the foreground in white.
        if (hasFill)
            flags = (flags | HasPattern) & ~(PatternUnused | BackgroundUnused);

        body.AppendUInt32(flags);

        // The low bit says the number format is a string rather than a builtin identifier, which
        // is the only form this writes: a code is what the model keeps.
        body.AppendUInt16(ZeroInitialised | (hasFormat ? 1 : 0));

        if (hasFormat)
            WriteNumberFormat(body, style.NumberFormat!);
        if (hasFont)
            WriteFont(body, style, context);
        if (hasBorder)
            WriteBorder(body, style.Border!, context);
        if (hasFill)
            WriteFill(body, style.FillColor, context);
    }

    /// <summary>Writes the number format: the size of the block, then the code inside it.</summary>
    private static void WriteNumberFormat(BiffWriter body, string code)
    {
        using var text = new BiffWriter(64);
        text.AppendUnicodeString(code);

        // The stated size counts the size field itself along with the string.
        body.AppendUInt16(text.Length + 2);
        body.Append(text.Written.Span);
    }

    /// <summary>
    /// Writes the 118-byte font block. Most of it is the family name and its padding, which a rule never
    /// overrides. What the rule leaves alone has to be said, not left at zero: a height of zero is a height,
    /// and Excel shows the text of the cell at that size, which is not at all.
    /// </summary>
    private static void WriteFont(BiffWriter body, DifferentialStyle style, XlsWriteContext context)
    {
        Span<byte> block = stackalloc byte[FontBlockSize];
        block.Clear();

        // Weight is a number rather than a flag: 700 is bold and 400 is not.
        BinaryPrimitives.WriteInt32LittleEndian(block[64..], -1);                                      // twpHeight
        BinaryPrimitives.WriteInt16LittleEndian(block[72..], style.Bold is bool bold ? (short)(bold ? 700 : 400) : (short)-1);
        BinaryPrimitives.WriteInt16LittleEndian(block[74..], -1);                                      // sss
        block[76] = style.Underline switch { true => 1, false => 0, null => 0xFF };

        // One bit for each toggle: in the first field what it is set to, in the second that it is left alone.
        uint set = 0;
        uint unused = uint.MaxValue;
        Toggle(0x00000002, style.Italic);
        Toggle(0x00000080, style.Strikethrough);
        if (style.Bold is not null)
            unused &= ~0x00000001u;
        if (style.Underline is not null)
            unused &= ~0x00000004u;
        BinaryPrimitives.WriteUInt32LittleEndian(block[68..], set);                                    // ts
        BinaryPrimitives.WriteUInt32LittleEndian(block[88..], unused);                                 // tsNinch

        // -1 is what the reader takes as "the rule leaves the colour alone".
        int color = style.FontColor.IsAuto ? -1 : context.StyleTable.ColorIndex(style.FontColor);
        BinaryPrimitives.WriteInt32LittleEndian(block[80..], color);                                   // icvFore

        BinaryPrimitives.WriteUInt32LittleEndian(block[92..], 1);                                      // fSssNinch
        BinaryPrimitives.WriteUInt32LittleEndian(block[96..], style.Underline is null ? 1u : 0u);      // fUlsNinch
        BinaryPrimitives.WriteUInt32LittleEndian(block[100..], style.Bold is null ? 1u : 0u);          // fBlsNinch
        BinaryPrimitives.WriteUInt32LittleEndian(block[104..], 1);
        BinaryPrimitives.WriteUInt16LittleEndian(block[116..], 1);                                     // iFnt

        body.Append(block);

        void Toggle(uint bit, bool? value)
        {
            if (value is not bool state)
                return;

            unused &= ~bit;
            if (state)
                set |= bit;
        }
    }

    private static void WriteBorder(BiffWriter body, BorderStyle border, XlsWriteContext context)
    {
        uint low = 0;
        low |= (uint)Line(border.Left.Line) & 0x0F;
        low |= ((uint)Line(border.Right.Line) & 0x0F) << 4;
        low |= ((uint)Line(border.Top.Line) & 0x0F) << 8;
        low |= ((uint)Line(border.Bottom.Line) & 0x0F) << 12;
        low |= ((uint)context.StyleTable.EdgeColor(border.Left) & 0x7F) << 16;
        low |= ((uint)context.StyleTable.EdgeColor(border.Right) & 0x7F) << 23;

        uint high = (uint)context.StyleTable.EdgeColor(border.Top) & 0x7F;
        high |= ((uint)context.StyleTable.EdgeColor(border.Bottom) & 0x7F) << 7;

        body.AppendUInt32(low);
        body.AppendUInt32(high);
    }

    /// <summary>The "unused" bits of the edges a border override does speak of.</summary>
    private static uint StatedEdges(BorderStyle border)
    {
        uint flags = 0;
        if (border.Left.Line != BorderLineStyle.None)
            flags |= BorderLeftUnused;
        if (border.Right.Line != BorderLineStyle.None)
            flags |= BorderRightUnused;
        if (border.Top.Line != BorderLineStyle.None)
            flags |= BorderTopUnused;
        if (border.Bottom.Line != BorderLineStyle.None)
            flags |= BorderBottomUnused;

        return flags;
    }

    /// <summary>Writes the fill: a solid pattern whose background is the colour the rule paints.</summary>
    private static void WriteFill(BiffWriter body, ExcelColor color, XlsWriteContext context)
    {
        const int SolidPattern = 1;

        body.AppendUInt16(SolidPattern << 10);
        body.AppendUInt16(StyleTable.WindowText | ((context.StyleTable.ColorIndex(color) & 0x7F) << 7));
    }

    private static int Line(BorderLineStyle style) => style switch
    {
        BorderLineStyle.Thin => 1,
        BorderLineStyle.Medium => 2,
        BorderLineStyle.Dashed => 3,
        BorderLineStyle.Dotted => 4,
        BorderLineStyle.Thick => 5,
        BorderLineStyle.Double => 6,
        BorderLineStyle.Hair => 7,
        BorderLineStyle.MediumDashed => 8,
        BorderLineStyle.DashDot => 9,
        BorderLineStyle.MediumDashDot => 10,
        BorderLineStyle.DashDotDot => 11,
        BorderLineStyle.MediumDashDotDot => 12,
        BorderLineStyle.SlantDashDot => 13,
        _ => 0,
    };
}
