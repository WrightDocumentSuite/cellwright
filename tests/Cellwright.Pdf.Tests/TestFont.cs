using System.Buffers.Binary;
using System.Text;

namespace Cellwright.Pdf.Tests;

/// <summary>
/// Builds small TrueType fonts with exactly the characters a test names, so that tests about choosing
/// fonts give the same answer whatever is installed on the machine. Every character is the
/// same square.
/// </summary>
internal sealed class TestFont : IDisposable
{
    private readonly string _directory = Directory.CreateTempSubdirectory("cellwright-test-font-").FullName;

    /// <summary>Makes a font and registers it with the export under a family name.</summary>
    /// <param name="options">The options of the export.</param>
    /// <param name="family">The family it answers to; it calls itself the same without the spaces.</param>
    /// <param name="characters">The characters it has.</param>
    /// <param name="symbols">Whether it says that its codes are signs of its own, as Wingdings does.</param>
    /// <param name="width">How wide every character is, in units of 1/1000 em.</param>
    /// <param name="tuned">The size, in pixels, at which it lists a width for the screen, and that width.</param>
    /// <param name="lines">How tall its lines are; 900 above the baseline and 200 below when it is not said.</param>
    internal TestFont Install(
        PdfExportOptions options, string family, string characters, bool symbols = false, int width = 600,
        LineTables? lines = null, (int Em, int Digit)? tuned = null)
    {
        string path = Path.Combine(_directory, family + ".ttf");
        File.WriteAllBytes(path, Build(
            family.Replace(" ", string.Empty, StringComparison.Ordinal), characters, symbols, width, lines ?? new LineTables(900, 200, 0, 900, 200), tuned));
        options.FontFiles[family] = path;
        return this;
    }

    /// <summary>What a font says about the height of its lines, in units of 1/1000 em.</summary>
    /// <param name="Ascent">Above the baseline, in <c>hhea</c>.</param>
    /// <param name="Descent">Below it, in <c>hhea</c>.</param>
    /// <param name="Gap">Between lines, in <c>hhea</c>.</param>
    /// <param name="WindowsAscent">Above the baseline, in <c>OS/2</c>.</param>
    /// <param name="WindowsDescent">Below it, in <c>OS/2</c>.</param>
    internal sealed record LineTables(int Ascent, int Descent, int Gap, int WindowsAscent, int WindowsDescent)
    {
        /// <summary>The figures of the real Calibri.</summary>
        public static LineTables Calibri { get; } = new(750, 250, 221, 952, 269);

        /// <summary>The figures of the real Arial.</summary>
        public static LineTables Arial { get; } = new(905, 212, 33, 905, 212);
    }

    /// <inheritdoc />
    public void Dispose() => Directory.Delete(_directory, recursive: true);

    private static byte[] Build(
        string name, string characters, bool symbols, int width, LineTables lines, (int Em, int Digit)? tuned)
    {
        int[] codes = [.. characters.EnumerateRunes().Select(rune => rune.Value).Distinct().Order()];
        int glyphs = codes.Length + 1;
        byte[] square = Table(
            36, (0, 1), (2, 50), (6, 550), (8, 700), (10, 3), (14, 0x0101), (16, 0x0101), (18, 50), (20, 500), (24, -500), (30, 700));
        byte[] head = Table(54, (0, 1), (4, 1), (12, 0x5F0F), (14, 0x3CF5), (18, 1000), (36, 50), (40, 550), (42, 700), (46, 8), (50, 1));

        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal)
        {
            ["OS/2"] = Table(96, (4, 400), (6, 5), (68, 900), (70, -200), (74, lines.WindowsAscent), (76, lines.WindowsDescent), (88, 700)),
            ["cmap"] = CharacterMap(codes, symbols),
            ["glyf"] = Repeat(glyphs, _ => square),
            ["head"] = head,
            ["hhea"] = Table(36, (0, 1), (4, lines.Ascent), (6, -lines.Descent), (8, lines.Gap), (10, width), (34, glyphs)),
            ["hmtx"] = Repeat(glyphs, _ => Table(4, (0, width), (2, 50))),
            ["loca"] = Repeat(glyphs + 1, glyph => Long(glyph * square.Length)),
            ["maxp"] = Table(32, (0, 1), (4, glyphs), (6, 4), (8, 1), (14, 2)),
            ["name"] = Names(name),
            ["post"] = Table(32, (0, 3)),
        };

        // One record: the size, the greatest width and that of every glyph, made up to four bytes.
        if (tuned is (int em, int digit))
        {
            byte[] record = [(byte)em, (byte)digit, .. Enumerable.Repeat((byte)digit, glyphs), .. new byte[Padded(glyphs + 2) - glyphs - 2]];
            tables["hdmx"] = [.. Table(4, (2, 1)), .. Long(record.Length), .. record];
        }

        return Assemble(tables);
    }

    private static byte[] CharacterMap(int[] codes, bool symbols)
    {
        const int Header = 12;
        byte[] groups = Repeat(codes.Length, i => [.. Long(codes[i]), .. Long(codes[i]), .. Long(i + 1)]);

        return
        [
            .. Table(Header, (2, 1), (4, 3), (6, symbols ? 0 : 10), (10, Header)),
            .. Table(4, (0, 12)), .. Long(16 + groups.Length), .. Long(0), .. Long(codes.Length), .. groups,
        ];
    }

    private static byte[] Names(string name)
    {
        byte[] value = Encoding.BigEndianUnicode.GetBytes(name);
        return
        [
            .. Table(30, (2, 2), (4, 30), (6, 3), (8, 1), (10, 0x409), (12, 1), (14, value.Length),
                (18, 3), (20, 1), (22, 0x409), (24, 6), (26, value.Length)),
            .. value,
        ];
    }

    private static byte[] Assemble(SortedDictionary<string, byte[]> tables)
    {
        var font = new MemoryStream();
        int offset = 12 + (tables.Count * 16);

        font.Write(Long(0x00010000));
        font.Write(Table(8, (0, tables.Count), (2, 128), (4, 3), (6, (tables.Count * 16) - 128)));
        foreach ((string tag, byte[] data) in tables)
        {
            font.Write([.. Encoding.ASCII.GetBytes(tag), .. Long(0), .. Long(offset), .. Long(data.Length)]);
            offset += Padded(data.Length);
        }

        foreach (byte[] data in tables.Values)
            font.Write([.. data, .. new byte[Padded(data.Length) - data.Length]]);

        return font.ToArray();
    }

    private static int Padded(int length) => (length + 3) & ~3;

    private static byte[] Repeat(int count, Func<int, byte[]> part) => [.. Enumerable.Range(0, count).SelectMany(part)];

    /// <summary>A table of the given length with 16-bit values at the given offsets, and zeros between them.</summary>
    private static byte[] Table(int length, params (int Offset, int Value)[] fields)
    {
        byte[] table = new byte[length];
        foreach ((int offset, int value) in fields)
            BinaryPrimitives.WriteInt16BigEndian(table.AsSpan(offset), unchecked((short)value));

        return table;
    }

    private static byte[] Long(int value)
    {
        byte[] bytes = new byte[4];
        BinaryPrimitives.WriteInt32BigEndian(bytes, value);
        return bytes;
    }
}
