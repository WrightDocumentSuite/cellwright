using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;

namespace Cellwright.Formulas.Patterns;

/// <summary>
/// What Unicode says about every character, in the edition that Excel's regular expressions are
/// built with. The tables are those of PCRE2, packed by <c>eng/unicode/generate.py</c>.
/// </summary>
/// <remarks>
/// The runtime has such tables too, but they grow with each release of .NET. A character that is
/// a letter here and not yet one in Excel would give two answers to one formula.
/// </remarks>
internal static class UnicodeData
{
    /// <summary>One more than the greatest code point.</summary>
    public const int CodePoints = 0x110000;

    private const int BlockBits = 7;
    private const int BlockSize = 1 << BlockBits;

    // One entry per record; every character belongs to one of them.
    private static readonly byte[] Scripts;
    private static readonly byte[] Types;
    private static readonly byte[] Breaks;
    private static readonly byte[] CaseSets;
    private static readonly int[] OtherCases;
    private static readonly int[] ScriptExtensions;
    private static readonly byte[] BidiClasses;
    private static readonly int[] BooleanProperties;

    private static readonly int[] Stage1;
    private static readonly int[] Stage2;

    private static readonly int[] CaselessMembers;
    private static readonly int[] ScriptWords;
    private static readonly int[] BooleanWords;
    private static readonly Dictionary<string, (PropertyKind Kind, int Value)> Names;

    /// <summary>The case set of <c>i</c> and the dotted <c>İ</c> in Turkish.</summary>
    public static readonly int TurkishDotted;

    /// <summary>The case set of the dotless <c>ı</c> and <c>I</c> in Turkish.</summary>
    public static readonly int TurkishDotless;

    /// <summary>The nine of every set of decimal digits, ascending.</summary>
    public static readonly int[] Nines;

    static UnicodeData()
    {
        byte[] data = Unpack();
        int position = 0;

        Scripts = ReadBytes();
        Types = ReadBytes();
        Breaks = ReadBytes();
        CaseSets = ReadBytes();
        OtherCases = ReadNumbers(4);
        ScriptExtensions = ReadNumbers(2);
        BidiClasses = ReadBytes();
        BooleanProperties = ReadNumbers(2);
        Stage1 = ReadNumbers(2);
        Stage2 = ReadNumbers(2);
        CaselessMembers = ReadNumbers(4);
        TurkishDotted = ReadNumber();
        TurkishDotless = TurkishDotted + 3;
        Nines = ReadNumbers(4);
        ScriptWords = ReadNumbers(4);
        BooleanWords = ReadNumbers(4);

        int count = ReadNumber();
        Names = new Dictionary<string, (PropertyKind, int)>(count, StringComparer.Ordinal);
        for (int i = 0; i < count; i++)
        {
            int length = data.AsSpan(position).IndexOf((byte)0);
            string name = Encoding.ASCII.GetString(data, position, length);
            position += length + 1;
            Names.Add(name, ((PropertyKind)data[position], data[position + 1]));
            position += 2;
        }

        int ReadNumber()
        {
            int value = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(position));
            position += sizeof(int);
            return value;
        }

        byte[] ReadBytes()
        {
            int length = ReadNumber();
            byte[] values = data.AsSpan(position, length).ToArray();
            position += length;
            return values;
        }

        int[] ReadNumbers(int size)
        {
            int[] values = new int[ReadNumber()];
            for (int i = 0; i < values.Length; i++)
            {
                values[i] = size == sizeof(int)
                    ? BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(position))
                    : BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(position));
                position += size;
            }

            return values;
        }
    }

    /// <summary>Finds what a name in <c>\p{…}</c> stands for; the name is in lower case, without blanks.</summary>
    public static bool TryFindName(string name, out PropertyKind kind, out int value)
    {
        bool found = Names.TryGetValue(name, out (PropertyKind Kind, int Value) entry);
        (kind, value) = entry;
        return found;
    }

    public static CharacterType TypeOf(int character) => (CharacterType)Types[RecordOf(character)];

    public static GraphemeBreak BreakOf(int character) => (GraphemeBreak)Breaks[RecordOf(character)];

    public static int ScriptOf(int character) => Scripts[RecordOf(character)];

    /// <summary>The bits of the scripts that share the character, beyond its own.</summary>
    public static ReadOnlySpan<int> ScriptExtensionsOf(int character) =>
        ScriptWords.AsSpan(ScriptExtensions[RecordOf(character)], ScriptWordCount);

    /// <summary>How many words of bits a set of scripts takes.</summary>
    public const int ScriptWordCount = 4;

    /// <summary>The same letter in the other case, or the character itself.</summary>
    public static int OtherCaseOf(int character) => character + OtherCases[RecordOf(character)];

    /// <summary>Which set of more than two characters that differ in case only the character is in; 0 for none.</summary>
    public static int CaseSetOf(int character) => CaseSets[RecordOf(character)];

    /// <summary>The characters of such a set, ascending.</summary>
    public static ReadOnlySpan<int> CaseSet(int set)
    {
        ReadOnlySpan<int> members = CaselessMembers.AsSpan(set);
        return members[..members.IndexOf(-1)];
    }

    /// <summary>The characters that have a property which goes by the tables alone.</summary>
    public static CharSet Select(PropertyKind kind, int value)
    {
        bool[] chosen = new bool[Types.Length];
        for (int record = 0; record < chosen.Length; record++)
            chosen[record] = Has(record, kind, value);

        List<int> bounds = [];
        bool inside = false;
        for (int block = 0; block < Stage1.Length; block++)
        {
            ReadOnlySpan<int> records = Stage2.AsSpan(Stage1[block] << BlockBits, BlockSize);
            for (int i = 0; i < records.Length; i++)
            {
                if (chosen[records[i]] != inside)
                {
                    bounds.Add((block << BlockBits) + i);
                    inside = !inside;
                }
            }
        }

        if (inside)
            bounds.Add(CodePoints);
        return new CharSet([.. bounds]);
    }

    private static bool Has(int record, PropertyKind kind, int value)
    {
        CharacterType type = (CharacterType)Types[record];
        return kind switch
        {
            PropertyKind.CasedLetter => type is CharacterType.Lu or CharacterType.Ll or CharacterType.Lt,
            PropertyKind.Category => (int)CategoryOf(type) == value,
            PropertyKind.Type => (int)type == value,
            PropertyKind.Script => Scripts[record] == value,
            PropertyKind.ScriptExtension =>
                Scripts[record] == value || HasBit(ScriptWords, ScriptExtensions[record], ScriptWordCount, value),
            PropertyKind.BidiClass => BidiClasses[record] == value,
            PropertyKind.Boolean => HasBit(BooleanWords, BooleanProperties[record], 2, value),
            _ => throw new ArgumentOutOfRangeException(nameof(kind), kind, null),
        };
    }

    // Scripts that no character shares have numbers beyond the bits.
    private static bool HasBit(int[] words, int offset, int count, int bit) =>
        bit < count * 32 && (words[offset + (bit >> 5)] >>> (bit & 31) & 1) != 0;

    private static CharacterCategory CategoryOf(CharacterType type) => type switch
    {
        <= CharacterType.Cs => CharacterCategory.C,
        <= CharacterType.Lu => CharacterCategory.L,
        <= CharacterType.Mn => CharacterCategory.M,
        <= CharacterType.No => CharacterCategory.N,
        <= CharacterType.Ps => CharacterCategory.P,
        <= CharacterType.So => CharacterCategory.S,
        _ => CharacterCategory.Z,
    };

    private static int RecordOf(int character) =>
        Stage2[(Stage1[character >> BlockBits] << BlockBits) + (character & (BlockSize - 1))];

    private static byte[] Unpack()
    {
        using Stream packed = typeof(UnicodeData).Assembly
            .GetManifestResourceStream("Cellwright.Formulas.Patterns.UnicodeData.bin")!;
        using DeflateStream unpacked = new(packed, CompressionMode.Decompress);
        using MemoryStream data = new();
        unpacked.CopyTo(data);
        return data.ToArray();
    }
}

/// <summary>What a property of characters goes by; the numbers are those of the resource.</summary>
internal enum PropertyKind : byte
{
    CasedLetter = 0,
    Category = 1,
    Type = 2,
    Script = 3,
    ScriptExtension = 4,
    Alphanumeric = 5,
    Space = 6,
    PosixSpace = 7,
    Word = 8,
    UniversalName = 10,
    BidiClass = 11,
    Boolean = 12,
    Any = 13,
    PosixGraph = 14,
    PosixPrint = 15,
    PosixPunctuation = 16,
    PosixHexDigit = 17,
}

/// <summary>The first letter of a character's type.</summary>
internal enum CharacterCategory
{
    C, L, M, N, P, S, Z,
}

/// <summary>The types of characters, by the names that Unicode has for them.</summary>
internal enum CharacterType : byte
{
    Cc, Cf, Cn, Co, Cs,
    Ll, Lm, Lo, Lt, Lu,
    Mc, Me, Mn,
    Nd, Nl, No,
    Pc, Pd, Pe, Pf, Pi, Po, Ps,
    Sc, Sk, Sm, So,
    Zl, Zp, Zs,
}

/// <summary>What a character does where a cluster of characters ends.</summary>
internal enum GraphemeBreak : byte
{
    CarriageReturn, LineFeed, Control, Extend, Prepend, SpacingMark,
    L, V, T, LV, LVT, RegionalIndicator, Other, Joiner, Pictograph,
}
