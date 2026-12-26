using System.Collections.Concurrent;

namespace Cellwright.Formulas.Patterns;

/// <summary>The sets of characters that a pattern can call by name, and what case does to a set.</summary>
internal static class CharacterClasses
{
    private static readonly ConcurrentDictionary<(PropertyKind Kind, int Value), CharSet> Properties = new();

    /// <summary>What <c>\h</c> matches.</summary>
    public static CharSet HorizontalSpace { get; } = new(
        0x09, 0x0A, 0x20, 0x21, 0xA0, 0xA1, 0x1680, 0x1681, 0x180E, 0x180F, 0x2000, 0x200B,
        0x202F, 0x2030, 0x205F, 0x2060, 0x3000, 0x3001);

    /// <summary>What <c>\v</c> matches.</summary>
    public static CharSet VerticalSpace { get; } = new(0x0A, 0x0E, 0x85, 0x86, 0x2028, 0x202A);

    public static CharSet AsciiDigit { get; } = CharSet.Between('0', '9');

    public static CharSet AsciiSpace { get; } = new(0x09, 0x0E, 0x20, 0x21);

    public static CharSet AsciiWord { get; } =
        new('0', '9' + 1, 'A', 'Z' + 1, '_', '_' + 1, 'a', 'z' + 1);

    public static CharSet Digit => Property(PropertyKind.Type, (int)CharacterType.Nd);

    public static CharSet Space => Property(PropertyKind.Space, 0);

    public static CharSet Word => Property(PropertyKind.Word, 0);

    /// <summary>The names between <c>[:</c> and <c>:]</c>, in the order of <see cref="PosixClass"/>.</summary>
    public static readonly string[] PosixNames =
    [
        "alpha", "lower", "upper", "alnum", "ascii", "blank", "cntrl", "digit", "graph", "print",
        "punct", "space", "word", "xdigit",
    ];

    /// <summary>The characters with a property of Unicode, or of the kinds that go beyond it.</summary>
    public static CharSet Property(PropertyKind kind, int value) =>
        Properties.GetOrAdd((kind, value), static key => Build(key.Kind, key.Value));

    /// <summary>A class of POSIX as the tables of Unicode have it.</summary>
    public static CharSet Posix(PosixClass name) => name switch
    {
        PosixClass.Alpha => Property(PropertyKind.Category, (int)CharacterCategory.L),
        PosixClass.Lower => Property(PropertyKind.Type, (int)CharacterType.Ll),
        PosixClass.Upper => Property(PropertyKind.Type, (int)CharacterType.Lu),
        PosixClass.Alnum => Property(PropertyKind.Alphanumeric, 0),
        PosixClass.Ascii => AsciiPosix(name),
        PosixClass.Blank => HorizontalSpace,
        PosixClass.Cntrl => Property(PropertyKind.Type, (int)CharacterType.Cc),
        PosixClass.Digit => Digit,
        PosixClass.Graph => Property(PropertyKind.PosixGraph, 0),
        PosixClass.Print => Property(PropertyKind.PosixPrint, 0),
        PosixClass.Punct => Property(PropertyKind.PosixPunctuation, 0),
        PosixClass.Space => Property(PropertyKind.PosixSpace, 0),
        PosixClass.Word => Word,
        PosixClass.XDigit => Property(PropertyKind.PosixHexDigit, 0),
        _ => throw new ArgumentOutOfRangeException(nameof(name), name, null),
    };

    /// <summary>A class of POSIX as far as ASCII goes.</summary>
    public static CharSet AsciiPosix(PosixClass name) => name switch
    {
        PosixClass.Alpha => new CharSet('A', 'Z' + 1, 'a', 'z' + 1),
        PosixClass.Lower => CharSet.Between('a', 'z'),
        PosixClass.Upper => CharSet.Between('A', 'Z'),
        PosixClass.Alnum => new CharSet('0', '9' + 1, 'A', 'Z' + 1, 'a', 'z' + 1),
        PosixClass.Ascii => CharSet.Between(0, 0x7F),
        PosixClass.Blank => new CharSet(0x09, 0x0A, 0x20, 0x21),
        PosixClass.Cntrl => new CharSet(0, 0x20, 0x7F, 0x80),
        PosixClass.Digit => AsciiDigit,
        PosixClass.Graph => CharSet.Between(0x21, 0x7E),
        PosixClass.Print => CharSet.Between(0x20, 0x7E),
        PosixClass.Punct => new CharSet('!', '0', ':', 'A', '[', 'a', '{', 0x7F),
        PosixClass.Space => AsciiSpace,
        PosixClass.Word => AsciiWord,
        PosixClass.XDigit => new CharSet('0', '9' + 1, 'A', 'F' + 1, 'a', 'f' + 1),
        _ => throw new ArgumentOutOfRangeException(nameof(name), name, null),
    };

    /// <summary>The characters that count as the same one when case does not matter, itself included.</summary>
    public static ReadOnlySpan<int> CaseVariants(int character, CaseRule rule, Span<int> buffer)
    {
        if (rule == CaseRule.Turkish && (character is 'i' or 'I' or 0x130 or 0x131))
        {
            return UnicodeData.CaseSet(character is 'i' or 0x130
                ? UnicodeData.TurkishDotted
                : UnicodeData.TurkishDotless);
        }

        int set = UnicodeData.CaseSetOf(character);
        if (set != 0 && !(rule == CaseRule.Restricted && UnicodeData.CaseSet(set)[0] < 128))
            return UnicodeData.CaseSet(set);

        buffer[0] = character;
        buffer[1] = UnicodeData.OtherCaseOf(character);
        return buffer[..(buffer[1] == character ? 1 : 2)];
    }

    /// <summary>The set with every character joined by those that differ from it in case only.</summary>
    public static CharSet IgnoreCase(CharSet set, CaseRule rule)
    {
        CharSetBuilder builder = new();
        builder.Add(set);
        Span<int> buffer = stackalloc int[2];
        foreach (int character in Cased.Characters)
        {
            if (!set.Contains(character))
                continue;
            foreach (int variant in CaseVariants(character, rule, buffer))
                builder.Add(variant);
        }

        return builder.ToSet();
    }

    private static CharSet Build(PropertyKind kind, int value)
    {
        switch (kind)
        {
            case PropertyKind.Any:
                return CharSet.All;

            case PropertyKind.Alphanumeric:
                return Category(CharacterCategory.L).Union(Category(CharacterCategory.N));

            case PropertyKind.Space:
            case PropertyKind.PosixSpace:
                return Category(CharacterCategory.Z).Union(HorizontalSpace).Union(VerticalSpace);

            case PropertyKind.Word:
                return Property(PropertyKind.Alphanumeric, 0)
                    .Union(Type(CharacterType.Mn))
                    .Union(Type(CharacterType.Pc));

            case PropertyKind.UniversalName:
                return new CharSet(
                    '$', '$' + 1, '@', '@' + 1, '`', '`' + 1, 0xA0, 0xD800, 0xE000, UnicodeData.CodePoints);

            case PropertyKind.PosixGraph:
                return Visible().Except(Category(CharacterCategory.Z)).Except(CharSet.Of(0x180E));

            case PropertyKind.PosixPrint:
                return Visible().Except(Type(CharacterType.Zl)).Except(Type(CharacterType.Zp));

            case PropertyKind.PosixPunctuation:
                return Category(CharacterCategory.P)
                    .Union(Category(CharacterCategory.S).Intersect(CharSet.Between(0, 0x7F)));

            case PropertyKind.PosixHexDigit:
                return new CharSet(
                    '0', '9' + 1, 'A', 'F' + 1, 'a', 'f' + 1,
                    0xFF10, 0xFF1A, 0xFF21, 0xFF27, 0xFF41, 0xFF47);

            default:
                return UnicodeData.Select(kind, value);
        }

        // Of the characters that only control, those that format leave a trace, except the few that set a direction.
        static CharSet Visible() =>
            Category(CharacterCategory.C).Negate()
                .Union(Type(CharacterType.Cf))
                .Except(new CharSet(0x061C, 0x061D, 0x2066, 0x206A));

        static CharSet Category(CharacterCategory category) => Property(PropertyKind.Category, (int)category);
        static CharSet Type(CharacterType type) => Property(PropertyKind.Type, (int)type);
    }

    /// <summary>The characters that have a partner in case, by any of the rules.</summary>
    private static class Cased
    {
        public static readonly int[] Characters = Find();

        private static int[] Find()
        {
            List<int> found = [];
            for (int character = 0; character < UnicodeData.CodePoints; character++)
            {
                if (UnicodeData.OtherCaseOf(character) != character || UnicodeData.CaseSetOf(character) != 0 ||
                    character is 0x130 or 0x131)
                {
                    found.Add(character);
                }
            }

            return [.. found];
        }
    }
}

/// <summary>The classes that POSIX has names for.</summary>
internal enum PosixClass
{
    Alpha, Lower, Upper, Alnum, Ascii, Blank, Cntrl, Digit, Graph, Print, Punct, Space, Word, XDigit,
}

/// <summary>Which characters count as the same one when case does not matter.</summary>
internal enum CaseRule
{
    /// <summary>Those that Unicode pairs.</summary>
    Unicode,

    /// <summary>Those, but no ASCII letter with one beyond ASCII, such as <c>k</c> with the Kelvin sign.</summary>
    Restricted,

    /// <summary>Those, but the dotted and the dotless i are two letters.</summary>
    Turkish,
}
