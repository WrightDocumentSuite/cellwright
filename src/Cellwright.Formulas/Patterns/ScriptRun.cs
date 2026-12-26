namespace Cellwright.Formulas.Patterns;

/// <summary>
/// Tells whether a stretch of text is written in one script, as <c>(*script_run:…)</c> wants it: a
/// Cyrillic <c>а</c> among Latin letters is what it is meant to find.
/// </summary>
internal static class ScriptRun
{
    private const int BitsPerWord = 32;

    private static readonly int s_unknown = Find("unknown");
    private static readonly int s_inherited = Find("inherited");
    private static readonly int s_common = Find("common");
    private static readonly int s_han = Find("han");
    private static readonly int s_hiragana = Find("hiragana");
    private static readonly int s_katakana = Find("katakana");
    private static readonly int s_bopomofo = Find("bopomofo");
    private static readonly int s_hangul = Find("hangul");

    /// <summary>What the characters so far ask of the next one.</summary>
    private enum Need
    {
        Unset,

        /// <summary>One of the scripts that all of them share.</summary>
        Shared,

        // Han goes together with the scripts of Japanese, Chinese or Korean, but not with all at once.
        HanSoFar,
        Japanese,
        Chinese,
        Korean,
    }

    public static bool IsValid(ReadOnlySpan<char> text)
    {
        // One character is of one script, even of an unknown one.
        if (text.Length < 2 || (text.Length == 2 && char.IsHighSurrogate(text[0])))
            return true;

        Need need = Need.Unset;
        Span<uint> shared = stackalloc uint[256 / BitsPerWord];
        Span<uint> scripts = stackalloc uint[256 / BitsPerWord];
        int nine = -1;
        for (int i = 0; i < text.Length; i++)
        {
            int character = text[i];
            if (char.IsHighSurrogate(text[i]))
                character = char.ConvertToUtf32(text[i], text[++i]);

            int script = UnicodeData.ScriptOf(character);
            if (script == s_unknown)
                return false;

            ReadOnlySpan<int> extensions = UnicodeData.ScriptExtensionsOf(character);
            bool isCommon = script == s_common || script == s_inherited;
            if (!isCommon || extensions.ContainsAnyExcept(0))
            {
                scripts.Clear();
                for (int word = 0; word < extensions.Length; word++)
                    scripts[word] = (uint)extensions[word];
                if (!isCommon)
                    scripts[script / BitsPerWord] |= 1u << (script % BitsPerWord);
                if (!TryAdd(ref need, shared, scripts, script))
                    return false;
            }

            // All digits have to be of one set of ten.
            if (UnicodeData.TypeOf(character) == CharacterType.Nd)
            {
                int set = Array.BinarySearch(UnicodeData.Nines, character);
                set = Math.Min(set < 0 ? ~set : set, UnicodeData.Nines.Length - 1);
                if (nine >= 0 && nine != set)
                    return false;
                nine = set;
            }
        }

        return true;
    }

    private static bool TryAdd(ref Need need, Span<uint> shared, ReadOnlySpan<uint> scripts, int script)
    {
        switch (need)
        {
            case Need.Unset:
                need = NeedOf(script);
                if (need == Need.Shared)
                    scripts.CopyTo(shared);
                return true;

            case Need.Shared:
                bool overlaps = false;
                for (int word = 0; word < shared.Length; word++)
                    overlaps |= (shared[word] & scripts[word]) != 0;
                if (!overlaps)
                    return false;
                need = NeedOf(script);
                for (int word = 0; word < shared.Length && need == Need.Shared; word++)
                    shared[word] &= scripts[word];
                return true;

            case Need.HanSoFar when script == s_han:
                return true;

            case Need.HanSoFar:
                bool isBopomofo = Has(scripts, s_bopomofo);
                bool isHiragana = Has(scripts, s_hiragana);
                bool isKatakana = Has(scripts, s_katakana);
                bool isHangul = Has(scripts, s_hangul);
                if (!isBopomofo && !isHiragana && !isKatakana && !isHangul)
                    return false;
                if (isBopomofo && !isHiragana && !isKatakana && !isHangul)
                    need = Need.Chinese;
                else if (isHiragana && isKatakana && !isBopomofo && !isHangul)
                    need = Need.Japanese;
                return true;

            case Need.Japanese:
                return Has(scripts, s_han) || Has(scripts, s_hiragana) || Has(scripts, s_katakana);
            case Need.Chinese:
                return Has(scripts, s_han) || Has(scripts, s_bopomofo);
            default:
                return Has(scripts, s_han) || Has(scripts, s_hangul);
        }
    }

    private static Need NeedOf(int script) =>
        script == s_han ? Need.HanSoFar
        : script == s_hiragana || script == s_katakana ? Need.Japanese
        : script == s_bopomofo ? Need.Chinese
        : script == s_hangul ? Need.Korean
        : Need.Shared;

    private static bool Has(ReadOnlySpan<uint> scripts, int script) =>
        (scripts[script / BitsPerWord] >> (script % BitsPerWord) & 1) != 0;

    private static int Find(string name) => UnicodeData.TryFindName(name, out _, out int value)
        ? value
        : throw new InvalidOperationException(name);
}
