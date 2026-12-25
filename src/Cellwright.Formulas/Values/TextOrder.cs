using System.Globalization;

namespace Cellwright.Formulas;

/// <summary>
/// The order Excel puts text in: spaces, punctuation, digits, then the letters of one alphabet
/// after the other, and not by the numbers the characters have.
/// </summary>
/// <remarks>
/// <para>
/// The letters decide first, and a text comes before any that goes on after the same beginning.
/// Where the letters are the same their accents decide, after them the width of the characters,
/// and only then hyphens and apostrophes, which are passed over until that point: <c>co-op</c>
/// stands between <c>coop</c> and <c>cop</c>. Upper and lower case are the same, and so are a
/// ligature and the two letters it is made of.
/// </para>
/// <para>
/// This is the word sort of Windows. Asking the system for it would give another order on every
/// platform and with every version of its tables, and a workbook has to calculate the same on
/// all of them. So the order is written down here as Excel answered it, character by character.
/// The tests hold it to the order Excel put a thousand strings in.
/// </para>
/// </remarks>
internal static class TextOrder
{
    /// <summary>What is looked at last, in the order it then counts in.</summary>
    private const string Breaks = "'＇-－−₋⁻‐‑‧⁃‒–—―〜〰";

    private const string Symbols =
        " \u00A0\t\n\v\f\r\u2000\u2002\u2001\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200A\u200B\u2028" +
        " \u202F⁕⁖⁘⁙⁚⁛!‼⁉\"⁍⁎#⁗⁔$⁒⁐%⁏⁌&⁋(₍⁽)₎⁾*ˉ⁑,.․/:;?⁇⁈@[⁅\\]⁆^ˆ_`ˋ{|}~¡¦¨¯´ˊ¸¿ǃˇ˘˙˚˛˜˝‖‗‘’‚‛“”„‟′″‶‴‷‵‸⁊‹⁓›‽‾‿¢£¤¥₱₠" +
        "₣₤₥₭₦₧₨₩₯₰₮₢€₡₲₳₴₵₪₫₹₺₶₷₸₻₼₽₾₿ː+₊⁺⁄<=₌⁼>±«»×÷ǀǁǂ§©¬®°µ¶·‥…†‡•‣‰‱※⁀⁁⁂⁜⁝⁞";

    /// <summary>
    /// Digits and letters: whatever counts as the same one stands together, in the order that
    /// decides between them. The number sign and the trade mark are letters of their own.
    /// </summary>
    private const string Letters =
        "0₀⁰↉ ⅒ ⅑ ⅛ ⅐ ⅙ ⅕ ¼ ⅓ ⅜ ⅖ ½ ⅗ ⅝ ⅔ ¾ ⅘ ⅚ ⅞ 1₁¹ 2ƻ₂² 3₃³ 4₄⁴ 5Ƽ₅⁵ 6₆⁶ 7₇⁷ 8₈⁸ 9₉⁹ ⅟" +
        " AₐªÁÀȦÂÄǍĂĀÃÅĄȺẤẦẮẰǠǺǞẪẴẢȀȂẨẲẠḀẬẚẶ BḂɃƁḄḆƂƄ CĆĊĈČÇȻḈƇƆ DḊĎḐĐƋƊḌḒḎÐƍ Ɖ EₑÉÈĖÊËĚĔĒẼĘȨɆẾỀḖḔỄḜẺȄȆỂẸḘḚỆƎƏ ƐȜ" +
        " FḞƑ GǴĠĜǦĞḠĢǤƓƔ HʰₕḢĤḦȞḨĦḤḪẖ Ƕ IⁱıÍÌİÎÏǏĬĪĨĮƗḮỈȈȊỊḬƖ JʲȷĴǰɈ KₖĸḰǨĶƘḲḴ LˡₗĹĿĽĻȽŁƛḶḼḺḸ Ỻ MₘḾṀṂƜ" +
        " NⁿₙŃǸṄŇÑŅƝŉȠṆṊṈ № Ŋ OₒºÓÒȮÔÖǑŎŌÕǪŐỐỒƟØṒṐȰṌȪỖṎǾȬǬỎȌȎƠỔỌỚỜỠỘƢỞỢ Ȣ PₚṔṖƤ QɊ RʳƦŔṘŘŖɌȐȒṚṞṜ SˢₛŚṠŜŠŞṤṦṢȘṨƩƧƪ" +
        " TₜṪẗŤŢƬƫṬƮȚṰṮȾȶ ℡ ™ Ŧ UÚÙÛÜǓŬŪŨŮŲŰɄǗǛǙṸǕṺỦȔȖƯỤṲỨỪṶṴỮƱỬỰ VṼṾƲɅỼ WʷẂẀẆŴẄẘẈǷ XˣₓẊẌ YʸÝỲẎŶŸȲỸẙɎỶƳỴỾ ZŹŻẐŽƵȤẒẔ" +
        " ƷǮƸƺ ƾɁ" +
        " ΑΆ Βϐ Γ Δ ΕΈ Ζ Ͱ ΗΉ Θϑ ΙΊΪΐ Κϰ Λ Μ Ν Ξ ΟΌ Πϖ Ϻ Ρϱϼ ΣϹϾ ϽϿ Τ ΥΎΫϒΰϓϔ Φϕ Χ Ψ ΩΏ Ϛ Ϝ ͶͿ ϞϘ Ϗ ϠͲ Ϸ Ϣ Ϥ Ϧ Ϩ Ϫ Ϭ Ϯ" +
        " АӒӐ Б В ГЃҒӺ Ґ Ҕ Ӷ Д Ԁ Ђ Ԃ ЕЀЁӖ Ҽ Ҿ ӘӚ Є ЖӜӁ Җ ЗӞҘԐ Ԅ Ѕ ИЍӤӢ Ҋ ІЇ Й Ј КҞӃҜҠЌ Қ ЛԒ Ԡ Љ Ԉ Ԕ М Н Ң Ҥ ҺԦ Ӈ" +
        " Ԣ Њ Ԋ ОӦ ӨҨԜӪ Ӏ ПҦ Р СҪ Ԍ Т Ԏ Ҭ Ћ УӰЎӮӲ Ү Ұ Ф ХӼӾ Ҳ ЦҴ ЧҶҸӴ Ӌ Џ Ш Щ Ъ ЫӸ Ь Ҍ ЭӬ Ю Я Ԙ Ѡ Ѣ Ѥ Ѧ Ѩ Ѫ Ѭ Ѯ Ѱ" +
        " Ѳ ѴѶ Ѹ Ѻ Ѽ Ѿ Ҁ Ҏ Ԗ Ӆ Ӊ Ӎ Ӕ Ӡ Ԇ Ԟ Ԛ";

    /// <summary>Characters that count as two letters, each followed by them.</summary>
    private const string Ligatures = "ßSS ÆAE ŒOE ÞTH ĲIJ ǄDŽ ǅDŽ ǇLJ ǈLJ ǊNJ ǋNJ ǱDZ ǲDZ";

    /// <summary>Second forms of a letter, each followed by the one it is the same as.</summary>
    private const string SecondForms = "ẞß ςσ ϵε ϴϑ \u037E; \u0387· \u2126Ω \u212AK \u212BÅ";

    // The groups that are not listed one by one stand between those that are, by code.
    private const int OtherSymbols = 1_000;
    private const int FirstLetter = 100_000;
    private const int Surrogates = 200_000;
    private const int OtherLetters = 300_000;
    private const int Ideographs = 400_000;

    /// <summary>The low bits of a weight tell accented forms of a letter apart.</summary>
    private const int MarkBits = 6;

    /// <summary>The first character that has its weight worked out every time.</summary>
    private const char FirstUnlisted = '\u2190';

    private static readonly string[] Pairs = Ligatures.Split(' ');

    private static readonly string[] Seconds = SecondForms.Split(' ');

    /// <summary>
    /// The weight of every character before that one: zero for what is looked at last, and below
    /// zero the number of a ligature.
    /// </summary>
    private static readonly int[] Weights = BuildWeights();

    /// <summary>
    /// Compares two texts. Zero means that they are the same but for the case of their letters,
    /// for ligatures and for what <see cref="TextFolding"/> makes the same.
    /// </summary>
    public static int Compare(string left, string right) => Compare(left, right, settled: false);

    private static int Compare(string left, string right, bool settled)
    {
        // Whatever the two begin with alike decides nothing, and most texts of a column begin alike.
        int same = left.AsSpan().CommonPrefixLength(right);
        var one = new Reader(left.AsSpan(same));
        var other = new Reader(right.AsSpan(same));
        int byMark = 0;
        int byWidth = 0;
        int byBreaks = 0;
        while (true)
        {
            bool hasOne = one.MoveNext();
            bool hasOther = other.MoveNext();
            if (!settled && (one.IsUnsettled || other.IsUnsettled))
                return CompareUnsettled(left, right);
            if (byBreaks == 0)
                byBreaks = CompareBreaks(one.Breaks, other.Breaks);
            if (!hasOne || !hasOther)
            {
                return hasOne != hasOther ? hasOne.CompareTo(hasOther)
                    : byMark != 0 ? byMark
                    : byWidth != 0 ? byWidth
                    : byBreaks;
            }

            int byLetter = (one.Weight >> MarkBits).CompareTo(other.Weight >> MarkBits);
            if (byLetter != 0)
                return byLetter;
            if (byMark == 0)
                byMark = one.Weight.CompareTo(other.Weight);
            if (byWidth == 0)
                byWidth = one.IsWide.CompareTo(other.IsWide);
        }
    }

    /// <summary>
    /// The letters that a character is the same as, or <see langword="null"/> when it is one of its own.
    /// </summary>
    public static string? SameAs(char c)
    {
        if (c >= FirstUnlisted)
            return null;
        if (Weights[c] < 0)
            return Pairs[-1 - Weights[c]][1..];
        return Array.Find(Seconds, form => form[0] == c)?[1..];
    }

    /// <summary>
    /// Compares two texts with characters in them that nobody sees or that belong to the one
    /// before. As long as both are plain Latin letters Excel goes character by character, so
    /// <c>a</c> with a soft hyphen behind it is not the same as <c>a</c>, but <c>é</c> is.
    /// </summary>
    private static int CompareUnsettled(string left, string right)
    {
        int length = Math.Min(left.Length, right.Length);
        int same = 0;
        while (same < length && char.IsAscii(left[same]) &&
            char.ToUpperInvariant(left[same]) == char.ToUpperInvariant(right[same]))
        {
            same++;
        }

        return same == length
            ? left.Length.CompareTo(right.Length)
            : Compare(TextFolding.Settle(left), TextFolding.Settle(right), settled: true);
    }

    /// <summary>
    /// Compares what stands before the same letter. Nothing comes first, which puts the text
    /// whose hyphen is further on before the other.
    /// </summary>
    private static int CompareBreaks(ReadOnlySpan<char> left, ReadOnlySpan<char> right)
    {
        for (int i = 0; i < left.Length && i < right.Length; i++)
        {
            int order = PlaceOf(left[i]).CompareTo(PlaceOf(right[i]));
            if (order != 0)
                return order;
        }

        return left.Length.CompareTo(right.Length);

        static int PlaceOf(char c) => Breaks.IndexOf(c) is >= 0 and var place ? place : Breaks.Length + c;
    }

    private static int WeightOf(char c) => c < Weights.Length ? Weights[c] : WeightOfUnlisted(c);

    private static int WeightOfUnlisted(char c)
    {
        UnicodeCategory category = char.GetUnicodeCategory(c);
        if (category is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark || c is < ' ' or '\u007F' ||
            Breaks.Contains(c) || TextFolding.IsUnsettled(c))
        {
            return 0;
        }

        int group = category switch
        {
            UnicodeCategory.Surrogate => Surrogates,
            >= UnicodeCategory.SpaceSeparator and <= UnicodeCategory.Format => OtherSymbols,
            >= UnicodeCategory.ConnectorPunctuation and <= UnicodeCategory.OtherSymbol => OtherSymbols,
            _ => c is >= '\u3400' and <= '\u9FFF' ? Ideographs : OtherLetters,
        };
        return (group + char.ToUpperInvariant(c)) << MarkBits;
    }

    private static int[] BuildWeights()
    {
        var weights = new int[FirstUnlisted];
        for (int c = 0; c < weights.Length; c++)
            weights[c] = WeightOfUnlisted((char)c);

        for (int i = 0; i < Symbols.Length; i++)
            weights[Symbols[i]] = (i + 1) << MarkBits;

        int letter = FirstLetter << MarkBits;
        foreach (char c in Letters)
        {
            // On to the next letter, back to its plain form.
            if (c == ' ')
                letter = ((letter >> MarkBits) + 1) << MarkBits;
            else
                Set(c, letter++);
        }

        for (int i = 0; i < Pairs.Length; i++)
            Set(Pairs[i][0], -1 - i);
        foreach (string form in Seconds)
            weights[form[0]] = weights[form[1]];
        return weights;

        void Set(char c, int weight)
        {
            weights[c] = weight;
            char lower = char.ToLowerInvariant(c);
            if (lower < weights.Length && char.ToUpperInvariant(lower) == c)
                weights[lower] = weight;
        }
    }

    /// <summary>Goes through a text letter by letter.</summary>
    private ref struct Reader(ReadOnlySpan<char> text)
    {
        private const char FirstWide = '！';
        private const char LastWide = '～';
        private const int WideOffset = FirstWide - '!';

        private readonly ReadOnlySpan<char> _text = text;
        private int _next;
        private int _second;

        /// <summary>What the letter counts for, the accents on it in the low bits.</summary>
        public int Weight { get; private set; }

        /// <summary>Whether it is written in the width of an ideograph.</summary>
        public bool IsWide { get; private set; }

        /// <summary>Whether <see cref="TextFolding"/> has something to do in what was passed over so far.</summary>
        public bool IsUnsettled { get; private set; }

        /// <summary>The hyphens and the like that were passed over on the way to it.</summary>
        public ReadOnlySpan<char> Breaks { get; private set; }

        public bool MoveNext()
        {
            int start = _next;
            if (_second != 0)
            {
                Weight = _second;
                Breaks = default;
                _second = 0;
                return true;
            }

            while (_next < _text.Length)
            {
                char c = _text[_next++];
                IsWide = c is >= FirstWide and <= LastWide or '\u3000';
                if (IsWide)
                    c = c == '\u3000' ? ' ' : (char)(c - WideOffset);

                int weight = WeightOf(c);
                if (weight == 0)
                {
                    IsUnsettled |= TextFolding.IsUnsettled(c);
                    continue;
                }

                if (weight < 0)
                {
                    string pair = Pairs[-1 - weight];
                    weight = WeightOf(pair[1]);
                    _second = WeightOf(pair[2]);
                }

                Weight = weight;
                Breaks = _text[start..(_next - 1)];

                // An accent that is left on its own comes after those that letters are made with,
                // and one that is not can make another letter of this one: и and й.
                if (_next < _text.Length && TextFolding.IsAccent(_text[_next]))
                {
                    Weight |= (1 << MarkBits) - 1;
                    IsUnsettled = true;
                }

                return true;
            }

            Breaks = _text[start..];
            return false;
        }
    }
}
