using System.Buffers;
using System.Collections.Frozen;
using System.Text;

namespace Cellwright.Formulas;

/// <summary>
/// Brings texts that are the same to a reader into the same characters: without the ones nobody
/// sees, and with every accent on its letter.
/// </summary>
/// <remarks>
/// Text copied from a web page is full of soft hyphens and marks of direction, and names of files
/// from a Mac have their accents as characters of their own. Excel passes over the former and
/// joins the latter in <c>=</c>, <c>SWITCH</c>, <c>XMATCH</c>, <c>XLOOKUP</c>, <c>UNIQUE</c> and
/// wherever it sorts. <c>MATCH</c>, <c>SEARCH</c> and criteria go character by character instead.
/// What is passed over was asked of Excel for every character there is. The accents are written
/// down and not taken from the platform, which composes nothing when it runs without its data
/// about languages.
/// </remarks>
internal static class TextFolding
{
    private const char SoftHyphen = '\u00AD';

    /// <summary>
    /// Characters without any weight. The zero width space is not among them: to Excel it is a
    /// space like others.
    /// </summary>
    private const string Invisible =
        "\u00AD\u034F\u061C\u0640\u180B\u180C\u180D\u180F\u200C\u200D\u200E\u200F\u202A\u202B\u202C\u202D\u202E" +
        "\u2060\u2061\u2062\u2063\u2064\u2066\u2067\u2068\u2069\u206A\u206B\u206C\u206D\u206E\u206F" +
        "\uFE00\uFE01\uFE02\uFE03\uFE04\uFE05\uFE06\uFE07\uFE08\uFE09\uFE0A\uFE0B\uFE0C\uFE0D\uFE0E\uFE0F" +
        "\uFEFF\uFFF9\uFFFA\uFFFB\uFFFC\uFFFD";

    /// <summary>The letters that printers join, each followed by what it is made of.</summary>
    private const string Joined = "\uFB00ff \uFB01fi \uFB02fl \uFB03ffi \uFB04ffl \uFB06st";

    /// <summary>Every accent, followed by the letters it is put on, each with what comes out.</summary>
    private const string Accented =
        "\u0300AÀÂẦĂẰEÈÊỀĒḔIÌNǸOÒÔỒŌṐƠỜUÙÜǛƯỪWẀYỲЕЀИЍ " +
        "\u0301AÁÂẤĂẮÅǺCĆÇḈEÉÊẾĒḖGǴIÍÏḮKḰLĹMḾNŃOÓÔỐŌṒÕṌØǾƠỚPṔRŔSŚUÚÜǗŨṸƯỨWẂYÝZŹΑΆΕΈΗΉΙΊΪΐΟΌΥΎΫΰ" +
        "ϒϓΩΏГЃКЌ " +
        "\u0302AÂẠẬCĈEÊẸỆGĜHĤIÎJĴOÔỌỘSŜUÛWŴYŶZẐ " +
        "\u0303AÃÂẪĂẴEẼÊỄIĨNÑOÕÔỖƠỠUŨƯỮVṼYỸ " +
        "\u0304AĀȦǠÄǞEĒGḠIĪḶḸOŌȮȰÖȪÕȬǪǬṚṜUŪÜǕYȲИӢУӮ " +
        "\u0306AĂẠẶEĔȨḜGĞIĬOŎUŬАӐЕӖЖӁИЙУЎ " +
        "\u0307AȦBḂCĊDḊEĖFḞGĠHḢIİMṀNṄOȮPṖRṘSṠŚṤŠṦṢṨTṪWẆXẊYẎZŻ " +
        "\u0308AÄEËHḦIÏOÖÕṎTẗUÜŪṺWẄXẌYŸΙΪΥΫϒϔАӒЕЁӘӚЖӜЗӞИӤІЇОӦӨӪУӰЧӴЫӸЭӬ " +
        "\u0309AẢÂẨĂẲEẺÊỂIỈOỎÔỔƠỞUỦƯỬYỶ " +
        "\u030AAÅUŮWẘYẙ " +
        "\u030BOŐUŰУӲ " +
        "\u030CAǍCČDĎEĚGǦHȞIǏJǰKǨLĽNŇOǑRŘSŠTŤUǓÜǙZŽƷǮ " +
        "\u030FAȀEȄIȈOȌRȐUȔѴѶ " +
        "\u0311AȂEȆIȊOȎRȒUȖ " +
        "\u031BOƠUƯ " +
        "\u0323AẠBḄDḌEẸHḤIỊKḲLḶMṂNṆOỌƠỢRṚSṢTṬUỤƯỰVṾWẈYỴZẒ " +
        "\u0324UṲ " +
        "\u0325AḀ " +
        "\u0326SȘTȚ " +
        "\u0327CÇDḐEȨGĢHḨKĶLĻNŅRŖSŞTŢ " +
        "\u0328AĄEĘIĮOǪUŲ " +
        "\u032DDḒEḘLḼNṊTṰUṶ " +
        "\u032EHḪ " +
        "\u0330EḚIḬUṴ " +
        "\u0331BḆDḎHẖKḴLḺNṈRṞTṮZẔ " +
        "\u3099かがきぎくぐけげこごさざしじすずせぜそぞただちぢつづてでとどはばひびふぶへべほぼうゔゝゞカガキギクグケゲコゴサザシジスズセゼソゾタダチヂツヅテデトドハバヒビフブ" +
        "ヘベホボウヴワヷヰヸヱヹヲヺヽヾ " +
        "\u309Aはぱひぴふぷへぺほぽハパヒピフプヘペホポ";

    private static readonly SearchValues<char> s_invisible = SearchValues.Create(Invisible);

    private static readonly string[] s_joined = Joined.Split(' ');

    /// <summary>Whether a character is passed over as if it were not there.</summary>
    public static bool IsInvisible(char c) => s_invisible.Contains(c);

    /// <summary>Whether a character has to be passed over, taken apart or put on the letter before it.</summary>
    public static bool IsUnsettled(char c) => IsAccent(c) || IsInvisible(c) || LettersOf(c) is not null;

    /// <summary>
    /// A text without what nobody sees, with the accents on their letters and the letters apart
    /// that a printer has joined.
    /// </summary>
    public static string Settle(string text)
    {
        var settled = new StringBuilder(text.Length);
        int letter = -1;
        foreach (char c in text)
        {
            if (IsInvisible(c))
            {
                // An accent behind it belongs to no letter.
                letter = -1;
                continue;
            }

            if (LettersOf(c) is { } letters)
            {
                settled.Append(letters);
                letter = settled.Length - 1;
            }
            else if (!IsAccent(c) || letter < 0)
            {
                letter = settled.Length;
                settled.Append(c);
            }
            else if (Accents.Letters.TryGetValue((char.ToUpperInvariant(settled[letter]), c), out char accented))
            {
                settled[letter] = accented;
            }
            else
            {
                // An accent no letter is made with. In which order several were typed is not seen.
                int place = settled.Length;
                while (place > letter + 1 && settled[place - 1] > c)
                    place--;
                settled.Insert(place, c);
            }
        }

        return settled.ToString();
    }

    /// <summary>
    /// A text that is, but for the case of its letters, the same for all texts Excel takes for the
    /// same word: <c>ß</c> is written <c>SS</c> in it.
    /// </summary>
    public static string KeyOf(string text)
    {
        if (!text.AsSpan().ContainsAny(Special.Characters))
            return text;

        var key = new StringBuilder(text.Length + 2);
        foreach (char c in Settle(text))
        {
            if (TextOrder.SameAs(c) is { } letters)
                key.Append(letters);
            else
                key.Append(c);
        }

        // Only behind plain Latin letters does Excel see that there is something more.
        ReadOnlySpan<char> seen = text.AsSpan()[..(text.AsSpan().LastIndexOfAnyExcept(s_invisible) + 1)];
        if (seen.Length < text.Length && Ascii.IsValid(seen))
            key.Append(SoftHyphen);
        return key.ToString();
    }

    private static string? LettersOf(char c) =>
        c is >= '\uFB00' and <= '\uFB06' && Array.Find(s_joined, joined => joined[0] == c) is { } found ? found[1..] : null;

    /// <summary>Whether a character is an accent on the letter before it.</summary>
    public static bool IsAccent(char c) => c is >= '\u0300' and <= '\u036F' or '\u3099' or '\u309A';

    /// <summary>
    /// All that can make the <see cref="KeyOf">key</see> of a text another one than the text. It is
    /// kept apart because it asks <see cref="TextOrder"/>, whose table asks this class.
    /// </summary>
    private static class Special
    {
        public static readonly SearchValues<char> Characters = SearchValues.Create(
            [.. Enumerable.Range(0, char.MaxValue + 1).Select(static c => (char)c)
                .Where(static c => IsUnsettled(c) || TextOrder.SameAs(c) is not null)]);
    }

    /// <summary>The letters with accents, which only few texts ever need.</summary>
    private static class Accents
    {
        public static readonly FrozenDictionary<(char Letter, char Accent), char> Letters = Build();

        private static FrozenDictionary<(char Letter, char Accent), char> Build()
        {
            var accented = new Dictionary<(char Letter, char Accent), char>();
            foreach (string group in Accented.Split(' '))
            {
                for (int i = 1; i < group.Length; i += 2)
                    accented.Add((group[i], group[0]), group[i + 1]);
            }

            // Of two accents either may come first: ấ is â with an acute, and á with a circumflex too.
            char[] accents = [.. accented.Keys.Select(static key => key.Accent).Distinct()];
            foreach (((char letter, char first), char middle) in accented.ToArray())
            {
                foreach (char second in accents)
                {
                    if (accented.TryGetValue((middle, second), out char whole) &&
                        accented.TryGetValue((letter, second), out char other))
                    {
                        accented.TryAdd((other, first), whole);
                    }
                }
            }

            return accented.ToFrozenDictionary();
        }
    }
}
