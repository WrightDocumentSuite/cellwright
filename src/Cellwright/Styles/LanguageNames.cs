using System.Collections.Frozen;
using System.Globalization;

namespace Cellwright.Styles;

/// <summary>
/// The names of months, days and halves of the day in the language a format code asks for:
/// <c>[$-419]</c>, <c>[$-ru-RU]</c>. Excel shows them alike on every computer, whatever its own
/// language is.
/// </summary>
/// <remarks>
/// <para>
/// The names are what Excel 16.0 shows and lie in <c>LanguageNames.txt</c>, one language a line. The
/// cultures of .NET will not do: they spell a good part of them otherwise, <c>янв.</c> for <c>янв</c>,
/// differ from one version and system to the next, and are not there at all in invariant mode.
/// </para>
/// <para>
/// A mark whose language is not in the table, <c>[$-0]</c> or the formats of the operating system
/// <c>[$-F800]</c>, leaves the names to the culture of the output.
/// </para>
/// </remarks>
internal sealed record LanguageNames(string[] Months, string[] ShortMonths, string[] Days, string[] ShortDays, string[] Meridiem)
{
    private static readonly Lazy<Tables> Known = new(Load);

    /// <summary>The names a section of a format asks for, or none when it leaves the language open.</summary>
    public static LanguageNames? In(string section)
    {
        if (!section.Contains("[$", StringComparison.Ordinal))
            return null;

        for (int i = 0; i < section.Length; i++)
        {
            switch (section[i])
            {
                case '"':
                    i = NumberFormatRenderer.SkipQuoted(section, i);
                    break;
                case '\\' or '_' or '*':
                    i++;
                    break;
                case '[':
                    int end = NumberFormatRenderer.SkipBracket(section, i);
                    ReadOnlySpan<char> body = section.AsSpan(i + 1, Math.Max(0, end - i - 1));
                    if (body is ['$', ..] && body.IndexOf('-') is var hyphen and >= 0)
                        return Find(body[(hyphen + 1)..]);
                    i = end;
                    break;
            }
        }

        return null;
    }

    /// <summary>
    /// Finds a language by its mark, which is a name or a hexadecimal number: <c>de</c> is German
    /// and not the number DE. A country that is not in the table has the names of its language, and
    /// a script between the two, <c>zh-Hans-CN</c>, says nothing the country does not.
    /// What follows a comma, and the upper half of a number, are digits and calendars.
    /// </summary>
    private static LanguageNames? Find(ReadOnlySpan<char> mark)
    {
        Tables known = Known.Value;
        ReadOnlySpan<char> name = mark.IndexOf(',') is var comma and >= 0 ? mark[..comma] : mark;
        var byName = known.ByName.GetAlternateLookup<ReadOnlySpan<char>>();
        int first = name.IndexOf('-');
        int last = name.LastIndexOf('-');
        if (byName.TryGetValue(name, out LanguageNames? names) ||
            (last > first && byName.TryGetValue(string.Concat(name[..first], name[last..]), out names)) ||
            byName.TryGetValue(first >= 0 ? name[..first] : name, out names))
        {
            return names;
        }

        if (!ulong.TryParse(mark, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out ulong number))
            return null;

        int language = (int)(number & 0xFFFF);
        return known.ByNumber.GetValueOrDefault(language) ?? known.ByNumber.GetValueOrDefault(language & PrimaryLanguage);
    }

    /// <summary>The bits of a language number that are the language, without the country.</summary>
    private const int PrimaryLanguage = 0x3FF;

    /// <summary>The country bits that ask for the months as they stand beside a day: <c>6 марта</c>.</summary>
    private const int BesideDay = 0xFC00;

    private static Tables Load()
    {
        var byNumber = new Dictionary<int, LanguageNames>();
        var byName = new Dictionary<string, LanguageNames>(StringComparer.OrdinalIgnoreCase);

        using Stream stream = typeof(LanguageNames).Assembly.GetManifestResourceStream("Cellwright.Styles.LanguageNames.txt")!;
        using var reader = new StreamReader(stream);
        while (reader.ReadLine() is { } line)
        {
            // Number, name, months, short months, days, short days, halves of the day and, for a few
            // languages, the months beside a day.
            string[] parts = line.Split('|');
            int number = int.Parse(parts[0], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
            int primary = number & PrimaryLanguage;
            string[][] lists = Array.ConvertAll(parts[2..], static part => part.Split(','));
            var names = new LanguageNames(lists[0], lists[1], lists[2], lists[3], lists[4]);

            // The first line of a language also answers for its countries without one.
            byNumber.Add(number, names);
            byNumber.TryAdd(primary, names);
            byName.Add(parts[1], names);
            byName.TryAdd(parts[1].Split('-')[0], names);
            if (lists.Length > 5)
                byNumber.Add(BesideDay | primary, names with { Months = lists[5] });
        }

        // Russian has one more number, with the months in small letters.
        const int Russian = 0x419;
        const int SmallRussian = 0xF419;
        LanguageNames russian = byNumber[Russian];
        byNumber.Add(SmallRussian, russian with { Months = Array.ConvertAll(russian.Months, static month => month.ToLowerInvariant()) });
        return new Tables(byNumber.ToFrozenDictionary(), byName.ToFrozenDictionary(StringComparer.OrdinalIgnoreCase));
    }

    private sealed record Tables(FrozenDictionary<int, LanguageNames> ByNumber, FrozenDictionary<string, LanguageNames> ByName);
}
