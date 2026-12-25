using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Texts that are the same to a reader and not to a computer: with a soft hyphen or a mark of
/// direction from a web page in them, or with accents as characters of their own, as a Mac writes
/// the names of files. What Excel makes of them is held in <c>excel-same-texts.jsonl</c>.
/// </summary>
public sealed class TextFoldingTests
{
    private static readonly string[] Texts =
    [
        "Straße", "STRASSE", "strasse", "straẞe", "cafe\u0301", "CAFÉ", "café", "cafe", "of\u00ADfice", "office", "Oﬃce",
        "caf\u200Eé\u200F", "и\u0306од", "йод", "иод", "か\u3099", "が", "か", "æon", "aeon", "co-op", "coop",
        "a\u0302\u0301", "a\u0301\u0302", "ấ", "\u00AD", "\u200D\u200D", "", "b\u0301", "b\u0300\u0301", "b\u0301\u0300", "Ω", "\u2126", "a\u200Bb", "ab",
    ];

    /// <summary>The lookups go by keys, and the keys have to say what the comparison says.</summary>
    [Fact]
    public void TextsWithTheSameKeyCompareAsEqual()
    {
        foreach (string left in Texts)
        {
            foreach (string right in Texts)
            {
                bool sameKey = string.Equals(
                    TextFolding.KeyOf(left), TextFolding.KeyOf(right), StringComparison.OrdinalIgnoreCase);
                Assert.True(sameKey == (TextOrder.Compare(left, right) == 0), $"'{left}' and '{right}'");
                Assert.Equal(TextOrder.Compare(left, right), -TextOrder.Compare(right, left));
            }
        }
    }

    /// <summary>
    /// Behind plain Latin letters Excel sees that something follows, whatever it is. To the
    /// comparison such a text is the same as one with a soft hyphen in the middle, although that
    /// is the same as one without; a key cannot say this and keeps the first apart from both.
    /// </summary>
    [Fact]
    public void SomethingInvisibleAtTheEndIsSeenBehindLatinLetters()
    {
        Assert.Equal(TextFolding.KeyOf("office\u200D\u200D"), TextFolding.KeyOf("office\u00AD"));
        Assert.Equal(0, TextOrder.Compare("office\u200D", "OFFICE\u00AD"));
        Assert.NotEqual("office", TextFolding.KeyOf("office\u00AD"));
        Assert.Equal(1, TextOrder.Compare("office\u00AD", "office"));

        Assert.Equal(0, TextOrder.Compare("офис\u00AD", "офис"));
        Assert.Equal("офис", TextFolding.KeyOf("офис\u00AD"));
        Assert.Equal(0, TextOrder.Compare("of\u00ADfice", "office\u00AD"));
    }

    [Fact]
    public void TextWithNothingSpecialIsItsOwnKey()
    {
        foreach (string text in (string[])["", "Order 15", "Жёлтый йод", "naïve", "価格", "co-op"])
            Assert.Same(text, TextFolding.KeyOf(text));
    }

    /// <summary>A long column is searched through an index and a short one value by value.</summary>
    [Theory]
    [InlineData(1)]
    [InlineData(200)]
    public void NewerLookupsFindTheSameWordInShortAndLongColumns(int distance)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        for (int row = 1; row <= 3 * distance; row++)
            sheet[row, 1] = $"filler {row}";
        sheet[distance, 1] = "of\u00ADfice";
        sheet[2 * distance, 1] = "office";
        sheet[3 * distance, 1] = "stra\u00DFe";
        string column = $"A1:A{3 * distance}";
        sheet["C1"] = "office";
        sheet["C2"] = "STRASSE";
        sheet["C3"] = "O\uFB03ce";
        sheet["C4"] = "of\u00ADfice";
        for (int row = 1; row <= 4; row++)
        {
            sheet.Cell(row, 4).SetFormula($"XMATCH(C{row},{column})");
            sheet.Cell(row, 5).SetFormula($"XMATCH(C{row},{column},0,-1)");
            sheet.Cell(row, 6).SetFormula($"MATCH(C{row},{column},0)");
            sheet.Cell(row, 7).SetFormula($"COUNTIF({column},C{row})");
        }

        book.Calculate();

        // The first and the last in reading order; MATCH and COUNTIF go character by character.
        Assert.Equal([distance, 2 * distance, 2 * distance, 1], Row(1));
        Assert.Equal([3 * distance, 3 * distance, "#N/A", 0], Row(2));
        Assert.Equal([distance, 2 * distance, "#N/A", 0], Row(3));
        Assert.Equal([distance, 2 * distance, distance, 1], Row(4));

        object[] Row(int row) => [.. Enumerable.Range(4, 4).Select(column => sheet.Cell(row, column).Value)
            .Select(static value => value.IsError ? value.ToString() : (object)(int)value.GetNumber())];
    }

    [Fact]
    public void UniqueKeepsTheFirstOfEveryWord()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        for (int row = 0; row < 4; row++)
            sheet[row + 1, 1] = ((string[])["Straße", "strasse", "cafe\u0301", "café"])[row];

        Assert.Equal("Straße|cafe\u0301", sheet.Evaluate("TEXTJOIN(\"|\",,UNIQUE(A1:A4))", "C1").ToString());
    }
}
