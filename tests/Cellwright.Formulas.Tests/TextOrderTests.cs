using System.Text.Json;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// The order of texts: 1,328 single characters and 1,138 texts, as Excel 16.0 (build 20326)
/// sorted them with SORTBY.
/// </summary>
/// <remarks>
/// The characters are those of the Latin, Greek and Cyrillic alphabets, digits and punctuation.
/// Left out is what nobody sorts by: accents that stand alone, marks of printers and letters that
/// exist in lower case only. Accents behind a letter are held in <c>excel-same-texts.jsonl</c>.
/// </remarks>
public sealed class TextOrderTests
{
    /// <summary>
    /// Every text comes after the one before it, or is the same to Excel where its line says so.
    /// The order is transitive, so neighbours are enough.
    /// </summary>
    [Theory]
    [InlineData("characters", 1_300)]
    [InlineData("texts", 1_100)]
    public void TextsStandAsExcelSortsThem(string set, int atLeast)
    {
        var failures = new List<string>();
        string? before = null;
        int count = 0;
        foreach (string line in File.ReadLines(ArraySurvey.PathOf("excel-text-order.jsonl")))
        {
            using JsonDocument data = JsonDocument.Parse(line);
            if (data.RootElement.GetProperty("set").GetString() != set)
                continue;

            string text = data.RootElement.GetProperty("text").GetString()!;
            if (before is not null)
            {
                int expected = data.RootElement.TryGetProperty("same", out _) ? 0 : -1;
                int forward = Math.Sign(TextOrder.Compare(before, text));
                int backward = Math.Sign(TextOrder.Compare(text, before));
                if (forward != expected || backward != -expected)
                    failures.Add($"{Codes(before)} and {Codes(text)}: Excel {expected}, here {forward} and {backward}");
            }

            before = text;
            count++;
        }

        Assert.True(count >= atLeast, $"Only {count} texts; the file looks truncated.");
        Assert.True(failures.Count == 0, $"{failures.Count} pairs:\n" + string.Join("\n", failures.Take(40)));
    }

    /// <summary>Every place that compares or sorts texts goes by the same order.</summary>
    [Theory]
    [InlineData("\"co-op\">\"coop\"", "TRUE")]
    [InlineData("\"co-op\"<\"cop\"", "TRUE")]
    [InlineData("\"_\"<\"1\"", "TRUE")]
    [InlineData("\"résumé\">\"resume\"", "TRUE")]
    [InlineData("\"résumé\"<\"resumes\"", "TRUE")]
    [InlineData("\"straße\"=\"STRASSE\"", "TRUE")]
    [InlineData("\"Ёж\"<\"жук\"", "TRUE")]
    [InlineData("TEXTJOIN(\" \",,SORT({\"cop\";\"co-op\";\"b\";\"coop\";\"_\"}))", "_ b coop co-op cop")]
    [InlineData("TEXTJOIN(\" \",,SORTBY({1;2;3},{\"é\";\"f\";\"e\"}))", "3 1 2")]
    [InlineData("MATCH(\"co-op\",{\"coop\",\"cop\"})", "1")]
    [InlineData("LOOKUP(\"d\",{\"a\",\"c-c\",\"e\"},{1,2,3})", "2")]
    [InlineData("XMATCH(\"co-op\",{\"cop\",\"coop\"},-1)", "2")]
    [InlineData("COUNTIF(A1:A3,\">coop\")", "2")]
    public void ComparingSortingAndSearchingAgree(string formula, string expected)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet["A1"] = "coop";
        sheet["A2"] = "co-op";
        sheet["A3"] = "cop";
        Assert.Equal(expected, sheet.Evaluate(formula, "C1").ToString());
    }

    private static string Codes(string text) =>
        $"'{text}' ({string.Join(' ', text.Select(static c => ((int)c).ToString("X4", System.Globalization.CultureInfo.InvariantCulture)))})";
}
