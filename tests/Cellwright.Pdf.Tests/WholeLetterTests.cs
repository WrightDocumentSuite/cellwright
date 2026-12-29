using System.Text.RegularExpressions;
using Cellwright.Styles;
using Inkwright.Fonts;
using Inkwright.Text;
using Xunit;

namespace Cellwright.Pdf.Tests;

/// <summary>
/// Text is cut between letters and never inside one. An emoji takes two characters of a string, so
/// a cut that counted characters left half of it, and that one cell stopped the whole export.
/// </summary>
public sealed partial class WholeLetterTests
{
    private const string Order = "Order 😀😀😀 thanks";
    private const int Widths = 18;

    public static TheoryData<string> Layouts =>
        ["wrapped", "clipped", "clipped on the left", "clipped on both sides", "rich wrapped", "rich clipped", "shrunk", "turned", "slanted"];

    /// <summary>Every column is wider than the one before, so the edge falls on every letter in turn.</summary>
    [Theory]
    [MemberData(nameof(Layouts))]
    public void ACutNeverSplitsAnEmoji(string layout)
    {
        string? font = EmojiFont();
        Assert.SkipWhen(font is null, "No font with emoji is installed on this machine.");
        FontStyle face = FontStyle.Default with { Name = font! };

        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        Alignment alignment = AlignmentOf(layout);

        for (int column = 1; column <= Widths; column++)
        {
            sheet[1, column] = Order;
            Cell cell = sheet.Cell(1, column);
            if (layout.StartsWith("rich", StringComparison.Ordinal))
            {
                cell.SetRichText(new RichText(
                    new RichTextRun("Order ", face), new RichTextRun("😀😀", face with { Bold = true }), new RichTextRun("😀 thanks", face)));
            }

            cell.SetStyle(CellStyle.Default with { Font = face, Alignment = alignment });
            sheet.Column(column).SetWidth(column);
        }

        if (layout is "turned" or "slanted")
            sheet.Row(1).SetHeight(60);

        using Rendered rendered = Rendered.Of(book);
        string shown = string.Concat(Enumerable.Range(0, rendered.PageCount).SelectMany(page => rendered.Letters(page)).Select(letter => letter.Text));

        Assert.Contains("😀", shown, StringComparison.Ordinal);
        Assert.DoesNotContain('\uFFFD', shown);
        Assert.Empty(shown.EnumerateRunes().Select(rune => rune.ToString()).Except(Order.EnumerateRunes().Select(rune => rune.ToString())));

        if (layout.EndsWith("wrapped", StringComparison.Ordinal))
        {
            // Wrapping loses nothing but the spaces at the ends of lines.
            Assert.Equal(3 * Widths, shown.EnumerateRunes().Count(rune => rune.Value == 0x1F600));
            Assert.Equal(Widths, shown.Count(letter => letter == 'k'));
        }
    }

    [Fact]
    public void StackedTextKeepsAnEmojiWhole()
    {
        string? font = EmojiFont();
        Assert.SkipWhen(font is null, "No font with emoji is installed on this machine.");

        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A1"] = "A😀B";
        sheet.Cell("A1").SetStyle(CellStyle.Default with
        {
            Font = FontStyle.Default with { Name = font! },
            Alignment = Alignment.Default with { TextRotation = Alignment.StackedRotation },
        });
        sheet.Row(1).SetHeight(90);
        sheet.AutoFitColumns();

        using Rendered rendered = Rendered.Of(book);

        Assert.Equal(["A", "😀", "B"], rendered.Letters().OrderByDescending(letter => letter.Origin.Y).Select(letter => letter.Text));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnAccentStaysWithItsLetter(bool rich)
    {
        const string Accented = "e\u0301e\u0301e\u0301e\u0301";

        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A1"] = Accented;
        if (rich)
        {
            // The accent of the second letter is bold and the letter is not.
            sheet.Cell("A1").SetRichText(new RichText(
                new RichTextRun(Accented[..3]), new RichTextRun(Accented[3..], FontStyle.Default with { Bold = true })));
        }

        sheet.Cell("A1").SetStyle(CellStyle.Default with { Alignment = Alignment.Default with { WrapText = true } });
        sheet.Column("A").SetWidth(1);

        using Rendered rendered = Rendered.Of(book);
        // The column is too narrow for one letter, so each stands on its own line. The accent then falls
        // outside the cell and is not extracted: the lines are counted where they were drawn.
        IEnumerable<string> lines = TextPosition().Matches(rendered.Content()).Select(position => position.Groups[1].Value);

        Assert.Equal(4, lines.Distinct().Count());
    }

    /// <summary><c>=MID("😀",1,1)</c> is half an emoji: <c>MID</c> counts it as two characters.</summary>
    [Theory]
    [InlineData("wrapped")]
    [InlineData("clipped")]
    [InlineData("rich wrapped")]
    [InlineData("shrunk")]
    [InlineData("turned")]
    [InlineData("stacked")]
    [InlineData("plain")]
    public void HalfAnEmojiDoesNotStopTheExport(string layout)
    {
        const string Broken = "Cut \uD83D here \uDE00";

        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A1"] = Broken;
        if (layout.StartsWith("rich", StringComparison.Ordinal))
            sheet.Cell("A1").SetRichText(new RichText(new RichTextRun(Broken[..5]), new RichTextRun(Broken[5..], FontStyle.Default with { Bold = true })));

        sheet.Cell("A1").SetStyle(CellStyle.Default with { Alignment = AlignmentOf(layout) });
        sheet["B1"] = 1;
        sheet["A2"] = "next row";
        sheet["C5"] = "last";
        sheet.AutoFitColumns();
        sheet.Column("A").SetWidth(9);

        using Rendered rendered = Rendered.Of(book);

        Assert.Contains("next row", rendered.Text(), StringComparison.Ordinal);
        Assert.Contains("last", rendered.Text(), StringComparison.Ordinal);
    }

    [GeneratedRegex(@"(\S+) Tm\b")]
    private static partial Regex TextPosition();

    private static Alignment AlignmentOf(string layout) => layout switch
    {
        "wrapped" or "rich wrapped" => Alignment.Default with { WrapText = true },
        "clipped on the left" => Alignment.Default with { Horizontal = HorizontalAlignment.Right },
        "clipped on both sides" => Alignment.Default with { Horizontal = HorizontalAlignment.Center },
        "shrunk" => Alignment.Default with { ShrinkToFit = true },
        "turned" => Alignment.Default with { TextRotation = 90 },
        "slanted" => Alignment.Default with { TextRotation = 45 },
        "stacked" => Alignment.Default with { TextRotation = Alignment.StackedRotation },
        _ => Alignment.Default,
    };

    private static string? EmojiFont() =>
        new[] { "Segoe UI Emoji", "DejaVu Sans" }.FirstOrDefault(family =>
            SystemFonts.Find(family) is { } path && TrueTypeFont.Load(path).GetGlyph(0x1F600) != 0);
}
