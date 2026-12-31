using Cellwright.Pdf.Fonts;
using Cellwright.Styles;
using Inkwright;
using Inkwright.Fonts;
using Inkwright.Text;
using Xunit;

namespace Cellwright.Pdf.Tests;

/// <summary>
/// What becomes of a character the cell's font does not have. Excel takes it from another font, so the
/// page has to as well; a box there says less than nothing, because the reader cannot tell what it was.
/// </summary>
public sealed class FontFallbackTests : IDisposable
{
    private const string Latin = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789 .,:;-#";
    private const string Emoji = "Segoe UI Emoji";
    private const string Done = "Done 😀👍 ok";

    private readonly TestFont _fonts = new();
    private readonly PdfExportOptions _options = new();

    /// <summary>Calibri is what an empty cell is set in, and a machine without it would have that to report.</summary>
    public FontFallbackTests() => _fonts
        .Install(_options, "Body", Latin)
        .Install(_options, "Calibri", Latin)
        .Install(_options, Emoji, Latin + "😀👍");

    public void Dispose() => _fonts.Dispose();

    [Theory]
    [InlineData("plain")]
    [InlineData("centred")]
    [InlineData("wrapped")]
    [InlineData("shrunk")]
    [InlineData("turned")]
    [InlineData("stacked")]
    [InlineData("rich")]
    public void AnEmojiIsDrawnWithTheFontThatHasIt(string layout)
    {
        Workbook book = Book(Done, "Body", layout switch
        {
            "centred" => Alignment.Default with { Horizontal = HorizontalAlignment.Center },
            "wrapped" => Alignment.Default with { WrapText = true },
            "shrunk" => Alignment.Default with { ShrinkToFit = true },
            "turned" => Alignment.Default with { TextRotation = 90 },
            "stacked" => Alignment.Default with { TextRotation = Alignment.StackedRotation },
            _ => Alignment.Default,
        });
        Worksheet sheet = book.Sheets[0];
        if (layout == "rich")
        {
            FontStyle body = FontStyle.Default with { Name = "Body" };
            sheet.Cell("A1").SetRichText(new RichText(new RichTextRun(Done[..6], body), new RichTextRun(Done[6..], body)));
        }

        sheet.Row(1).SetHeight(150);
        if (layout == "centred")
            sheet.Column("A").SetWidth(20);

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal("Done😀👍ok".EnumerateRunes().Count(), rendered.Letters().Count(letter => letter.Text != " "));
        Assert.All(rendered.Letters(), letter =>
            Assert.EndsWith(letter.Text is "😀" or "👍" ? "SegoeUIEmoji" : "Body", letter.FontName, StringComparison.Ordinal));
        Assert.True(rendered.Diagnostics.IsEmpty, rendered.Diagnostics.ToString());
    }

    [Fact]
    public void EveryPieceStartsWhereTheOneBeforeItEnded()
    {
        using Rendered rendered = Rendered.Of(Book(Done, "Body"), _options);

        double[] starts = [.. rendered.Letters().Select(letter => letter.Origin.X)];
        Assert.Equal(Done.EnumerateRunes().Count(), starts.Length);
        Assert.All(starts.Zip(starts.Skip(1)), pair => Assert.Equal(0.6 * FontStyle.Default.Size, pair.Second - pair.First, 2));
    }

    /// <summary>What Excel writes for SimSun in bold: the outline drawn as well, 1/35 of the size wide.</summary>
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void AFontWithoutABoldOrItalicFaceIsMadeToLookIt(bool bold, bool italic)
    {
        Workbook book = Book("Plain", "Body");
        book.Sheets[0].Cell("A1").SetStyle(CellStyle.Default with
        {
            Font = FontStyle.Default with { Name = "Body", Size = 14, Bold = bold, Italic = italic },
        });

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal(bold, rendered.Content().Contains("0.4 w", StringComparison.Ordinal));
        Assert.Equal(bold, rendered.Content().Contains("2 Tr", StringComparison.Ordinal));
        Assert.Equal(italic, rendered.Content().Contains("1 0 0.333333 1 ", StringComparison.Ordinal));
        Assert.Equal("Plain", rendered.Text().Trim());
    }

    [Theory]
    [InlineData("Body Bold", true, false)]
    [InlineData("Body Italic", false, true)]
    [InlineData("Body Bold Italic", true, true)]
    public void AFontThatHasTheFaceIsDrawnAsItIs(string face, bool bold, bool italic)
    {
        _fonts.Install(_options, face, Latin);
        Workbook book = Book("Plain", "Body");
        book.Sheets[0].Cell("A1").SetStyle(CellStyle.Default with
        {
            Font = FontStyle.Default with { Name = "Body", Bold = bold, Italic = italic },
        });

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.DoesNotContain("Tr", rendered.Content(), StringComparison.Ordinal);
        Assert.DoesNotContain("0.3333", rendered.Content(), StringComparison.Ordinal);
    }

    /// <summary>The emoji font has one face, so in bold italic text the emoji alone is imitated.</summary>
    [Fact]
    public void OnlyThePiecesThatNeedItAreImitated()
    {
        _fonts.Install(_options, "Body Bold Italic", Latin);
        Workbook book = Book(Done, "Body");
        book.Sheets[0].Cell("A1").SetStyle(CellStyle.Default with
        {
            Font = FontStyle.Default with { Name = "Body", Bold = true, Italic = true },
        });

        using Rendered rendered = Rendered.Of(book, _options);

        string[] drawing = [.. rendered.Content().Split('\n').Where(line => line.Contains("Tr", StringComparison.Ordinal) || line.Contains("Tm", StringComparison.Ordinal))];
        Assert.Equal(5, drawing.Length);
        Assert.StartsWith("1 0 0 1 ", drawing[0], StringComparison.Ordinal);
        Assert.StartsWith("1 0 0.333333 1 ", drawing[1], StringComparison.Ordinal);
        Assert.StartsWith("2 Tr", drawing[2], StringComparison.Ordinal);
        Assert.StartsWith("1 0 0 1 ", drawing[3], StringComparison.Ordinal);
        Assert.StartsWith("0 Tr", drawing[4], StringComparison.Ordinal);

        double[] starts = [.. rendered.Letters().Select(letter => letter.Origin.X)];
        Assert.All(starts.Zip(starts.Skip(1)), pair => Assert.Equal(0.6 * FontStyle.Default.Size, pair.Second - pair.First, 2));
    }

    [Fact]
    public void HeadersAndChartsTakeThemFromTheSameFont()
    {
        Workbook book = Book("Sales", "Body");
        Worksheet sheet = book.Sheets[0];
        sheet["A2"] = 5d;
        sheet["A3"] = 7d;
        sheet.PageSetup.Header = new HeaderFooterText { Default = "&L&\"Body\"&12Done 👍" };
        sheet.AddChart(ChartKind.Column, "B5:F17", "Sheet1!$A$2:$A$3", title: "Sales 😀");

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.All(["👍", "😀"], sign => Assert.EndsWith(
            "SegoeUIEmoji", Assert.Single(rendered.Letters(), letter => letter.Text == sign).FontName, StringComparison.Ordinal));
    }

    [Fact]
    public void AFontThatLooksLikeTheCellsOwnGoesFirst()
    {
        _fonts.Install(_options, "Georgia", Latin)
            .Install(_options, "Gelasio", Latin + "Ж")
            .Install(_options, "Arial", Latin + "Ж漢")
            .Install(_options, "House", Latin + "Ж漢");
        _options.FallbackFontFamily = "House";

        using Rendered rendered = Rendered.Of(Book("aЖ漢", "Georgia"), _options);

        // Georgia has a table of look-alikes, the caller's fallback comes after them, and the general
        // fonts, Arial among them, come last.
        Assert.Equal(["Georgia", "Gelasio", "House"], rendered.Letters().Select(Family));
    }

    [Fact]
    public void WhatShowsNothingLeavesNothing()
    {
        using Rendered rendered = Rendered.Of(Book("a\u2011b\u200B\tc\nd\uFE0F", "Body"), _options);

        Assert.Equal("a-b c d", string.Concat(rendered.Letters().Select(letter => letter.Text)));
        Assert.True(rendered.Diagnostics.IsEmpty, rendered.Diagnostics.ToString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ACellOfInvisibleMarksIsAnEmptyCell(bool tagged)
    {
        Workbook book = Book("\u200B\u200E", "Body");
        book.Sheets[0]["B1"] = "next";
        _options.Tagged = tagged;

        using Rendered rendered = Rendered.Of(book, _options);

        Assert.Equal("next", rendered.Text().Trim());
        Assert.True(rendered.Diagnostics.IsEmpty, rendered.Diagnostics.ToString());
    }

    /// <summary>The width decides where a line breaks and how wide a fitted column is.</summary>
    [Theory]
    [InlineData("Done", 4)]
    [InlineData("Done 😀👍 ok", 10)]
    [InlineData("D\u200Bo\u200Bn\u200Be\uFE0F", 4)]
    [InlineData("\u200B", 0)]
    [InlineData("", 0)]
    public void TextIsMeasuredInTheFontsItIsDrawnWith(string text, int letters)
    {
        _fonts.Install(_options, Emoji, Latin + "😀👍", width: 1200);
        using var pdf = PdfDocument.Create();
        TextFace face = new FontMap(pdf, _options, new PdfExportDiagnostics()).Resolve(FontStyle.Default with { Name = "Body" });

        int emoji = text.EnumerateRunes().Count(rune => rune.Value > 0xFFFF);
        Assert.Equal(((letters - emoji) * 6) + (emoji * 12), face.Measure(text, 10), 6);
    }

    [Fact]
    public void AColumnIsFittedToTheFontsOfItsLetters()
    {
        _fonts.Install(_options, Emoji, "😀", width: 1200);
        Workbook book = Book("a😀b", "Body");
        Worksheet sheet = book.Sheets[0];
        sheet["B1"] = "abcd";
        sheet.Cell("B1").SetStyle(sheet.Cell("A1").Style);

        sheet.AutoFitColumns(new AutoFitOptions { FontFiles = new Dictionary<string, string>(_options.FontFiles) });

        Assert.Equal(sheet.Column("B").Width, sheet.Column("A").Width);
    }

    [Fact]
    public void CharactersNoFontHasAreReportedOnceForTheFont()
    {
        Workbook book = Book("a\uE123b\uE124", "Body");
        Worksheet sheet = book.Sheets[0];
        sheet["A2"] = "\uE123 😀";
        sheet.Cell("A2").SetStyle(sheet.Cell("A1").Style);

        using Rendered rendered = Rendered.Of(book, _options);

        PdfExportWarning warning = Assert.Single(rendered.Diagnostics);
        Assert.Equal(PdfExportWarningKind.ContentSkipped, warning.Kind);
        Assert.Equal("Body", warning.Subject);
        Assert.Equal(
            "No available font has a glyph for 2 characters of the text in 'Body', which print as empty boxes: U+E123, U+E124.",
            warning.Message);

        _options.RefuseWhen = refused => refused.Subject == "Body";
        Assert.Throws<PdfExportRefusedException>(() => PdfExporter.Render(book, _options));
    }

    [Fact]
    public void ALongListOfMissingCharactersIsCutShort()
    {
        using Rendered rendered = Rendered.Of(Book("\uE100\uE101\uE102\uE103\uE104\uE105\uE106\uE107\uE108", "Body"), _options);

        string message = Assert.Single(rendered.Diagnostics).Message;
        Assert.Contains("9 characters", message, StringComparison.Ordinal);
        Assert.EndsWith("U+E107, \u2026.", message, StringComparison.Ordinal);
    }

    [Fact]
    public void ASymbolFontDrawsItsSignsForTheLettersTheyAreTypedWith()
    {
        _fonts.Install(_options, "Wingdings", "\uF020\uF06C\uF0FC", symbols: true);

        using Rendered rendered = Rendered.Of(Book("l ü", "Wingdings"), _options);

        Assert.Equal(["Wingdings", "Wingdings", "Wingdings"], rendered.Letters().Select(Family));
        Assert.Equal("l ü", string.Concat(rendered.Letters().Select(letter => letter.Text)));
        Assert.True(rendered.Diagnostics.IsEmpty, rendered.Diagnostics.ToString());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TheFontThatHelpsOutIsEmbeddedAsTheOthersAre(bool subset)
    {
        _options.SubsetFonts = subset;

        using Rendered rendered = Rendered.Of(Book("a😀", "Body"), _options);

        Assert.All(rendered.Letters(), letter => Assert.Equal(subset, letter.FontName.Contains('+', StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData("Calibri", "Готово 😀 ✓", "Segoe UI Emoji")]
    [InlineData("Arial", "Готово 😀 ✓", "Segoe UI Emoji")]
    [InlineData("Wingdings", "ü", "Wingdings")]
    public void TheFontsOfWindowsNeedNoOptions(string family, string text, string needed)
    {
        Assert.SkipWhen(SystemFonts.Find(family) is null || SystemFonts.Find(needed) is null, $"{family} or {needed} is not installed.");

        using Rendered rendered = Rendered.Of(Book(text, family));

        Assert.Equal(text, string.Concat(rendered.Letters().Select(letter => letter.Text)));
        Assert.True(rendered.Diagnostics.IsEmpty, rendered.Diagnostics.ToString());
    }

    private static Workbook Book(string text, string family, Alignment? alignment = null)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        sheet["A1"] = text;
        sheet.Cell("A1").SetStyle(CellStyle.Default with
        {
            Font = FontStyle.Default with { Name = family },
            Alignment = alignment ?? Alignment.Default,
        });

        return book;
    }

    private static string Family(PdfLetter letter) => letter.FontName[(letter.FontName.IndexOf('+', StringComparison.Ordinal) + 1)..];
}
