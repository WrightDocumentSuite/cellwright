using Cellwright.Styles;
using Inkwright.Text;
using Xunit;

namespace Cellwright.Pdf.Tests;

/// <summary>
/// What happens to a cell's text when it does not simply fit: wrapped, spilled, clipped, shrunk
/// or turned, and coloured by the format that rendered it.
/// </summary>
public sealed class CellTextTests
{
    private const string Long = "A sentence that is far too long for the column it sits in";

    private static void Write(Worksheet sheet, string text, bool rich, Alignment alignment)
    {
        sheet["A1"] = text;
        if (rich)
            sheet.Cell("A1").SetRichText(new RichText(
                new RichTextRun(text[..2], FontStyle.Default with { Underline = UnderlineStyle.Single }), new RichTextRun(text[2..])));

        sheet.Cell("A1").SetStyle(CellStyle.Default with { Alignment = alignment });
    }

    private static Worksheet Sheet(Workbook book) => book.Sheets.Add("Sheet1");

    private static CellStyle Wrapped => CellStyle.Default with
    {
        Alignment = Alignment.Default with { WrapText = true },
    };

    [Fact]
    public void WrappedTextGoesOntoSeveralLines()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = Long;
        sheet.Cell("A1").SetStyle(Wrapped);
        sheet.Column("A").SetWidth(12);

        using Rendered rendered = Rendered.Of(book);

        Assert.True(rendered.Lines().Count >= 4, $"the text came out on {rendered.Lines().Count} lines");
    }

    /// <summary>Alt+Enter ends the line also in a cell that has room for all of the text on one.</summary>
    [Theory]
    [InlineData(true, "\n", false, new[] { "one", "two", "three" })]
    [InlineData(true, "\r\n", false, new[] { "one", "two", "three" })]
    [InlineData(true, "\n", true, new[] { "one", "two", "three" })]
    [InlineData(false, "\n", false, new[] { "one two  three" })]
    [InlineData(false, "\n", true, new[] { "one two  three" })]
    public void ALineBreakInACellEndsTheLineWhereTextWraps(bool wrap, string end, bool rich, string[] lines)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        Write(sheet, $"one{end}two{end}{end}three", rich, Alignment.Default with { WrapText = wrap });
        sheet.Column("A").SetWidth(40);

        using Rendered rendered = Rendered.Of(book);

        Assert.Equal(lines, rendered.Lines());
        // The empty line takes its room too.
        double one = rendered.Find("one")!.Value.Y, two = rendered.Find("two")!.Value.Y, three = rendered.Find("three")!.Value.Y;
        Assert.Equal(2 * (one - two), two - three, 0.01);
    }

    /// <summary>
    /// The row keeps its height, and what does not fit is left out from the end. Excel 16 takes lines
    /// from the start until they cover the row and aligns those, so of ten lines at the bottom of a
    /// low row it prints the first or the second; the tenth, which used to be printed here, never.
    /// </summary>
    [Theory]
    [InlineData("one\ntwo\nthree\nfour", 1.5, "one")]
    [InlineData("one\ntwo\nthree\nfour", 2.5, "one two")]
    [InlineData("one\ntwo\nthree\nfour", 4.5, "one two three four")]
    [InlineData("one\ntwo\nthree\nfour", 0.7, "one")]
    [InlineData("label\n", 1.5, "label")]
    public void ARowTooLowForItsTextShowsHowItBegins(string text, double height, string shown)
    {
        foreach (VerticalAlignment vertical in Enum.GetValues<VerticalAlignment>())
        {
            foreach (bool rich in new[] { false, true })
            {
                Workbook book = Workbook.Create();
                Worksheet sheet = Sheet(book);
                Write(sheet, text, rich, Alignment.Default with { WrapText = true, Vertical = vertical });
                sheet.Row(1).SetHeight(height * 15);

                using Rendered rendered = Rendered.Of(book);

                Assert.Equal(shown, string.Join(' ', rendered.Lines()));
                if (height < 1)
                    Assert.Contains("\nW\nn\n", rendered.Content(), StringComparison.Ordinal);
            }
        }
    }

    /// <summary>
    /// A number too wide for its column is hashes also where text wraps. Broken into lines, a low row
    /// showed the first digits of it, and nothing said that there were more.
    /// </summary>
    [Fact]
    public void ANumberDoesNotWrap()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = 958123456789;
        sheet.Cell("A1").SetStyle(Wrapped.NumberFormat("0"));
        sheet["A2"] = "below";
        sheet.Column("A").SetWidth(6);

        using (Rendered rendered = Rendered.Of(book))
        {
            Assert.Matches("^#+$", rendered.Lines()[0]);
            Assert.Equal(15, rendered.Find("#")!.Value.Y - rendered.Find("b")!.Value.Y, 1.6);
        }

        sheet.AutoFitColumns();
        using Rendered fitted = Rendered.Of(book);
        Assert.Equal(["958123456789", "below"], fitted.Lines());
    }

    /// <summary>An empty line at the start goes before the text does, as it goes over the edge in Excel.</summary>
    [Theory]
    [InlineData(VerticalAlignment.Bottom, 1.5, "one")]
    [InlineData(VerticalAlignment.Center, 1.5, "one")]
    [InlineData(VerticalAlignment.Bottom, 3.5, "one two")]
    [InlineData(VerticalAlignment.Top, 2.5, "one")]
    public void EmptyLinesDoNotPushTheTextOutOfALowRow(VerticalAlignment vertical, double height, string shown)
    {
        foreach (bool rich in new[] { false, true })
        {
            Workbook book = Workbook.Create();
            Worksheet sheet = Sheet(book);
            Write(sheet, "\none\ntwo", rich, Alignment.Default with { WrapText = true, Vertical = vertical });
            sheet.Row(1).SetHeight(height * 15);

            using Rendered rendered = Rendered.Of(book);

            Assert.Equal(shown, string.Join(' ', rendered.Lines()));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AColumnIsFittedToTheWholeLineWhereTextDoesNotWrap(bool rich)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        Write(sheet, "a longer first line\nand a second one", rich, Alignment.Default);
        sheet["B1"] = "a longer first line and a second one";

        sheet.AutoFitColumns();

        Assert.Equal(sheet.Column("B").Width!.Value, sheet.Column("A").Width!.Value, 0.01);
    }

    /// <summary>A number the calendar has no date for is shown as Excel shows it, and the page goes on.</summary>
    [Fact]
    public void ANumberWithoutADateIsShownAsSigns()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = 3_000_000;
        sheet.Cell("A1").SetStyle(CellStyle.Default with { NumberFormat = "yyyy-mm-dd" });
        sheet["A2"] = 12;
        sheet.Cell("A2").SetStyle(CellStyle.Default with { NumberFormat = "General\" kg\"" });
        sheet.Column("A").SetWidth(20);

        using Rendered rendered = Rendered.Of(book);

        Assert.Contains("#####", rendered.Text(), StringComparison.Ordinal);
        Assert.Contains("12 kg", rendered.Text(), StringComparison.Ordinal);
    }

    [Fact]
    public void AWrappedRowGrowsToHoldItsLines()
    {
        Workbook tall = Workbook.Create();
        Worksheet sheet = Sheet(tall);
        sheet["A1"] = Long;
        sheet.Cell("A1").SetStyle(Wrapped);
        sheet.Column("A").SetWidth(12);
        sheet["A2"] = "Below";

        using Rendered rendered = Rendered.Of(tall);

        (double X, double Y)? first = rendered.Find("A");
        (double X, double Y)? below = rendered.Find("B");

        Assert.NotNull(first);
        Assert.NotNull(below);
        Assert.True(
            first!.Value.Y - below!.Value.Y > 40,
            "the row did not grow to hold the wrapped lines");
    }

    [Fact]
    public void ARowThatStatesItsHeightIsLeftAtIt()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = Long;
        sheet.Cell("A1").SetStyle(Wrapped);
        sheet.Column("A").SetWidth(12);
        sheet.Row(1).SetHeight(15);
        sheet["A2"] = "Below";

        using Rendered rendered = Rendered.Of(book);

        (double X, double Y)? below = rendered.Find("B");
        Assert.NotNull(below);

        // The row kept its fifteen points, so the row under it starts near the top of the page
        // rather than five wrapped lines down. A4 is 842 points tall and the margin is 54.
        double fromTop = 842 - below!.Value.Y;
        Assert.InRange(fromTop, 54, 100);

        // Only what fits the short row is drawn, and that is how the text begins.
        Assert.Equal(["A sentence", "Below"], rendered.Lines());
    }

    [Fact]
    public void TextSpillsIntoTheEmptyCellBesideIt()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = Long;
        sheet.Column("A").SetWidth(8);

        using Rendered rendered = Rendered.Of(book);

        // Nothing is in B1 or C1, so the whole sentence is drawn.
        Assert.Contains("sits in", rendered.Text(0), StringComparison.Ordinal);
    }

    [Fact]
    public void TextIsCutOffAtTheFirstNeighbourThatHoldsSomething()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = Long;
        sheet["B1"] = "Stop";
        sheet.Column("A").SetWidth(8);

        using Rendered rendered = Rendered.Of(book);

        // The neighbour is drawn and the sentence stops short of it; the two interleave in
        // extracted text, so the check is on the letters rather than on the joined line.
        Assert.NotNull(rendered.Find("S"));
        Assert.DoesNotContain("sits in", rendered.Text(0), StringComparison.Ordinal);
        Assert.DoesNotContain("column", rendered.Text(0), StringComparison.Ordinal);
    }

    [Fact]
    public void ShrinkToFitMakesTheTextSmallerRatherThanSpill()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = Long;
        sheet.Cell("A1").SetStyle(CellStyle.Default with
        {
            Alignment = Alignment.Default with { ShrinkToFit = true },
        });
        sheet.Column("A").SetWidth(12);

        using Rendered rendered = Rendered.Of(book);
        IReadOnlyList<PdfLetter> letters = rendered.Letters();

        Assert.NotEmpty(letters);
        Assert.Contains("sits in", rendered.Text(0), StringComparison.Ordinal);

        // Everything is on one line, and that line ends inside the column.
        Assert.Single(rendered.Lines());
        Assert.True(letters.Max(letter => letter.Origin.X + letter.Width) < 130);
    }

    [Fact]
    public void AnIndentMovesTheTextInFromTheEdge()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "x";
        sheet["A2"] = "x";
        sheet.Cell("A2").SetStyle(CellStyle.Default with
        {
            Alignment = Alignment.Default with { Indent = 2 },
        });
        sheet.Column("A").SetWidth(20);

        using Rendered rendered = Rendered.Of(book);
        IReadOnlyList<PdfLetter> letters = [.. rendered.Letters().Where(letter => letter.Text == "x")];

        Assert.Equal(2, letters.Count);
        Assert.True(letters.Max(letter => letter.Origin.X) - letters.Min(letter => letter.Origin.X) > 10);
    }

    [Fact]
    public void ANegativeNumberTakesTheColourItsFormatNames()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = -5d;
        sheet.Cell("A1").SetStyle(CellStyle.Default with { NumberFormat = "#,##0;[Red]-#,##0" });
        sheet.Column("A").SetWidth(12);

        using Rendered rendered = Rendered.Of(book);

        Assert.Contains("1 0 0 rg", rendered.Content(), StringComparison.Ordinal);
    }

    [Fact]
    public void TurnedTextIsDrawnUnderAMatrix()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "Turned";
        sheet.Cell("A1").SetStyle(CellStyle.Default with
        {
            Alignment = Alignment.Default with { TextRotation = 90 },
        });
        sheet.Row(1).SetHeight(60);

        using Rendered rendered = Rendered.Of(book);
        IReadOnlyList<PdfLetter> letters = rendered.Letters();

        Assert.NotEmpty(letters);

        // Turned text stacks up the page rather than across it.
        double spreadX = letters.Max(l => l.Origin.X) - letters.Min(l => l.Origin.X);
        double spreadY = letters.Max(l => l.Origin.Y) - letters.Min(l => l.Origin.Y);
        Assert.True(spreadY > spreadX, $"the text was not turned: {spreadX:0.0} across, {spreadY:0.0} down");
    }

    [Fact]
    public void StackedTextPutsOneLetterUnderAnother()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "ABC";
        sheet.Cell("A1").SetStyle(CellStyle.Default with
        {
            Alignment = Alignment.Default with { TextRotation = Alignment.StackedRotation },
        });
        sheet.Row(1).SetHeight(60);

        using Rendered rendered = Rendered.Of(book);
        IReadOnlyList<PdfLetter> letters = rendered.Letters();

        Assert.Equal(3, letters.Count);
        Assert.Equal(3, letters.Select(letter => Math.Round(letter.Origin.Y)).Distinct().Count());
    }

    [Fact]
    public void HebrewInACellIsDrawnFromTheRight()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "\u05E9\u05DC\u05D5\u05DD";
        sheet.Column("A").SetWidth(20);
        if (OperatingSystem.IsLinux())
        {
            // Carlito preserves Calibri's metrics but does not contain Hebrew glyphs.
            // The bidi assertion needs a face with the script under test.
            sheet.Cell("A1").SetStyle(CellStyle.Default with
            {
                Font = FontStyle.Default with { Name = "DejaVu Sans" },
            });
        }

        using Rendered rendered = Rendered.Of(book);
        IReadOnlyList<PdfLetter> letters = [.. rendered.Letters().Where(l => l.Text.Length == 1 && l.Text[0] >= '\u0590')];

        Assert.NotEmpty(letters);

        // The first letter read — shin — is the rightmost letter drawn.
        Assert.Equal("\u05E9", letters.OrderByDescending(letter => letter.Origin.X).First().Text);
    }

    [Fact]
    public void AHyperlinkBecomesAClickableArea()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "Follow me";
        sheet.Hyperlinks.Add(Hyperlink.ToUrl(RangeRef.Parse("A1"), "https://example.org/"));

        using Rendered rendered = Rendered.Of(book);

        Assert.NotEmpty(rendered.Document.Pages[0].Annotations);
        AssertClickable(rendered, "Follow me");
    }

    [Fact]
    public void AClickableAreaFollowsItsCellWhenTheSheetIsScaled()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "Follow me";
        sheet.Hyperlinks.Add(Hyperlink.ToUrl(RangeRef.Parse("A1"), "https://example.org/"));
        sheet.PageSetup.Scale = 60;

        using Rendered rendered = Rendered.Of(book);

        AssertClickable(rendered, "Follow me");
    }

    [Fact]
    public void AClickableAreaFollowsItsCellWhenTheGridIsCentred()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "Follow me";
        sheet.Hyperlinks.Add(Hyperlink.ToUrl(RangeRef.Parse("A1"), "https://example.org/"));
        sheet.PageSetup.CenterHorizontally = true;
        sheet.PageSetup.CenterVertically = true;

        using Rendered rendered = Rendered.Of(book);

        AssertClickable(rendered, "Follow me");
    }

    /// <summary>
    /// The clickable area has to sit over the text it belongs to. An annotation is read in page
    /// space, so nothing the content stream does to the grid reaches it: the scale and the place
    /// the grid was put on the paper have to be in the rectangle already.
    /// </summary>
    private static void AssertClickable(Rendered rendered, string text)
    {
        Inkwright.PdfRectangle area = rendered.Document.Pages[0].Annotations[0].Rectangle;
        (double X, double Y) at = rendered.Find(text)
            ?? throw new Xunit.Sdk.XunitException($"'{text}' was not drawn at all");

        Assert.True(
            at.X >= area.Left && at.X <= area.Right && at.Y >= area.Bottom && at.Y <= area.Top,
            $"the text at ({at.X:0.#}, {at.Y:0.#}) is outside the clickable area " +
            $"[{area.Left:0.#}…{area.Right:0.#}, {area.Bottom:0.#}…{area.Top:0.#}]");
    }

    [Fact]
    public void ALinkInsideTheWorkbookPointsToTheTargetPageAndUnprintedTargetIsDiagnosed()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet1 = Sheet(book);
        sheet1["A1"] = "Go to Sheet2";
        sheet1["A2"] = "Go to Hidden";
        Worksheet sheet2 = book.Sheets.Add("Sheet2");
        sheet2["B2"] = "Destination";
        Worksheet hidden = book.Sheets.Add("Hidden");
        hidden["A1"] = "Not printed";
        hidden.IsHidden = true;

        sheet1.Hyperlinks.Add(Hyperlink.ToLocation(RangeRef.Parse("A1"), "Sheet2!B2"));
        sheet1.Hyperlinks.Add(Hyperlink.ToLocation(RangeRef.Parse("A2"), "Hidden!A1"));

        using Rendered rendered = Rendered.Of(book);

        Inkwright.Annotations.PdfLinkAnnotation link = Assert.Single(
            rendered.Document.Pages[0].Annotations.OfType<Inkwright.Annotations.PdfLinkAnnotation>());
        Assert.Equal(1, link.DestinationPageIndex);

        Assert.Contains(
            rendered.Diagnostics,
            warning => warning.Kind == PdfExportWarningKind.ContentSkipped && warning.Subject == "internal-link");
    }

    [Fact]
    public void DiagonalTextIsDrawnAtItsStatedAngleWithoutApproximationDiagnostic()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "Diagonal";
        sheet.Cell("A1").SetStyle(CellStyle.Default with
        {
            Alignment = Alignment.Default with { TextRotation = 45 },
        });
        sheet.Column("A").SetWidth(20);
        sheet.Row(1).SetHeight(60);

        using Rendered rendered = Rendered.Of(book);
        Assert.DoesNotContain(rendered.Diagnostics, warning => warning.Subject == "rotation");

        IReadOnlyList<PdfLetter> letters = rendered.Letters();
        Assert.True(letters.Count >= 4);
        double spreadX = letters.Max(l => l.Origin.X) - letters.Min(l => l.Origin.X);
        double spreadY = letters.Max(l => l.Origin.Y) - letters.Min(l => l.Origin.Y);
        Assert.True(spreadX > 5 && spreadY > 5, $"Expected diagonal spread in both X ({spreadX:0.0}) and Y ({spreadY:0.0}).");
    }

    [Fact]
    public void AnUnderlineIsRuledUnderTheText()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        sheet["A1"] = "Underlined";
        sheet.Cell("A1").SetStyle(CellStyle.Default with
        {
            Font = FontStyle.Default with { Underline = UnderlineStyle.Single },
        });

        using Rendered rendered = Rendered.Of(book);

        Assert.Contains("\nS\n", rendered.Content(), StringComparison.Ordinal);
    }

    [Fact]
    public void RichTextRunsAreDrawnWithTheirOwnFontsAndColours()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book);
        FontStyle baseFont = sheet.Cell("A1").StyleValue.Font;
        FontStyle redBold = baseFont with
        {
            Bold = true,
            Color = ExcelColor.FromRgb(0xFF, 0x00, 0x00),
            Underline = UnderlineStyle.Single,
        };

        sheet.Cell("A1").SetRichText(RichText.Empty
            .Append("Total: ")
            .Append("42", redBold));
        sheet.Column("A").SetWidth(20);

        using Rendered rendered = Rendered.Of(book);

        Assert.Contains("Total: 42", rendered.Text(0), StringComparison.Ordinal);
        // The second run sets a red fill colour (1 0 0 rg) and draws an underline stroke (S).
        Assert.Contains("1 0 0 rg", rendered.Content(), StringComparison.Ordinal);
        Assert.Contains("\nS\n", rendered.Content(), StringComparison.Ordinal);
    }
}
