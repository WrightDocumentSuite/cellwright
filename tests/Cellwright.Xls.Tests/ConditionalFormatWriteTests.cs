using System.Buffers.Binary;
using Cellwright.Styles;
using Cellwright.Xls.Reading;
using Xunit;

namespace Cellwright.Xls.Tests;

/// <summary>
/// Writing conditional formatting to .xls and reading it back: the rules the classic records can
/// carry, the ones that are lowered to a formula on the way, and the ones that are reported
/// rather than approximated.
/// </summary>
public sealed class ConditionalFormatWriteTests
{
    private static async Task<Worksheet> RoundTripAsync(Workbook book, List<WorkbookWarning>? warnings = null)
    {
        using var stream = new MemoryStream();
        await XlsWorkbook.SaveAsync(
            book,
            stream,
            new XlsSaveOptions { OnWarning = warnings is null ? null : warnings.Add },
            TestContext.Current.CancellationToken);

        stream.Position = 0;
        Workbook read = await XlsWorkbook.LoadAsync(stream, options: null, TestContext.Current.CancellationToken);

        return read.Sheets[0];
    }

    private static Worksheet Build(Workbook book)
    {
        Worksheet sheet = book.Sheets.Add("Sheet1");
        for (int row = 1; row <= 5; row++)
            sheet[row, 1] = row * 100;

        return sheet;
    }

    [Fact]
    public async Task AComparisonRuleSurvivesTheRoundTrip()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
            "A1:A5", 250, new DifferentialStyle { Bold = true }));

        Worksheet read = await RoundTripAsync(book);

        ConditionalFormatRule rule = Assert.Single(read.ConditionalFormats);
        Assert.Equal(ConditionalFormatType.CellIs, rule.Type);
        Assert.Equal(ConditionalOperator.GreaterThan, rule.Operator);
        Assert.Equal("A1:A5", rule.Ranges[0].ToString());
        Assert.True(rule.Style!.Bold);
    }

    [Fact]
    public async Task ABetweenRuleKeepsBothOfItsOperands()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellBetween(
            "A1:A5", 150, 350, DifferentialStyle.Good));

        Worksheet read = await RoundTripAsync(book);

        ConditionalFormatRule rule = Assert.Single(read.ConditionalFormats);
        Assert.Equal(ConditionalOperator.Between, rule.Operator);
        Assert.Equal(2, rule.Formulas.Count);
        Assert.Equal("150", rule.Formulas[0]);
        Assert.Equal("350", rule.Formulas[1]);
    }

    [Fact]
    public async Task AFormulaRuleSurvivesAsItself()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.Expression(
            "A1:A5", "A1>250", DifferentialStyle.Bad));

        Worksheet read = await RoundTripAsync(book);

        ConditionalFormatRule rule = Assert.Single(read.ConditionalFormats);
        Assert.Equal(ConditionalFormatType.Expression, rule.Type);
        Assert.Equal("A1>250", rule.Formulas[0]);
    }

    [Fact]
    public async Task TheColoursOfAFormatSurvive()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
            "A1:A5", 250, DifferentialStyle.Bad));

        Worksheet read = await RoundTripAsync(book);
        DifferentialStyle style = read.ConditionalFormats[0].Style!;

        Assert.Equal(DifferentialStyle.Bad.FontColor.Argb & 0xFFFFFF, style.FontColor.Argb & 0xFFFFFF);
        Assert.Equal(DifferentialStyle.Bad.FillColor.Argb & 0xFFFFFF, style.FillColor.Argb & 0xFFFFFF);
    }

    [Fact]
    public async Task APropertyTheRuleNeverMentionedIsNotResetOnTheWayBack()
    {
        // The "unchanged" bits are the whole point of a differential format: a rule that only
        // sets the fill must not come back also claiming to unset bold.
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
            "A1:A5", 250, new DifferentialStyle { FillColor = ExcelColor.FromRgb(0xFF, 0xC7, 0xCE) }));

        Worksheet read = await RoundTripAsync(book);
        DifferentialStyle style = read.ConditionalFormats[0].Style!;

        Assert.Null(style.Bold);
        Assert.Null(style.Italic);
        Assert.Null(style.Underline);
        Assert.Null(style.Strikethrough);
        Assert.True(style.FontColor.IsAuto);
        Assert.False(style.FillColor.IsAuto);
    }

    [Fact]
    public async Task AnItalicRuleComesBackItalicAndNotBold()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
            "A1:A5", 250, new DifferentialStyle { Italic = true, Strikethrough = true }));

        Worksheet read = await RoundTripAsync(book);
        DifferentialStyle style = read.ConditionalFormats[0].Style!;

        Assert.True(style.Italic);
        Assert.True(style.Strikethrough);
        Assert.Null(style.Bold);
    }

    [Fact]
    public async Task ANumberFormatOfARuleSurvives()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
            "A1:A5", 250, new DifferentialStyle { NumberFormat = "0.00%" }));

        Worksheet read = await RoundTripAsync(book);

        Assert.Equal("0.00%", read.ConditionalFormats[0].Style!.NumberFormat);
    }

    [Fact]
    public async Task ATextRuleIsLoweredToTheFormulaItMeans()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.Containing(
            "A1:A5", "overdue", DifferentialStyle.Bad));

        var warnings = new List<WorkbookWarning>();
        Worksheet read = await RoundTripAsync(book, warnings);

        // The classic records have no "contains text" condition, so it arrives as the formula
        // Excel itself writes for that rule — which is not a loss, just a different spelling.
        ConditionalFormatRule rule = Assert.Single(read.ConditionalFormats);
        Assert.Equal(ConditionalFormatType.Expression, rule.Type);
        Assert.Contains("SEARCH", rule.Formulas[0], StringComparison.Ordinal);
        Assert.Contains("overdue", rule.Formulas[0], StringComparison.Ordinal);
        Assert.DoesNotContain(warnings, w => w.Code == "ConditionalFormatsNotWritten");
    }

    [Fact]
    public async Task ABlanksRuleIsLoweredToo()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(new ConditionalFormatRule
        {
            Ranges = [RangeRef.Parse("A1:A5")],
            Type = ConditionalFormatType.ContainsBlanks,
            Style = DifferentialStyle.Neutral,
        });

        Worksheet read = await RoundTripAsync(book);

        Assert.Contains("TRIM", read.ConditionalFormats[0].Formulas[0], StringComparison.Ordinal);
    }

    [Fact]
    public async Task AGradedRuleIsReportedRatherThanApproximated()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.Scale("A1:A5", ColorScale.RedYellowGreen));

        var warnings = new List<WorkbookWarning>();
        Worksheet read = await RoundTripAsync(book, warnings);

        Assert.Empty(read.ConditionalFormats);
        Assert.Contains(warnings, w => w.Code == "ConditionalFormatsNotWritten");
    }

    [Fact]
    public async Task TheRulesThatCanBeWrittenAreWrittenEvenBesideOnesThatCannot()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
            "A1:A5", 250, DifferentialStyle.Bad));
        sheet.ConditionalFormats.Add(ConditionalFormatRule.Bars("A1:A5", new DataBar()));

        var warnings = new List<WorkbookWarning>();
        Worksheet read = await RoundTripAsync(book, warnings);

        Assert.Single(read.ConditionalFormats);
        Assert.Equal(ConditionalFormatType.CellIs, read.ConditionalFormats[0].Type);
        Assert.Contains(warnings, w => w.Code == "ConditionalFormatsNotWritten");
    }

    [Fact]
    public async Task MoreThanThreeRulesOverOneRangeAreSplitAcrossGroups()
    {
        // A CondFmt counts its rules in a field that allows three, so a fourth needs a group of
        // its own rather than to be dropped.
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        for (int i = 1; i <= 5; i++)
        {
            sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
                "A1:A5", i * 100, new DifferentialStyle { Bold = true }));
        }

        Worksheet read = await RoundTripAsync(book);

        Assert.Equal(5, read.ConditionalFormats.Count);
    }

    [Fact]
    public async Task RulesOverDifferentRangesBecomeDifferentGroups()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Build(book);
        sheet[1, 2] = 1;
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
            "A1:A5", 250, DifferentialStyle.Bad));
        sheet.ConditionalFormats.Add(ConditionalFormatRule.CellLessThan(
            "B1:B5", 5, DifferentialStyle.Good));

        Worksheet read = await RoundTripAsync(book);

        Assert.Equal(2, read.ConditionalFormats.Count);
        Assert.Equal("A1:A5", read.ConditionalFormats[0].Ranges[0].ToString());
        Assert.Equal("B1:B5", read.ConditionalFormats[1].Ranges[0].ToString());
    }

    [Fact]
    public async Task ASheetWithoutRulesSaysNothingAboutThem()
    {
        Workbook book = Workbook.Create();
        Build(book);

        var warnings = new List<WorkbookWarning>();
        Worksheet read = await RoundTripAsync(book, warnings);

        Assert.Empty(read.ConditionalFormats);
        Assert.DoesNotContain(warnings, w => w.Code == "ConditionalFormatsNotWritten");
    }

    /// <summary>
    /// What a rule leaves alone has to be said the way Excel says it. These are the records it writes for the
    /// same rules. A height of zero in the font hides the text of the cell, and a line in a colour that is not
    /// there makes Excel refuse the file, and reading the record back shows neither.
    /// </summary>
    [Theory]
    [InlineData("bold", "ffff3f840280", "ffffffff00000000bc02ffffff000000ffffffff00000000feffffff010000000100000000000000010000000000000000000000 0100")]
    [InlineData("italic", "ffff3f840280", "ffffffff02000000ffffffffff000000ffffffff00000000fdffffff010000000100000001000000010000000000000000000000 0100")]
    [InlineData("strike", "ffff3f840280", "ffffffff80000000ffffffffff000000ffffffff000000007fffffff010000000100000001000000010000000000000000000000 0100")]
    [InlineData("underline", "ffff3f840280", "ffffffff00000000ffffffff01000000ffffffff00000000fbffffff010000000000000001000000010000000000000000000000 0100")]
    [InlineData("hair", "ffdf3f900280", "0070000000200000")]
    [InlineData("frame", "ffc33f900280", "1111402040200000")]
    public async Task ARuleIsWrittenInTheBytesOfExcel(string kind, string flags, string block)
    {
        DifferentialStyle style = kind switch
        {
            "bold" => new() { Bold = true },
            "italic" => new() { Italic = true },
            "strike" => new() { Strikethrough = true },
            "underline" => new() { Underline = true },
            "hair" => new() { Border = new BorderStyle { Bottom = new BorderEdge(BorderLineStyle.Hair, default) } },
            _ => new() { Border = BorderStyle.All(BorderEdge.Thin) },
        };

        byte[] rule = await RuleOfAsync(style);

        // Between the flags and a font there are 64 bytes for its name, which Excel does not clean.
        string name = block.Length > 16 ? new string('0', 128) : "";
        Assert.Equal("020002000000" + flags + name + block.Replace(" ", "", StringComparison.Ordinal) + "1d01", Convert.ToHexStringLower(rule));
    }

    /// <summary>The background of the pattern is what Excel paints with, and a palette slot is where it looks for it.</summary>
    [Fact]
    public async Task TheFillOfARuleIsTheBackgroundOfItsPattern()
    {
        byte[] rule = await RuleOfAsync(new DifferentialStyle { FillColor = ExcelColor.FromRgb(0xFF, 0xC7, 0xCE) });

        uint flags = BinaryPrimitives.ReadUInt32LittleEndian(rule.AsSpan(6));
        int colours = XlsFileBytes.U16(rule, rule.Length - 4);
        Assert.Equal(0x20000u, flags & 0x70000);        // The pattern and the background are stated, the foreground is not.
        Assert.Equal(64, colours & 0x7F);
        Assert.InRange(colours >> 7, 8, 63);
    }

    /// <summary>The forms a file can state a fill in, with the colours in slots 10 (red) and 13 (yellow).</summary>
    [Theory]
    [InlineData(0x30000u, 0, 64, 13, 13)]               // Excel's own presets: a background and no pattern.
    [InlineData(0x00000u, 1, 10, 13, 13)]
    [InlineData(0x20000u, 1, 64, 13, 13)]
    [InlineData(0x00000u, 17, 10, 13, 13)]
    [InlineData(0x40000u, 1, 10, 127, 10)]              // Cellwright up to 0.5.4.
    [InlineData(0x20000u, 0, 64, 13, null)]             // Stated to have no pattern.
    public void TheFillOfARuleIsReadHoweverItIsStated(uint unused, int pattern, int foreground, int background, int? expected)
    {
        var body = new byte[10];
        BinaryPrimitives.WriteUInt32LittleEndian(body, 0x20000000 | unused);
        BinaryPrimitives.WriteUInt16LittleEndian(body.AsSpan(6), (ushort)(pattern << 10));
        BinaryPrimitives.WriteUInt16LittleEndian(body.AsSpan(8), (ushort)(foreground | (background << 7)));
        int offset = 0;

        DifferentialStyle style = DifferentialFormat.Read(body, ref offset, globals: null);

        Assert.Equal(expected is int slot ? ExcelColor.FromIndexed(slot) : ExcelColor.Auto, style.FillColor);
        Assert.Equal(body.Length, offset);
    }

    private static async Task<byte[]> RuleOfAsync(DifferentialStyle style)
    {
        Workbook book = Workbook.Create();
        Build(book).ConditionalFormats.Add(ConditionalFormatRule.Expression("A1", "TRUE", style));
        using var stream = new MemoryStream();
        await XlsWorkbook.SaveAsync(book, stream, options: null, TestContext.Current.CancellationToken);
        return Assert.Single(XlsFileBytes.RecordsOf(stream.ToArray()), static record => record.Type == 0x1B1).Data;
    }
}
