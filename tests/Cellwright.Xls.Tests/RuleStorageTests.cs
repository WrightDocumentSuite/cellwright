using Cellwright.Styles;
using Xunit;
using static Cellwright.Xls.Tests.XlsFileBytes;

namespace Cellwright.Xls.Tests;

/// <summary>
/// How conditional formats and validations are kept in the old format: the order of the rules,
/// the cell their references count from, and what lies out of its reach.
/// </summary>
public sealed class RuleStorageTests
{
    private const int CfEx = 0x87B, Dv = 0x1BE;

    private readonly List<WorkbookWarning> _warnings = [];
    private byte[] _file = [];

    private async Task<Worksheet> RoundTripAsync(Workbook book)
    {
        using var written = new MemoryStream();
        await book.SaveXlsAsync(written, new XlsSaveOptions { OnWarning = _warnings.Add }, TestContext.Current.CancellationToken);
        _file = written.ToArray();
        return await ReadAsync(_file);
    }

    private static async Task<Worksheet> ReadAsync(byte[] file)
    {
        using var stream = new MemoryStream(file);
        return (await Spreadsheet.LoadAsync(stream, options: null, TestContext.Current.CancellationToken)).Sheets[0];
    }

    private static ConditionalFormatRule Rule(string ranges, string formula, int priority = 1, bool stops = false) => new()
    {
        Ranges = DataValidation.ParseRanges(ranges),
        Type = ConditionalFormatType.Expression,
        Formulas = [formula],
        Style = DifferentialStyle.Good,
        Priority = priority,
        StopIfTrue = stops,
    };

    private static string[] TurnsOf(Worksheet sheet) =>
        [.. sheet.ConditionalFormats.OrderBy(static rule => rule.Priority).Select(static rule => $"{rule.Formulas[0]}{(rule.StopIfTrue ? " stops" : "")}")];

    /// <summary>
    /// The records keep the rules of the same cells together. Which rule of the sheet comes first
    /// and whether it is the last one looked at stands in a later record of its own.
    /// </summary>
    [Fact]
    public async Task RulesKeepTheirTurnsAndWhetherTheyStop()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.ConditionalFormats.Add(Rule("A1:A5", "A1>1", priority: 1));
        sheet.ConditionalFormats.Add(Rule("B1:B5", "B1>2", priority: 2, stops: true));
        sheet.ConditionalFormats.Add(Rule("A1:A5", "A1>3", priority: 3, stops: true));
        sheet.ConditionalFormats.Add(Rule("B1:B5", "B1>4", priority: 4));

        Worksheet read = await RoundTripAsync(sheet.Workbook);

        Assert.Equal(["A1>1", "B1>2 stops", "A1>3 stops", "B1>4"], TurnsOf(read));
    }

    /// <summary>
    /// A file from before Excel 2007 has no such record. There every rule was the last one looked
    /// at as soon as it held, and they came in the order of the file.
    /// </summary>
    [Fact]
    public async Task RulesOfAnOlderExcelStop()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.ConditionalFormats.Add(Rule("A1:A5", "A1>1", priority: 1));
        sheet.ConditionalFormats.Add(Rule("B1:B5", "B1>2", priority: 2));
        sheet.ConditionalFormats.Add(Rule("A1:A5", "A1>3", priority: 3));
        await RoundTripAsync(sheet.Workbook);

        List<(int Type, byte[] Data)> records = RecordsOf(_file);
        Assert.Equal(3, records.RemoveAll(static record => record.Type == CfEx));
        Worksheet read = await ReadAsync(await FileOfAsync(records));

        Assert.Equal(["A1>1 stops", "A1>3 stops", "B1>2 stops"], TurnsOf(read));
    }

    /// <summary>
    /// The formula of a rule over several ranges is written for the top left cell of the
    /// rectangle around all of them, be it one of its cells or not.
    /// </summary>
    [Fact]
    public async Task ReferencesCountFromTheCornerAroundAllRanges()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.ConditionalFormats.Add(Rule("C5:C9 A7:A8", "A5>1"));
        sheet.Validations.Add(DataValidation.Custom("D5:D9 B2:B3", "$A2<>C2"));

        Worksheet read = await RoundTripAsync(sheet.Workbook);

        Assert.Empty(_warnings);
        ConditionalFormatRule rule = Assert.Single(read.ConditionalFormats);
        Assert.Equal("A5>1", Assert.Single(rule.Formulas));
        Assert.Equal(["C5:C9", "A7:A8"], rule.Ranges.Select(static range => range.ToString()));
        Assert.Equal("$A2<>C2", Assert.Single(read.Validations).Formula1);
    }

    /// <summary>
    /// Excel reads the distance of a relative reference as a signed number of a few bits: one
    /// column more than 127 to the right would come out to the left.
    /// </summary>
    [Theory]
    [InlineData("DX1>0", true)]
    [InlineData("DY1>0", false)]
    [InlineData("$DY1>0", true)]
    [InlineData("A32768>0", true)]
    [InlineData("A32769>0", false)]
    [InlineData("A$32769>0", true)]
    [InlineData("SUM($A:$C)>0", true)]
    public async Task ReferencesOfAFormatReachAsFarAsExcelReadsThem(string formula, bool isKept)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.ConditionalFormats.Add(Rule("A1:A5", formula, priority: 1));
        sheet.ConditionalFormats.Add(Rule("A1:A5", "A1>1", priority: 2));

        Worksheet read = await RoundTripAsync(sheet.Workbook);

        Assert.Equal(isKept ? [formula, "A1>1"] : ["A1>1"], read.ConditionalFormats.Select(static rule => rule.Formulas[0]));
        Assert.Equal(isKept ? [] : ["ConditionalFormatsNotWritten"], _warnings.Select(static warning => warning.Code));
    }

    /// <summary>The distances of a validation go round the edge of the grid instead, so that any cell is in reach.</summary>
    [Theory]
    [InlineData("A1:A5", "DY1>0")]
    [InlineData("A1:A5", "A65536>0")]
    [InlineData("IV60000", "A1>0")]
    public async Task ReferencesOfAValidationReachEverywhere(string range, string formula)
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.Validations.Add(DataValidation.Custom(range, formula));

        Worksheet read = await RoundTripAsync(sheet.Workbook);

        Assert.Empty(_warnings);
        Assert.Equal(formula, Assert.Single(read.Validations).Formula1);
    }

    /// <summary>One record names about a thousand ranges at most; the rest go into rules of their own.</summary>
    [Fact]
    public async Task AValidationOverThousandsOfRangesIsDivided()
    {
        const int Count = 2_500;
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        string ranges = string.Join(' ', Enumerable.Range(1, Count).Select(static i => $"B{2 * i}"));
        sheet.Validations.Add(DataValidation.Custom(ranges, "A2>0"));

        Worksheet read = await RoundTripAsync(sheet.Workbook);

        Assert.Empty(_warnings);
        Assert.True(read.Validations.Count > 1, "One record cannot hold them.");
        Assert.All(RecordsOf(_file).Where(static record => record.Type == Dv), static record => Assert.True(record.Data.Length <= 8_224));
        Assert.Equal(Count, read.Validations.SelectMany(static rule => rule.Ranges).Distinct().Count());

        // Each says the same of its own cells.
        Assert.All(read.Validations, static rule => Assert.Equal($"A{rule.Ranges.Min(static range => range.Start.Row)}>0", rule.Formula1));
    }

    /// <summary>A rule with a formula that says nothing any more would let everything pass.</summary>
    [Fact]
    public async Task AValidationThatCannotBeReadIsReported()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.Validations.Add(DataValidation.Custom("A1:A5", "A1>7"));
        sheet.Validations.Add(DataValidation.Custom("B1:B5", "B1>0"));
        await RoundTripAsync(sheet.Workbook);

        // The operator of the first formula becomes a token no Excel writes.
        List<(int Type, byte[] Data)> records = RecordsOf(_file);
        byte[] rule = records.First(static record => record.Type == Dv).Data;
        rule[rule.AsSpan().IndexOf((ReadOnlySpan<byte>)[0x1E, 0x07, 0x00, 0x0D]) + 3] = 0x1A;
        using var stream = new MemoryStream(await FileOfAsync(records));
        Workbook read = await Spreadsheet.LoadAsync(
            stream, new XlsLoadOptions { OnWarning = _warnings.Add }, TestContext.Current.CancellationToken);

        Assert.Equal("B1>0", Assert.Single(read.Sheets[0].Validations).Formula1);
        Assert.Equal("UndecodedValidation", Assert.Single(_warnings).Code);
    }

    /// <summary>What a rule has no room for is left out and reported, and the others stay.</summary>
    [Fact]
    public async Task RulesWithoutAnEncodingAreReported()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        sheet.ConditionalFormats.Add(Rule("A1:A5", "SUM({1,2}*A1)>1", priority: 1));
        sheet.ConditionalFormats.Add(Rule("A1:A5", "A70000>1", priority: 2));
        sheet.ConditionalFormats.Add(Rule("A1:A5", "A1>1", priority: 3));
        sheet.Validations.Add(DataValidation.Custom("A1:A5", "OR(A1={1,2})"));
        sheet.Validations.Add(DataValidation.List("B1:B5", $"\"{new string('x', 256)}\""));
        sheet.Validations.Add(DataValidation.Custom("C1:C5", "C1>0"));

        Worksheet read = await RoundTripAsync(sheet.Workbook);

        Assert.Equal("A1>1", Assert.Single(Assert.Single(read.ConditionalFormats).Formulas));
        Assert.Equal("C1>0", Assert.Single(read.Validations).Formula1);
        Assert.Equal(["ConditionalFormatsNotWritten", "UnwritableFormula", "UnwritableFormula"], _warnings.Select(static warning => warning.Code).Order());
        Assert.Contains(_warnings, static warning => warning.Message.Contains("2 conditional", StringComparison.Ordinal));
    }
}
