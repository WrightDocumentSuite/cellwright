using System.Buffers.Binary;
using System.Collections.Concurrent;
using Xunit;

namespace Cellwright.Xls.Tests;

/// <summary>Damaged <c>.xls</c> files the fuzzer found, made again from sound ones.</summary>
public sealed class DamagedWorkbookTests
{
    [Fact]
    public async Task ATruncatedStringTableLeavesTheRestOfItsCellsEmpty()
    {
        const int StringTable = 0x00FC;
        CancellationToken stop = TestContext.Current.CancellationToken;
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Data");
        sheet["A1"] = "a word that stays";
        sheet["A2"] = "a word that is lost";
        sheet["A3"] = 5;

        using var saved = new MemoryStream();
        await XlsWorkbook.SaveAsync(book, saved, options: null, stop);
        List<(int Type, byte[] Data)> records = XlsFileBytes.RecordsOf(saved.ToArray());

        // The table ends after its first string and still promises two.
        int table = records.FindIndex(record => record.Type == StringTable);
        byte[] strings = records[table].Data;
        Assert.Equal(2, BinaryPrimitives.ReadInt32LittleEndian(strings.AsSpan(4)));
        records[table] = (StringTable, strings[..(8 + 3 + "a word that stays".Length)]);

        var warnings = new List<WorkbookWarning>();
        using var damaged = new MemoryStream(await XlsFileBytes.FileOfAsync(records));
        Workbook read = await XlsWorkbook.LoadAsync(damaged, new XlsLoadOptions { OnWarning = warnings.Add }, stop);

        Assert.Equal("a word that stays", read.Sheets[0]["A1"].GetText());
        Assert.Equal("", read.Sheets[0]["A2"].GetText());
        Assert.Equal(5, read.Sheets[0]["A3"].GetNumber());
        Assert.Contains(warnings, warning => warning.Code == "TruncatedSst");
    }

    /// <summary>
    /// Merges past the last column kept the program busy for ever: the warning about them could not
    /// be put into words. Whatever else lies outside the sheet would be saved with an empty address.
    /// </summary>
    [Fact]
    public async Task RangesOutsideTheSheetAreDropped()
    {
        const int Merges = 0x00E5, Link = 0x01B8, Rule = 0x01BE;
        CancellationToken stop = TestContext.Current.CancellationToken;
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Data");
        sheet["A1"] = "stays";
        sheet.Merge(RangeRef.Parse("A1:B2"));
        sheet.Merge(RangeRef.Parse("D1:E2"));
        sheet.Merge(RangeRef.Parse("D4:E5"));
        sheet.Hyperlinks.Add(RangeRef.Parse("A3"), "https://example.com/stays");
        sheet.Hyperlinks.Add(RangeRef.Parse("A4"), "https://example.com/lost");
        sheet.Validations.Add(DataValidation.List("C1:C5 C7:C9", "\"yes,no\""));

        using var saved = new MemoryStream();
        await XlsWorkbook.SaveAsync(book, saved, options: null, stop);
        List<(int Type, byte[] Data)> records = XlsFileBytes.RecordsOf(saved.ToArray());

        // A range is four numbers: the first and the last row, the first and the last column.
        byte[] merges = records.Single(record => record.Type == Merges).Data;
        SetColumns(merges.AsSpan(2 + 8), 0xC000);
        SetColumns(merges.AsSpan(2 + 16), 0xC000);
        SetColumns(records.Last(record => record.Type == Link).Data, 0xC000);
        byte[] rule = records.Single(record => record.Type == Rule).Data;
        SetColumns(rule.AsSpan(rule.Length - 8), 0xC000);

        var warnings = new List<WorkbookWarning>();
        using var damaged = new MemoryStream(await XlsFileBytes.FileOfAsync(records));
        Workbook read = await XlsWorkbook.LoadAsync(damaged, new XlsLoadOptions { OnWarning = warnings.Add }, stop);

        Worksheet result = read.Sheets[0];
        Assert.Equal([RangeRef.Parse("A1:B2")], result.MergedRanges);
        Assert.Equal(RangeRef.Parse("A3"), Assert.Single(result.Hyperlinks).Range);
        Assert.Equal([RangeRef.Parse("C1:C5")], Assert.Single(result.Validations).Ranges);
        Assert.Equal(["BadMerge", "BadMerge", "BrokenHyperlink"], warnings.Select(warning => warning.Code).Order());
    }

    /// <summary>
    /// The text of a formula comes in a record after it, and a formula stated elsewhere is put into the
    /// cell at the end of the sheet. Both stopped at a cell the sheet does not have.
    /// </summary>
    [Fact]
    public async Task FormulasOutsideTheSheetAreLeftOut()
    {
        const int Formula = 0x0006, Text = 0x0207;
        CancellationToken stop = TestContext.Current.CancellationToken;
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Data");
        sheet["A1"] = "stays";
        sheet.Cell("B1").SetFormula("A1&\"!\"");

        using var saved = new MemoryStream();
        await XlsWorkbook.SaveAsync(book, saved, options: null, stop);
        List<(int Type, byte[] Data)> records = XlsFileBytes.RecordsOf(saved.ToArray());

        // Row, column, format; a result that says "the text follows"; flags; the length of the formula.
        byte[] text = [0, 0, 0, 0xC0, 15, 0, 0, 0, 0, 0, 0, 0, 0xFF, 0xFF, 0, 0, 0, 0, 0, 0, 3, 0, 0x1E, 1, 0];
        byte[] shared = [1, 0, 0, 0xC0, 15, 0, 0, 0, 0, 0, 0, 0, 0, 0, 8, 0, 0, 0, 0, 0, 5, 0, 0x01, 0, 0, 1, 0];
        int at = records.FindIndex(record => record.Type == Formula);
        records.InsertRange(at, [(Formula, text), (Text, [4, 0, 0, (byte)'l', (byte)'o', (byte)'s', (byte)'t']), (Formula, shared)]);

        using var damaged = new MemoryStream(await XlsFileBytes.FileOfAsync(records));
        Workbook read = await XlsWorkbook.LoadAsync(damaged, options: null, stop);

        Worksheet result = read.Sheets[0];
        Assert.Equal("stays", result["A1"].GetText());
        Assert.Equal("A1&\"!\"", result.Cell("B1").Formula);
        Assert.Equal(RangeRef.Parse("A1:B1"), result.UsedRange);
    }

    /// <summary>A file of Excel 2 is its records alone: the version, the cells, the end.</summary>
    [Fact]
    public async Task ATextOutsideTheSheetIsLeftOutOfTheOldestFilesToo()
    {
        byte[] file =
        [
            0x09, 0, 4, 0, 2, 0, 0x10, 0,
            0x04, 0, 12, 0, 0, 0, 0, 0xC0, 0, 0, 0, 4, (byte)'l', (byte)'o', (byte)'s', (byte)'t',
            0x04, 0, 13, 0, 0, 0, 0, 0, 0, 0, 0, 5, (byte)'s', (byte)'t', (byte)'a', (byte)'y', (byte)'s',
            0x0A, 0, 0, 0,
        ];
        using var stream = new MemoryStream(file);
        Workbook read = await XlsWorkbook.LoadAsync(stream, options: null, TestContext.Current.CancellationToken);

        Assert.Equal("stays", read.Sheets[0]["A1"].GetText());
        Assert.Equal(RangeRef.Parse("A1"), read.Sheets[0].UsedRange);
    }

    /// <summary>
    /// Puts an extreme number at every place of a file in turn. A reader may refuse the file or read
    /// it with something missing; it may not fail with an exception it does not name, or not end.
    /// </summary>
    [Theory]
    [InlineData(0x7FFFFFFFu)]
    [InlineData(0x80000000u)]
    [InlineData(0x0000FFFFu)]
    public async Task AnyNumberThatLiesIsRefusedOrSurvived(uint number)
    {
        CancellationToken stop = TestContext.Current.CancellationToken;
        Workbook book = Workbook.Create();
        book.Properties.Title = "Title";
        book.Properties.Author = "Author";
        Worksheet sheet = book.Sheets.Add("Data");
        sheet["A1"] = "text";
        sheet["A2"] = 5;
        sheet.Cell("B1").SetFormula("A1&\"!\"");
        sheet.Cell("A2").Style(style => style with { NumberFormat = "0.000" });
        sheet.Merge(RangeRef.Parse("A5:B6"));
        sheet.FrozenRows = 1;
        sheet.Comments.Add("B2", "note", "Alice");
        sheet.Hyperlinks.Add(RangeRef.Parse("A3"), "https://example.com/");
        sheet.Validations.Add(DataValidation.List("C1:C5", "\"yes,no\""));
        sheet.PageSetup.Header = new HeaderFooterText { Default = "&CHead" };
        using var saved = new MemoryStream();
        await XlsWorkbook.SaveAsync(book, saved, options: null, stop);
        byte[] file = saved.ToArray();

        var failures = new ConcurrentBag<string>();
        await Parallel.ForAsync(0, file.Length - 3, stop, async (at, token) =>
        {
            byte[] copy = [.. file];
            BinaryPrimitives.WriteUInt32LittleEndian(copy.AsSpan(at), number);
            try
            {
                using var stream = new MemoryStream(copy);
                await XlsWorkbook.LoadAsync(stream, options: null, token);
            }
            catch (Exception exception) when (exception is XlsFormatException or DocumentLoadLimitException)
            {
                // The file is refused, as it may be.
            }
            catch (Exception exception)
            {
                failures.Add($"{at}: {exception.GetType().Name} {exception.Message}");
            }
        });

        Assert.Empty(failures);
    }

    private static void SetColumns(Span<byte> range, ushort column)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(range[4..], column);
        BinaryPrimitives.WriteUInt16LittleEndian(range[6..], column);
    }
}
