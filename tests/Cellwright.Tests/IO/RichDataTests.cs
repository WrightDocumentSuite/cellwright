using System.IO.Compression;
using Cellwright.Streaming;
using Cellwright.Tests.Shared;
using Xunit;

namespace Cellwright.Tests.IO;

/// <summary>
/// Rich values in a file: the errors newer than the format's own list, linked data types and
/// what a round trip does to them. The format facts behind these tests were established
/// against Excel 16.0 (build 20326): it refuses a workbook that spells <c>#SPILL!</c> in a
/// cell, and it refuses one whose <c>workbook.xml</c> has Excel's own elements out of order.
/// </summary>
public sealed class RichDataTests
{
    private static readonly ExcelError[] NewErrors =
    [
        ExcelError.Spill, ExcelError.Calc, ExcelError.Connect, ExcelError.Blocked, ExcelError.Unknown, ExcelError.Field,
    ];

    // Writing ------------------------------------------------------------------------------------

    [Fact]
    public async Task ErrorsNewerThanTheFormatAreNotSpelledInTheCell()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        for (int i = 0; i < NewErrors.Length; i++)
            sheet[i + 1, 1] = CellValue.Error(NewErrors[i]);
        sheet["B1"] = CellValue.Error(ExcelError.NotAvailable);
        sheet["B2"] = CellValue.Error(ExcelError.Spill);

        using MemoryStream saved = await SaveAsync(book);
        string cells = RichDataFixture.ReadPart(saved, "sheet1.xml");

        // Excel opens none of these as text; each cell shows the fallback and names a rich value.
        foreach (ExcelError error in NewErrors)
            Assert.DoesNotContain(error.ToText(), cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"A1\" vm=\"1\" t=\"e\"><v>#VALUE!</v></c>", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"B1\" t=\"e\"><v>#N/A</v></c>", cells, StringComparison.Ordinal);

        // The same error is the same rich value wherever it stands.
        Assert.Contains("<c r=\"B2\" vm=\"1\" t=\"e\">", cells, StringComparison.Ordinal);

        string values = RichDataFixture.ReadPart(saved, "rdrichvalue.xml");
        Assert.Contains("count=\"6\"", values, StringComparison.Ordinal);
        Assert.Contains("<rv s=\"0\"><v>8</v><v>0</v></rv>", values, StringComparison.Ordinal);
        Assert.Contains("t=\"_error\"", RichDataFixture.ReadPart(saved, "rdrichvaluestructure.xml"), StringComparison.Ordinal);
        Assert.Contains("XLRICHVALUE", RichDataFixture.ReadPart(saved, "metadata.xml"), StringComparison.Ordinal);
        Assert.True(RichDataFixture.HasPart(saved, "rdRichValueTypes.xml"));
    }

    [Fact]
    public async Task ErrorsComeBackAsThemselves()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        for (int i = 0; i < NewErrors.Length; i++)
            sheet[i + 1, 1] = CellValue.Error(NewErrors[i]);

        Workbook loaded = await ReloadAsync(book);

        for (int i = 0; i < NewErrors.Length; i++)
        {
            Cell cell = loaded.Sheets[0].Cell(i + 1, 1);
            Assert.Equal(NewErrors[i], cell.Value.GetError());
            Assert.Equal(RichValueKind.Error, cell.RichValue?.Kind);
        }
    }

    [Fact]
    public async Task AWorkbookWithoutSuchErrorsGetsNoRichDataParts()
    {
        var book = Workbook.Create();
        book.Sheets.Add("S")["A1"] = CellValue.Error(ExcelError.DivisionByZero);

        using MemoryStream saved = await SaveAsync(book);

        Assert.False(RichDataFixture.HasPart(saved, "metadata.xml"));
        Assert.False(RichDataFixture.HasPart(saved, "rdrichvalue.xml"));
    }

    [Fact]
    public async Task TheStreamingWriterWritesThemTheSameWay()
    {
        using var stream = new MemoryStream();
        await using (XlsxWriter writer = await XlsxWriter.CreateAsync(
            stream, new XlsxWriterOptions { LeaveOpen = true }, TestContext.Current.CancellationToken))
        {
            XlsxSheetWriter sheet = await writer.BeginSheetAsync("S", cancellationToken: TestContext.Current.CancellationToken);
            sheet.WriteRow([CellValue.Number(1), CellValue.Error(ExcelError.Spill), CellValue.Error(ExcelError.Calc)]);
        }

        string cells = RichDataFixture.ReadPart(stream, "sheet1.xml");
        Assert.DoesNotContain("#SPILL!", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"B1\" vm=\"1\" t=\"e\"><v>#VALUE!</v></c>", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"C1\" vm=\"2\" t=\"e\"><v>#VALUE!</v></c>", cells, StringComparison.Ordinal);

        stream.Position = 0;
        Workbook loaded = await Workbook.LoadAsync(stream, cancellationToken: TestContext.Current.CancellationToken);
        Assert.Equal(ExcelError.Spill, loaded.Sheets[0]["B1"].GetError());
        Assert.Equal(ExcelError.Calc, loaded.Sheets[0]["C1"].GetError());
    }

    [Theory]
    [InlineData("#CONNECT!", ExcelError.Connect)]
    [InlineData("#BLOCKED!", ExcelError.Blocked)]
    [InlineData("#UNKNOWN!", ExcelError.Unknown)]
    [InlineData("#FIELD!", ExcelError.Field)]
    public void TheNewerErrorsHaveTheirNames(string text, ExcelError error)
    {
        Assert.Equal(text, error.ToText());
        Assert.True(ExcelErrorText.TryParse(text, out ExcelError parsed));
        Assert.Equal(error, parsed);
    }

    // Reading ------------------------------------------------------------------------------------

    [Fact]
    public async Task ACellShowsTheErrorItsRichValueNames()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        Cell cell = book.Sheets[0].Cell("C1");

        // The file spells #VALUE! there, for readers that predate the error.
        Assert.Equal(ExcelError.Field, cell.Value.GetError());
        Assert.Equal(RichValueKind.Error, cell.RichValue!.Kind);
        Assert.Equal("_error", cell.RichValue.TypeName);
    }

    [Fact]
    public async Task ADataTypeIsReadWithItsFields()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        Cell cell = book.Sheets[0].Cell("A1");
        RichValue country = cell.RichValue!;

        Assert.Equal(ExcelError.Value, cell.Value.GetError());
        Assert.Equal(RichValueKind.Entity, country.Kind);
        Assert.Equal("Ruritania", country.Text);
        Assert.Equal(["Name", "Population", "Capital", "Language(s)", "Founded", "Landlocked"], country.FieldNames);

        Assert.True(country.TryGetField("Name", out RichField name));
        Assert.Equal("Ruritania", name.Value.GetText());
        Assert.Null(name.RichValue);

        Assert.True(country.TryGetField("founded", out RichField founded));
        Assert.Equal(1234.0, founded.Value.GetNumber());

        Assert.True(country.TryGetField("Landlocked", out RichField landlocked));
        Assert.True(landlocked.Value.GetBoolean());

        Assert.True(country.TryGetField("Population", out RichField population));
        Assert.Equal(250000.0, population.Value.GetNumber());
        Assert.Equal(RichValueKind.FormattedNumber, population.RichValue!.Kind);

        // A data type inside a data type: the capital is one, though nobody loaded its record.
        Assert.True(country.TryGetField("Capital", out RichField capital));
        Assert.Equal(ExcelError.Value, capital.Value.GetError());
        Assert.Equal("Strelsau", capital.RichValue!.Text);
        Assert.Empty(capital.RichValue.FieldNames);

        Assert.True(country.TryGetField("Language(s)", out RichField languages));
        Assert.Equal(RichValueKind.Array, languages.RichValue!.Kind);
        Assert.Equal(2, languages.RichValue.Rows);
        Assert.Equal(1, languages.RichValue.Columns);
        Assert.Equal(["German", "Ruritanian"], languages.RichValue.Items.Select(static item => item.Value.GetText()));
    }

    [Fact]
    public async Task KeysExcelKeepsForItselfAreNotFields()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        RichValue country = book.Sheets[0].Cell("A1").RichValue!;

        Assert.False(country.TryGetField("_DisplayString", out _));
        Assert.False(country.TryGetField("%EntityId", out _));
        Assert.False(country.TryGetField("_Format", out _));
        Assert.False(country.TryGetField("Area", out _));
    }

    [Fact]
    public async Task AnOrdinaryCellHasNoRichValue()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);

        Assert.Null(book.Sheets[0].Cell("E1").RichValue);
        Assert.Null(Workbook.Create().Sheets.Add("S").Cell("A1").RichValue);
    }

    [Fact]
    public async Task EditingACellLetsGoOfItsRichValue()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        Worksheet sheet = book.Sheets[0];

        sheet["A1"] = "Ruritania";
        sheet["B1"] = 5;

        Assert.Null(sheet.Cell("A1").RichValue);
        Assert.Null(sheet.Cell("B1").RichValue);

        // And the file no longer ties the cells to the values they used to hold.
        using MemoryStream saved = await SaveAsync(book);
        string cells = RichDataFixture.ReadPart(saved, "sheet1.xml");
        Assert.Contains("<c r=\"A1\" t=\"s\">", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"B1\"><v>5</v></c>", cells, StringComparison.Ordinal);
    }

    // Round trip ---------------------------------------------------------------------------------

    [Fact]
    public async Task AnUntouchedWorkbookKeepsItsRichDataByteForByte()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);

        using MemoryStream saved = await SaveAsync(book);

        foreach (string part in (string[])["metadata.xml", "rdrichvalue.xml", "rdrichvaluestructure.xml", "rdarray.xml"])
            Assert.Equal(RichDataFixture.ReadPart(source, part), RichDataFixture.ReadPart(saved, part));

        string cells = RichDataFixture.ReadPart(saved, "sheet1.xml");
        Assert.Contains("<c r=\"A1\" vm=\"1\" t=\"e\"><v>#VALUE!</v></c>", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"B1\" vm=\"2\"><v>250000</v></c>", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"C1\" vm=\"3\" t=\"e\"><v>#VALUE!</v></c>", cells, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ANewErrorIsAppendedToTheRichDataTheFileHad()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        book.Sheets[0]["E1"] = CellValue.Error(ExcelError.Calc);

        using MemoryStream saved = await SaveAsync(book);

        // Six values became seven; the structures gained the plain error one.
        string values = RichDataFixture.ReadPart(saved, "rdrichvalue.xml");
        Assert.Contains("count=\"7\"", values, StringComparison.Ordinal);
        Assert.Contains("<v>Ruritania</v>", values, StringComparison.Ordinal);
        Assert.EndsWith("<rv s=\"5\"><v>13</v><v>0</v></rv></rvData>", values, StringComparison.Ordinal);
        Assert.Contains("count=\"6\"", RichDataFixture.ReadPart(saved, "rdrichvaluestructure.xml"), StringComparison.Ordinal);
        Assert.Contains("<c r=\"E1\" vm=\"4\" t=\"e\"><v>#VALUE!</v></c>", RichDataFixture.ReadPart(saved, "sheet1.xml"), StringComparison.Ordinal);

        saved.Position = 0;
        Workbook again = await Workbook.LoadAsync(saved, cancellationToken: TestContext.Current.CancellationToken);
        Assert.Equal(ExcelError.Calc, again.Sheets[0]["E1"].GetError());
        Assert.Equal("Ruritania", again.Sheets[0].Cell("A1").RichValue!.Text);
        Assert.Equal(ExcelError.Field, again.Sheets[0]["C1"].GetError());
    }

    [Fact]
    public async Task SavingTwiceDoesNotAddTheSameErrorTwice()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);
        book.Sheets[0]["E1"] = CellValue.Error(ExcelError.Calc);

        using MemoryStream first = await SaveAsync(book);
        using MemoryStream second = await SaveAsync(book);

        Assert.Equal(
            RichDataFixture.ReadPart(first, "rdrichvalue.xml"), RichDataFixture.ReadPart(second, "rdrichvalue.xml"));
    }

    /// <summary>
    /// Without the original package there is nothing for a <c>vm</c> to point at, so a data
    /// type goes out as its fallback and nothing else. An error is the exception: it never
    /// needed the original parts, and written as its own text it would make the file unopenable.
    /// </summary>
    [Fact]
    public async Task WithoutTheOriginalPackageOnlyTheFallbackAndTheErrorsAreSaved()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        source.Position = 0;
        Workbook book = await Workbook.LoadAsync(
            source,
            new LoadOptions { LeaveOpen = true, PreserveUnknownParts = false },
            TestContext.Current.CancellationToken);

        // The model still knows what the cells hold.
        Assert.Equal("Ruritania", book.Sheets[0].Cell("A1").RichValue!.Text);
        Assert.Equal(ExcelError.Field, book.Sheets[0]["C1"].GetError());

        using MemoryStream saved = await SaveAsync(book);

        string cells = RichDataFixture.ReadPart(saved, "sheet1.xml");
        Assert.Contains("<c r=\"A1\" t=\"e\"><v>#VALUE!</v></c>", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"B1\"><v>250000</v></c>", cells, StringComparison.Ordinal);
        Assert.Contains("<c r=\"C1\" vm=\"1\" t=\"e\"><v>#VALUE!</v></c>", cells, StringComparison.Ordinal);
        Assert.DoesNotContain("Ruritania", RichDataFixture.ReadPart(saved, "rdrichvalue.xml"), StringComparison.Ordinal);

        saved.Position = 0;
        Workbook again = await Workbook.LoadAsync(saved, cancellationToken: TestContext.Current.CancellationToken);
        Assert.Null(again.Sheets[0].Cell("A1").RichValue);
        Assert.Equal(ExcelError.Value, again.Sheets[0]["A1"].GetError());
        Assert.Equal(ExcelError.Field, again.Sheets[0]["C1"].GetError());
    }

    [Fact]
    public async Task InsertingRowsMovesTheRichValueWithItsCell()
    {
        using MemoryStream source = RichDataFixture.Workbook();
        Workbook book = await LoadAsync(source);

        book.Sheets[0].InsertRows(1, 2);

        Assert.Equal("Ruritania", book.Sheets[0].Cell("A3").RichValue!.Text);
        Assert.Null(book.Sheets[0].Cell("A1").RichValue);
    }

    // The metadata part ----------------------------------------------------------------------------

    [Fact]
    public void NewRecordsGoAfterTheOnesAFileHad()
    {
        const string original =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?><metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" " +
            "xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\">" +
            "<metadataTypes count=\"1\"><metadataType name=\"XLDAPR\" cellMeta=\"1\"/></metadataTypes>" +
            "<futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst><ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\">" +
            "<xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/></ext></extLst></bk></futureMetadata>" +
            "<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata>" +
            "<extLst><ext uri=\"{keep-me}\"/></extLst></metadata>";
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(original);
        CellMetadata metadata;
        using (var stream = new MemoryStream(bytes))
            metadata = CellMetadata.Read(stream);

        Assert.True(metadata.IsDynamicArray(1));
        Assert.False(metadata.IsModified);

        // The dynamic array record is there already; a rich value needs a type, a block and a record.
        Assert.Equal(1, metadata.DynamicArrayIndex());
        Assert.False(metadata.IsModified);
        Assert.Equal(1, metadata.ValueIndexOf(7));
        Assert.Equal(1, metadata.ValueIndexOf(7));
        Assert.Equal(2, metadata.ValueIndexOf(9));
        Assert.True(metadata.IsModified);

        string written = System.Text.Encoding.UTF8.GetString(metadata.Write(bytes));
        Assert.Contains("<metadataTypes count=\"2\">", written, StringComparison.Ordinal);
        Assert.Contains("name=\"XLRICHVALUE\"", written, StringComparison.Ordinal);
        Assert.Contains("<valueMetadata count=\"2\">", written, StringComparison.Ordinal);

        // What the schema puts last stays last, and what nobody here understands is kept.
        Assert.True(written.IndexOf("<valueMetadata", StringComparison.Ordinal) > written.IndexOf("<cellMetadata", StringComparison.Ordinal));
        Assert.True(written.IndexOf("{keep-me}", StringComparison.Ordinal) > written.IndexOf("<valueMetadata", StringComparison.Ordinal));

        using var reread = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(written));
        CellMetadata again = CellMetadata.Read(reread);
        Assert.Equal(7, again.RichValueOf(1));
        Assert.Equal(9, again.RichValueOf(2));
        Assert.True(again.IsDynamicArray(1));
    }

    // workbook.xml ---------------------------------------------------------------------------------

    [Fact]
    public async Task WhatExcelWritesAfterWorkbookPrStaysThere()
    {
        // The order every recent Excel writes. Moved behind calcPr — where everything this
        // library does not model used to go — the two elements make Excel refuse the file.
        using MemoryStream source = RichDataFixture.WithWorkbookBody(
            "<fileVersion appName=\"xl\"/><workbookPr defaultThemeVersion=\"166925\"/>" +
            "<mc:AlternateContent><mc:Choice Requires=\"x15\"><x15ac:absPath url=\"C:\\temp\\\" " +
            "xmlns:x15ac=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac\"/></mc:Choice></mc:AlternateContent>" +
            "<xr:revisionPtr revIDLastSave=\"0\" documentId=\"13_ncr:1_{B07FE428-AD60-44E6-857E-4BBE5FFA7F48}\"/>" +
            "<workbookProtection lockStructure=\"1\"/>" +
            "<bookViews><workbookView xWindow=\"0\" yWindow=\"0\"/></bookViews>" +
            "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
            "<calcPr calcId=\"191029\"/>" +
            "<extLst><ext uri=\"{140A7094-0E35-4892-8432-C4D2E57EDEB5}\"><x15:workbookPr chartTrackingRefBase=\"1\"/></ext></extLst>");
        Workbook book = await LoadAsync(source);

        using MemoryStream saved = await SaveAsync(book);
        string workbook = RichDataFixture.ReadPart(saved, "workbook.xml");

        string[] order =
        [
            "<fileVersion", "<workbookPr", "<mc:AlternateContent", "<xr:revisionPtr", "<workbookProtection",
            "<bookViews", "<sheets>", "<calcPr", "<extLst",
        ];
        int last = -1;
        foreach (string element in order)
        {
            int position = workbook.IndexOf(element, StringComparison.Ordinal);
            Assert.True(position > last, $"{element} is out of place in {workbook}");
            last = position;
        }
    }

    // Helpers --------------------------------------------------------------------------------------

    private static async Task<Workbook> LoadAsync(MemoryStream source)
    {
        source.Position = 0;
        return await Workbook.LoadAsync(source, new LoadOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
    }

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;
        return stream;
    }

    private static async Task<Workbook> ReloadAsync(Workbook book)
    {
        using MemoryStream stream = await SaveAsync(book);
        return await Workbook.LoadAsync(stream, cancellationToken: TestContext.Current.CancellationToken);
    }
}
