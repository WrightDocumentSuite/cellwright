using Cellwright.Styles;
using Xunit;

namespace Cellwright.Tests.Styles;

/// <summary>Finding the style of a table, and what a table says about it in a file.</summary>
public sealed class TableStyleTests
{
    [Fact]
    public void EveryBuiltInStyleIsKnownByItsName()
    {
        Workbook book = Workbook.Create();
        foreach ((string family, int count) in new[] { ("Light", 21), ("Medium", 28), ("Dark", 11) })
        {
            for (int number = 1; number <= count; number++)
                Assert.NotNull(TableStyle.Find(book, $"TableStyle{family}{number}")?[TableStylePart.WholeTable]);
            Assert.Null(TableStyle.Find(book, $"TableStyle{family}{count + 1}"));
        }

        Assert.NotNull(TableStyle.Find(book, "tablestylemedium2"));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("None")]
    [InlineData("TableStyle")]
    [InlineData("TableStyleMedium")]
    [InlineData("TableStyleMedium0")]
    [InlineData("TableStyleMedium02")]
    [InlineData("TableStyleMedium-2")]
    [InlineData("TableStyleMedium2x")]
    [InlineData("TableStyleMedium99999999999")]
    [InlineData("PivotStyleLight16")]
    public void ANameExcelDoesNotHaveIsNoStyle(string? name) => Assert.Null(TableStyle.Find(Workbook.Create(), name));

    /// <summary>A style of the file wins over one built in, and damaged ones say nothing.</summary>
    [Fact]
    public void StylesAreReadFromTheFile()
    {
        DifferentialStyle[] formats = [new() { Bold = true }, new() { Italic = true }];
        IReadOnlyDictionary<string, TableStyle> styles = TableStyle.Read(
            """
            <tableStyles xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" defaultTableStyle="Mine">
              <tableStyle name="Mine" pivot="0" count="6">
                <tableStyleElement type="headerRow" dxfId="0"/>
                <tableStyleElement type="firstRowStripe" size="3" dxfId="1"/>
                <tableStyleElement type="secondRowStripe" size="0"/>
                <tableStyleElement type="firstColumnStripe" size="99999999" dxfId="1"/>
                <tableStyleElement type="totalRow" dxfId="7"/>
                <tableStyleElement type="pageFieldLabels" dxfId="0"/>
              </tableStyle>
              <tableStyle name="Empty" count="0"/>
              <tableStyle count="1"><tableStyleElement type="headerRow" dxfId="0"/></tableStyle>
            </tableStyles>
            """,
            formats);

        Assert.Equal(["Empty", "Mine"], styles.Keys.Order(StringComparer.Ordinal));
        TableStyle mine = styles["MINE"];
        Assert.Same(formats[0], mine[TableStylePart.HeaderRow]);
        Assert.Same(formats[1], mine[TableStylePart.FirstRowStripe]);
        Assert.Null(mine[TableStylePart.TotalRow]);
        Assert.Equal(3, mine.StripeSize(TableStylePart.FirstRowStripe));
        Assert.Equal(1, mine.StripeSize(TableStylePart.SecondRowStripe));
        Assert.Equal(1, mine.StripeSize(TableStylePart.SecondColumnStripe));
        Assert.Equal(SheetLimits.MaxRow, mine.StripeSize(TableStylePart.FirstColumnStripe));

        Assert.Empty(TableStyle.Read("<tableStyles><tableStyle", formats));
        Assert.Empty(TableStyle.Read(null, formats));
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public async Task TheColumnsThatStandOutSurviveSavingAndCopying(bool first, bool last)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Data");
        (sheet["A1"], sheet["B1"], sheet["A2"], sheet["B2"]) = ("One", "Two", 1, 2);
        sheet.Tables.Add(new ExcelTable
        {
            Name = "People",
            Range = RangeRef.Parse("A1:B2"),
            Columns = ["One", "Two"],
            StyleName = "TableStyleDark3",
            ShowFirstColumn = first,
            ShowLastColumn = last,
            ShowRowStripes = false,
            ShowColumnStripes = true,
        });
        book.Sheets.Copy(sheet, "Copy");

        using var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;
        Workbook read = await Workbook.LoadAsync(stream, options: null, TestContext.Current.CancellationToken);

        Assert.Equal(2, read.Sheets.Count);
        foreach (Worksheet each in read.Sheets)
        {
            ExcelTable table = Assert.Single(each.Tables);
            Assert.Equal(
                ("TableStyleDark3", first, last, false, true),
                (table.StyleName, table.ShowFirstColumn, table.ShowLastColumn, table.ShowRowStripes, table.ShowColumnStripes));
        }
    }
}
