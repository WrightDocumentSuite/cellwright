using Cellwright.Styles;
using Xunit;

namespace Cellwright.Pdf.Tests;

/// <summary>
/// Tables printed in their styles. How each cell of a table looks is held against Excel in the tests of the
/// binary formats, over the same books; here it is that the look gets on the paper.
/// </summary>
public sealed class TableStyleTests
{
    // TableStyleMedium2 in the colours of the Office theme.
    private const string Header = "4F81BD";
    private const string Stripe = "DCE6F1";
    private const string Line = "95B3D7";

    [Fact]
    public void ATableIsPrintedInItsStyle()
    {
        using Rendered rendered = Printed(static sheet => sheet.Tables.Add("People", "A1:C4"));

        // The header, then the first and the third row of the body; the second one is left white.
        List<DrawnBox> boxes = rendered.BoxesOf();
        Assert.Equal([Header, Stripe, Stripe], RowsOf(boxes).Select(static row => row.Color));
        Assert.Contains(rendered.LinesOf(), static line => line.IsLevel && line.Color == Line);
        Assert.Contains("1 1 1 rg", rendered.Content(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("NoSuchStyle")]
    [InlineData("TableStyleMedium29")]
    public void ATableWithoutAStyleIsPrintedPlain(string? style)
    {
        using Rendered rendered = Printed(sheet => sheet.Tables.Add(Table("A1:C4", style)));

        Assert.Empty(rendered.BoxesOf());
        Assert.Empty(rendered.LinesOf());
    }

    [Fact]
    public void WhatACellStatesItselfWins()
    {
        using Rendered rendered = Printed(static sheet =>
        {
            sheet.Tables.Add("People", "A1:C4");
            sheet.Cell("B1").SetStyle(CellStyle.Default with { Fill = FillStyle.Solid(ExcelColor.FromRgb(0xFF, 0xFF, 0)) });
        });

        Assert.Equal([Header, "FFFF00", Header], rendered.BoxesOf().OrderBy(static box => box.Y).ThenBy(static box => box.X).Take(3).Select(static box => box.Color));
    }

    [Fact]
    public void AHiddenRowIsNotCountedAmongTheStripes()
    {
        using Rendered rendered = Printed(static sheet =>
        {
            sheet.Tables.Add("People", "A1:C4");
            sheet.Row(2).Hidden = true;
        });

        Assert.Equal([Header, Stripe], RowsOf(rendered.BoxesOf()).Select(static row => row.Color));
    }

    /// <summary>Excel prints every row a table reaches over, filled in or not, whatever its style.</summary>
    [Theory]
    [InlineData("TableStyleMedium2")]
    [InlineData(null)]
    public void EmptyRowsOfATableArePrinted(string? style)
    {
        using Rendered rendered = Printed(sheet => sheet.Tables.Add(Table("A1:C170", style)));
        using Rendered plain = Printed(static _ => { });

        Assert.Equal(1, plain.PageCount);
        Assert.Equal(4, rendered.PageCount);
    }

    /// <summary>A header is bold only by the style of its table, and a column has to be wide enough for that.</summary>
    [Fact]
    public void AColumnIsFittedToTheTextTheStyleMakesBold()
    {
        double plain = Width(static _ => { });
        double bold = Width(static sheet => sheet.Tables.Add(Table("A1:A2", "TableStyleLight1", "The heading of a column")));

        Assert.True(bold > plain, $"{bold} against {plain}");

        static double Width(Action<Worksheet> finish)
        {
            Workbook book = Workbook.Create();
            Worksheet sheet = book.Sheets.Add("Sheet1");
            sheet["A1"] = "The heading of a column";
            sheet["A2"] = 1;
            finish(sheet);
            sheet.AutoFitColumns();
            return sheet.Column("A").Width!.Value;
        }
    }

    /// <summary>A rule paints over the table, and each of them over the grid.</summary>
    [Fact]
    public void AConditionalFormatIsLaidOverTheStyle()
    {
        using Rendered rendered = Printed(static sheet =>
        {
            sheet.Tables.Add("People", "A1:C4");
            sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan(
                "A2", 0, new DifferentialStyle { FillColor = ExcelColor.FromRgb(0xFF, 0, 0) }));
        });

        DrawnBox[] row = [.. rendered.BoxesOf().Where(static box => box.Color != Header).GroupBy(static box => box.Y).MinBy(static row => row.Key)!];
        Assert.Contains(row, static box => box.Color == "FF0000");
        Assert.Contains(row, static box => box.Color == Stripe);
    }

    private static List<DrawnBox> RowsOf(List<DrawnBox> boxes) =>
        [.. boxes.GroupBy(static box => Math.Round(box.Y, 1)).OrderBy(static row => row.Key).Select(static row => Assert.Single(row.DistinctBy(static box => box.Color)))];

    private static ExcelTable Table(string range, string? style, params string[] columns) => new()
    {
        Name = "People",
        Range = RangeRef.Parse(range),
        Columns = columns is [] ? ["One", "Two", "Three"] : columns,
        StyleName = style,
    };

    private static Rendered Printed(Action<Worksheet> finish)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        (sheet["A1"], sheet["B1"], sheet["C1"]) = ("One", "Two", "Three");
        for (int row = 2; row <= 4; row++)
        {
            for (int column = 1; column <= 3; column++)
                sheet[row, column] = row * column;
        }

        finish(sheet);
        return Rendered.Of(book);
    }
}
