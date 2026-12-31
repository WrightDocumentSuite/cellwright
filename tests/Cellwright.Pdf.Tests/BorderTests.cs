using Cellwright.Styles;
using Xunit;

namespace Cellwright.Pdf.Tests;

/// <summary>
/// The lines round cells: how thick they are, which of two lines shows on an edge two cells share, and what
/// is left of them round merges and at the ends of a page. All of it is measured on prints of Excel 16.
/// </summary>
public sealed class BorderTests
{
    private static readonly ExcelColor Red = ExcelColor.FromRgb(0xFF, 0, 0);
    private static readonly ExcelColor Blue = ExcelColor.FromRgb(0, 0, 0xFF);

    /// <summary>The kinds from the weakest to the strongest: where two meet, the later one shows.</summary>
    private static readonly BorderLineStyle[] ByStrength =
    [
        BorderLineStyle.Hair, BorderLineStyle.DashDotDot, BorderLineStyle.DashDot, BorderLineStyle.Dotted, BorderLineStyle.Dashed,
        BorderLineStyle.Thin, BorderLineStyle.MediumDashDotDot, BorderLineStyle.SlantDashDot, BorderLineStyle.MediumDashDot,
        BorderLineStyle.MediumDashed, BorderLineStyle.Medium, BorderLineStyle.Thick, BorderLineStyle.Double,
    ];

    [Theory]
    [InlineData(BorderLineStyle.Hair, 0.12, "")]
    [InlineData(BorderLineStyle.Dotted, 0.96, "0.48 0.48")]
    [InlineData(BorderLineStyle.DashDotDot, 0.96, "8.64 2.88 2.88 2.88 2.88 2.88")]
    [InlineData(BorderLineStyle.DashDot, 0.96, "8.64 2.88 2.88 2.88")]
    [InlineData(BorderLineStyle.Dashed, 0.96, "2.88 0.96")]
    [InlineData(BorderLineStyle.Thin, 0.96, "")]
    [InlineData(BorderLineStyle.MediumDashDotDot, 1.92, "8.64 2.88 2.88 2.88 2.88 2.88")]
    [InlineData(BorderLineStyle.SlantDashDot, 1.92, "8.64 2.88 2.88 2.88")]
    [InlineData(BorderLineStyle.MediumDashDot, 1.92, "8.64 2.88 2.88 2.88")]
    [InlineData(BorderLineStyle.MediumDashed, 1.92, "8.64 2.88")]
    [InlineData(BorderLineStyle.Medium, 1.92, "")]
    [InlineData(BorderLineStyle.Thick, 2.88, "")]
    public void ALineIsAsThickAsExcelPrintsIt(BorderLineStyle style, double width, string dash)
    {
        using Rendered rendered = Printed(sheet => sheet.Cell("B2").SetStyle(With(new BorderStyle { Bottom = new(style, Red) })));

        DrawnLine line = Assert.Single(rendered.LinesOf());
        Assert.Equal(("FF0000", dash), (line.Color, line.Dash));
        Assert.Equal(width, line.Width, 0.001);
    }

    [Fact]
    public void ADoubleLineIsTwoThinOnesWithAsMuchBetweenThem()
    {
        using Rendered rendered = Printed(sheet => sheet.Cell("B2").SetStyle(With(new BorderStyle { Bottom = new(BorderLineStyle.Double, Red) })));

        List<DrawnLine> lines = rendered.LinesOf();
        Assert.Equal(2, lines.Count);
        Assert.All(lines, static line => Assert.Equal(0.96, line.Width, 0.001));
        Assert.Equal(1.92, Math.Abs(lines[0].Y1 - lines[1].Y1), 0.001);
    }

    /// <summary>Which of the two cells states a line does not matter, and only one of the lines is drawn.</summary>
    [Fact]
    public void TheHeavierLineShowsOnASharedEdge()
    {
        for (int weak = 0; weak + 1 < ByStrength.Length; weak++)
        {
            BorderEdge light = new(ByStrength[weak], Blue);
            BorderEdge heavy = new(ByStrength[weak + 1], Red);
            foreach ((BorderEdge first, BorderEdge second) in new[] { (light, heavy), (heavy, light) })
            {
                using Rendered rendered = Printed(sheet =>
                {
                    sheet.Cell("B2").SetStyle(With(new BorderStyle { Bottom = first }));
                    sheet.Cell("B3").SetStyle(With(new BorderStyle { Top = second }));
                    sheet.Cell("D2").SetStyle(With(new BorderStyle { Right = first }));
                    sheet.Cell("E2").SetStyle(With(new BorderStyle { Left = second }));
                });

                List<DrawnLine> lines = rendered.LinesOf();
                Assert.True(lines.All(static line => line.Color == "FF0000"), $"{light.Line} was drawn over or beside {heavy.Line}");
                Assert.Equal(heavy.Line == BorderLineStyle.Double ? 4 : 2, lines.Count);
            }
        }
    }

    /// <summary>Green counts most in how dark a colour is, then red.</summary>
    [Theory]
    [InlineData("FF0000", "00FF00", "FF0000")]
    [InlineData("0000FF", "FF0000", "0000FF")]
    [InlineData("000000", "0000FF", "000000")]
    [InlineData("808080", "7F8080", "7F8080")]
    [InlineData("FFFFFF", "FFFF00", "FFFF00")]
    public void TheDarkerOfTwoLikeLinesShows(string one, string other, string shown)
    {
        foreach ((string first, string second) in new[] { (one, other), (other, one) })
        {
            using Rendered rendered = Printed(sheet =>
            {
                sheet.Cell("B2").SetStyle(With(new BorderStyle { Bottom = Thin(first) }));
                sheet.Cell("B3").SetStyle(With(new BorderStyle { Top = Thin(second) }));
            });

            Assert.Equal(shown, Assert.Single(rendered.LinesOf()).Color);
        }

        static BorderEdge Thin(string color) => new(BorderLineStyle.Thin, ExcelColor.FromArgb(0xFF000000 | Convert.ToUInt32(color, 16)));
    }

    [Fact]
    public void LikeLinesOfNeighboursMakeOneLine()
    {
        using Rendered rendered = Printed(sheet =>
        {
            foreach (string cell in new[] { "A1", "B1", "C1", "D1" })
                sheet.Cell(cell).SetStyle(With(new BorderStyle { Bottom = new(BorderLineStyle.Dashed, cell == "D1" ? Blue : Red) }));
            foreach (string cell in new[] { "F1", "F2", "F3" })
                sheet.Cell(cell).SetStyle(With(new BorderStyle { Left = new(BorderLineStyle.Dashed, Red) }));
        });

        List<DrawnLine> lines = rendered.LinesOf();
        Assert.Equal(["level FF0000", "level 0000FF", "upright FF0000"],
            lines.OrderByDescending(static line => line.IsLevel).Select(static line => $"{(line.IsLevel ? "level" : "upright")} {line.Color}"));
        DrawnLine[] level = [.. lines.Where(static line => line.IsLevel)];
        Assert.Equal(3, level[0].Length / level[1].Length, 0.001);
    }

    /// <summary>
    /// Excel puts the frame of a merge into the cells along it. Reading it off the first one loses the right
    /// and the bottom line, and a line inside the merge must not show.
    /// </summary>
    [Fact]
    public void AMergeIsFramedByTheCellsAlongIt()
    {
        BorderEdge edge = new(BorderLineStyle.Thin, Red);
        BorderEdge inner = new(BorderLineStyle.Thin, Blue);
        using Rendered rendered = Printed(sheet =>
        {
            sheet.Merge(RangeRef.Parse("B2:D3"));
            sheet.Cell("B2").SetStyle(With(new BorderStyle { Left = edge, Top = edge, Right = inner, Bottom = inner }));
            sheet.Cell("C2").SetStyle(With(new BorderStyle { Top = edge }));
            sheet.Cell("D2").SetStyle(With(new BorderStyle { Top = edge, Right = edge, Left = inner }));
            sheet.Cell("B3").SetStyle(With(new BorderStyle { Left = edge, Bottom = edge, Top = inner }));
            sheet.Cell("C3").SetStyle(With(new BorderStyle { Bottom = edge }));
            sheet.Cell("D3").SetStyle(With(new BorderStyle { Bottom = edge, Right = edge }));
        });

        List<DrawnLine> lines = rendered.LinesOf();
        Assert.Equal(4, lines.Count);
        Assert.All(lines, static line => Assert.Equal("FF0000", line.Color));
        Assert.Equal(2, lines.Count(static line => line.IsLevel));
        double width = lines.First(static line => line.IsLevel).Length;
        Assert.Equal(width, lines.Where(static line => !line.IsLevel).Max(static line => line.X1) - lines.Where(static line => !line.IsLevel).Min(static line => line.X1), 0.001);
    }

    [Fact]
    public void EveryStretchOfAMergeHasTheLineOfItsOwnCell()
    {
        using Rendered rendered = Printed(sheet =>
        {
            sheet.Merge(RangeRef.Parse("B2:D3"));
            sheet.Cell("C2").SetStyle(With(new BorderStyle { Top = new(BorderLineStyle.Thin, Red) }));
            sheet.Cell("D3").SetStyle(With(new BorderStyle { Bottom = new(BorderLineStyle.Thin, Blue) }));
        });

        List<DrawnLine> lines = rendered.LinesOf();
        Assert.Equal(["FF0000", "0000FF"], lines.Select(static line => line.Color));
        Assert.Equal(lines[0].X2, lines[1].X1, 0.001);
        Assert.Equal(lines[0].Length, lines[1].Length, 0.001);
    }

    /// <summary>A line is that of the page its cell is on, and the other side of a break does not show it.</summary>
    [Fact]
    public void ALineStaysOnThePageOfItsCell()
    {
        using Rendered rendered = Printed(sheet =>
        {
            for (int row = 1; row <= 6; row++)
                sheet[row, 1] = "x";
            sheet.Cell("A3").SetStyle(With(new BorderStyle { Bottom = new(BorderLineStyle.Thin, Red) }));
            sheet.Cell("B4").SetStyle(With(new BorderStyle { Top = new(BorderLineStyle.Thin, Blue) }));
            sheet.PageSetup.AddRowBreak(4);
        });

        Assert.Equal("FF0000", Assert.Single(rendered.LinesOf(0)).Color);
        Assert.Equal("0000FF", Assert.Single(rendered.LinesOf(1)).Color);
    }

    [Fact]
    public void ALineOfACellOutsideThePrintAreaIsNotDrawn()
    {
        using Rendered rendered = Printed(sheet =>
        {
            sheet.Cell("B1").SetStyle(With(new BorderStyle { Bottom = new(BorderLineStyle.Thin, Red) }));
            sheet.Cell("A2").SetStyle(With(new BorderStyle { Right = new(BorderLineStyle.Thin, Red) }));
            sheet["B2"] = "x";
            sheet.SetPrintArea("B2:C3");
        });

        Assert.Empty(rendered.LinesOf());
    }

    /// <summary>Where a repeated title meets the body the two do not share an edge: both lines are drawn.</summary>
    [Fact]
    public void ARepeatedTitleKeepsItsLineAndSoDoesTheRowBelowIt()
    {
        using Rendered rendered = Printed(sheet =>
        {
            for (int row = 1; row <= 6; row++)
                sheet[row, 1] = "x";
            sheet.Cell("A1").SetStyle(With(new BorderStyle { Bottom = new(BorderLineStyle.Thick, Red) }));
            sheet.Cell("A5").SetStyle(With(new BorderStyle { Top = new(BorderLineStyle.Thin, Blue) }));
            sheet.PageSetup.AddRowBreak(5);
            sheet.SetRepeatRows(1, 1);
        });

        Assert.Equal(["FF0000"], rendered.LinesOf(0).Select(static line => line.Color));
        List<DrawnLine> second = rendered.LinesOf(1);
        Assert.Equal(["FF0000", "0000FF"], second.Select(static line => line.Color));
        Assert.Equal(second[0].Y1, second[1].Y1, 0.001);
    }

    /// <summary>The lines of a hidden row go with it, and its neighbours share an edge.</summary>
    [Fact]
    public void AHiddenRowTakesItsLinesWithIt()
    {
        using Rendered rendered = Printed(sheet =>
        {
            sheet["A1"] = sheet["A2"] = sheet["A3"] = "x";
            sheet.Cell("A1").SetStyle(With(new BorderStyle { Bottom = new(BorderLineStyle.Thin, Red) }));
            sheet.Cell("A2").SetStyle(With(new BorderStyle { Top = new(BorderLineStyle.Thick, Blue), Bottom = new(BorderLineStyle.Thick, Blue) }));
            sheet.Cell("A3").SetStyle(With(new BorderStyle { Top = new(BorderLineStyle.Hair, Blue) }));
            sheet.Row(2).Hidden = true;
        });

        Assert.Equal("FF0000", Assert.Single(rendered.LinesOf()).Color);
    }

    [Theory]
    [InlineData(true, false, 1)]
    [InlineData(false, true, 1)]
    [InlineData(true, true, 2)]
    [InlineData(false, false, 0)]
    public void ADiagonalIsDrawnTheWaysItIsAskedFor(bool up, bool down, int lines)
    {
        using Rendered rendered = Printed(sheet =>
            sheet.Cell("B2").SetStyle(With(new BorderStyle { Diagonal = new(BorderLineStyle.Thin, Red), DiagonalUp = up, DiagonalDown = down })));

        Assert.Equal(lines, rendered.LinesOf().Count);
        Assert.All(rendered.LinesOf(), line => Assert.True(lines == 2 || down == ((line.X2 - line.X1) * (line.Y2 - line.Y1) > 0)));
    }

    private static CellStyle With(BorderStyle border) => CellStyle.Default with { Border = border };

    private static Rendered Printed(Action<Worksheet> fill)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        fill(sheet);
        return Rendered.Of(book);
    }
}
