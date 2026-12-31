using System.IO.Compression;
using System.Text;
using Cellwright.Styles;
using Xunit;

namespace Cellwright.Xls.Tests;

/// <summary>
/// How cells look in workbooks that Excel 16.0 saved: the formats in its three files of one book, and the
/// tables as it shows them.
/// </summary>
/// <remarks>
/// <c>styles</c> has a cell for every kind of formatting and a sheet of rules. The <c>table-*</c> books come
/// with a list of what <c>Range.DisplayFormat</c> answered for each of their cells, compressed.
/// </remarks>
public sealed class ExcelStylesTests
{
    static ExcelStylesTests() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    [Fact]
    public async Task EveryFormatOfACellReadsFromXlsbAsFromXlsx()
    {
        List<string> differences = await CompareAsync("styles.xlsb", static style => style);
        Assert.True(differences.Count == 0, string.Join("\n", differences));
    }

    /// <summary>
    /// The old format has its colours in a palette and no gradients or schemes, and states the character set of
    /// every font; the rest is there in full.
    /// </summary>
    [Fact]
    public async Task EveryFormatOfACellReadsFromXlsAsFromXlsxButForItsColours()
    {
        List<string> differences = await CompareAsync("styles.xls", static style => style with
        {
            Font = style.Font with { Color = default, Scheme = FontScheme.None, Charset = -1 },
            Fill = style.Fill.Gradient is null ? style.Fill with { Color = default, BackgroundColor = default } : FillStyle.Solid(default),
            Border = style.Border with
            {
                Left = Plain(style.Border.Left),
                Right = Plain(style.Border.Right),
                Top = Plain(style.Border.Top),
                Bottom = Plain(style.Border.Bottom),
                Diagonal = Plain(style.Border.Diagonal),
            },
        });
        Assert.True(differences.Count == 0, string.Join("\n", differences));

        static BorderEdge Plain(BorderEdge edge) => new(edge.Line, default);
    }

    [Theory]
    [InlineData("styles.xlsb")]
    [InlineData("styles.xls")]
    public async Task EveryFormatOfARuleReadsFromABinaryFile(string binary)
    {
        List<DifferentialStyle?> expected = Formats(await OpenAsync("styles.xlsx"));
        List<DifferentialStyle?> actual = Formats(await OpenAsync(binary));

        Assert.Equal(8, expected.Count);
        Assert.Equal(expected.Select(Outline), actual.Select(Outline));

        static List<DifferentialStyle?> Formats(Workbook book) =>
            [.. book.Sheets["C"].ConditionalFormats.OrderBy(static rule => rule.Ranges[0].Start.Row).Select(static rule => rule.Style)];

        // One rule changes nothing. The colours of an .xls come from its palette, so it is only asked whether
        // there is one.
        static string Outline(DifferentialStyle? style) => style is null ? "nothing" :
            $"{style.Bold}/{style.Italic}/{style.Underline}/{style.Strikethrough} ink {!style.FontColor.IsAuto} fill {!style.FillColor.IsAuto} " +
            $"lines {style.Border?.Left.Line} {style.Border?.Right.Line} {style.Border?.Top.Line} {style.Border?.Bottom.Line}";
    }

    [Theory]
    [InlineData("table-cells.xlsx", "table-cells", 820)]
    [InlineData("table-cells.xlsb", "table-cells", 820)]
    [InlineData("table-own.xlsx", "table-own", 814)]
    [InlineData("table-own.xlsb", "table-own", 814)]
    [InlineData("table-styles.xlsx", "table-styles", 1620)]
    public async Task EveryCellOfATableLooksAsExcelShowsIt(string file, string shown, int cells)
    {
        Workbook book = await OpenAsync(file);
        Dictionary<string, TableFormats> formats = book.Sheets.ToDictionary(static sheet => sheet.Name, static sheet => new TableFormats(sheet));
        var differences = new List<string>();
        int compared = 0;

        foreach (string line in await LinesOfAsync(shown + ".txt.gz"))
        {
            string[] parts = line.Split('\t');
            if (parts.Length < 5)
                continue;

            Worksheet sheet = book.Sheets[parts[0]];
            CellRef cell = CellRef.Parse(parts[1]);
            if (!sheet.Tables.Any(table => table.Range.Contains(cell)))
                continue;

            compared++;
            string ours = Look(sheet, formats[parts[0]], cell);
            string theirs = string.Join('\t', parts[2..5]);
            if (ours != theirs)
                differences.Add($"{parts[0]}!{cell}\n  ours  {ours}\n  Excel {theirs}");
        }

        Assert.Equal(cells, compared);
        Assert.True(differences.Count == 0, $"{differences.Count} cells differ:\n{string.Join('\n', differences.Take(20))}");
    }

    /// <summary>A cell the way the lists have it: fill, font and the four lines, with colours as Excel counts them.</summary>
    private static string Look(Worksheet sheet, TableFormats formats, CellRef cell)
    {
        WorkbookTheme theme = sheet.Workbook.Theme;
        CellStyle style = formats.StyleOf(cell.Row, cell.Column);
        BorderStyle own = style.Border;

        string left = Shared(own.Left, Border(cell.Row, Next(cell.Column, -1, IsHiddenColumn)).Right);
        string top = Shared(own.Top, Border(Next(cell.Row, -1, IsHiddenRow), cell.Column).Bottom);
        string bottom = Shared(own.Bottom, Border(Next(cell.Row, 1, IsHiddenRow), cell.Column).Top);
        string right = Shared(own.Right, Border(cell.Row, Next(cell.Column, 1, IsHiddenColumn)).Left);

        string fill = style.Fill.IsEmpty ? "fill -4142 FFFFFF" : "fill 1 " + Colour(style.Fill.Color, "FFFFFF");
        string font = $"font {Colour(style.Font.Color, "000000")} {(style.Font.Bold ? "b" : "")}{(style.Font.Italic ? "i" : "")} {style.Font.Name}";
        return $"{fill}\t{font}\tL {left} T {top} B {bottom} R {right}";

        BorderStyle Border(int row, int column) =>
            row < 1 || column < 1 ? BorderStyle.None : formats.StyleOf(row, column).Border;

        bool IsHiddenRow(int row) => sheet.Row(row).Hidden;
        bool IsHiddenColumn(int column) => sheet.Column(column).Hidden;

        static int Next(int line, int step, Func<int, bool> isHidden)
        {
            do
                line += step;
            while (line > 0 && isHidden(line));
            return line;
        }

        string Shared(BorderEdge one, BorderEdge other)
        {
            BorderEdge edge = SharedEdge.Stronger(one, other, theme);
            return edge.Line switch
            {
                BorderLineStyle.None => "-",
                BorderLineStyle.Thin => "1/2/" + Colour(edge.Color, "000000"),
                BorderLineStyle.Medium => "1/-4138/" + Colour(edge.Color, "000000"),
                BorderLineStyle.Thick => "1/4/" + Colour(edge.Color, "000000"),
                BorderLineStyle.Double => "-4119/4/" + Colour(edge.Color, "000000"),
                _ => edge.Line.ToString(),
            };
        }

        string Colour(ExcelColor color, string automatic)
        {
            ExcelColor shown = theme.Resolve(color);
            return shown.IsAuto ? automatic : $"{shown.Argb & 0xFF:X2}{(shown.Argb >> 8) & 0xFF:X2}{(shown.Argb >> 16) & 0xFF:X2}";
        }
    }

    private static async Task<List<string>> CompareAsync(string binary, Func<CellStyle, CellStyle> kept)
    {
        Workbook expected = await OpenAsync("styles.xlsx");
        Workbook actual = await OpenAsync(binary);
        var differences = new List<string>();
        int compared = 0;

        foreach (Worksheet sheet in expected.Sheets)
        {
            foreach ((int row, int column, _) in sheet.StyleIndexes.EnumerateOccupied())
            {
                compared++;
                CellStyle wanted = kept(sheet.Cell(row, column).StyleValue) with { StyleXfId = 0 };
                CellStyle got = kept(actual.Sheets[sheet.Name].Cell(row, column).StyleValue) with { StyleXfId = 0 };
                if (wanted != got)
                    differences.Add($"{binary} {sheet.Name}!{new CellRef(row, column)}:\n  expected {wanted}\n  got      {got}");
            }
        }

        Assert.Equal(116, compared);
        return differences;
    }

    private static async Task<string[]> LinesOfAsync(string name)
    {
        await using var packed = new GZipStream(File.OpenRead(PathOf(name)), CompressionMode.Decompress);
        using var text = new StreamReader(packed);
        return (await text.ReadToEndAsync(TestContext.Current.CancellationToken)).Split('\n', StringSplitOptions.TrimEntries);
    }

    private static async Task<Workbook> OpenAsync(string name) =>
        await Spreadsheet.LoadAsync(PathOf(name), options: null, TestContext.Current.CancellationToken);

    private static string PathOf(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Excel", name);
}
