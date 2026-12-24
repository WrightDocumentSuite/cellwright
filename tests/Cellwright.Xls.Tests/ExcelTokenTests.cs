using System.Text;
using System.Text.Json;
using Cellwright.Formulas;
using Xunit;

namespace Cellwright.Xls.Tests;

/// <summary>
/// What a formula becomes in an <c>.xls</c> file, held against the file Excel 16.0 saves of the
/// same formula. Excel takes the stored form at its word when it computes the workbook: an
/// operand asked for in the wrong way opens without complaint and shows another number.
/// </summary>
/// <remarks>
/// <c>formula-tokens.jsonl</c> was read out of files in which Excel had saved about fourteen
/// thousand formulas, each entered in one of three ways: <c>now</c> as it is today, <c>before</c>
/// as in the years of implicit intersection, <c>array</c> with Ctrl+Shift+Enter. The lines kept
/// are the shortest ones that together have every two neighbouring tokens of all. Where this
/// library knowingly writes something else, the line has that and the reason.
/// </remarks>
public sealed class ExcelTokenTests
{
    private sealed record Line(string Formula, string Entered, string Excel, string? Cellwright);

    /// <summary>
    /// What the format says in other words: it has no tables, and an @ is a call of
    /// <c>SINGLE</c> or not there at all, where the place takes one value anyway.
    /// </summary>
    private static readonly Dictionary<string, string> ReadsAs = new(StringComparer.Ordinal)
    {
        ["array @Nums"] = "SINGLE(Nums)",
        ["array @A1:A3"] = "SINGLE(A1:A3)",
        ["array @{1,2}"] = "SINGLE({1,2})",
        ["array @ABS(A1:A3)"] = "SINGLE(ABS(A1:A3))",
        ["array @INDEX(A1:C3,0,2)"] = "SINGLE(INDEX(A1:C3,0,2))",
        ["array SUM(@ABS(A1:A3))"] = "SUM(SINGLE(ABS(A1:A3)))",
        ["array SUM(A1:A3*@C1:C3)"] = "SUM(A1:A3*SINGLE(C1:C3))",
        ["before @ABS(A1:A3)"] = "ABS(A1:A3)",
        ["before @OFFSET(A1,{0;1},0)"] = "OFFSET(A1,{0;1},0)",
        ["before SUM(@A1:A3)"] = "SUM(SINGLE(A1:A3))",
        ["before SUM(@ABS(A1:A3))"] = "SUM(SINGLE(ABS(A1:A3)))",
        ["before EOMONTH(@A1:A3,0)"] = "EOMONTH(SINGLE(A1:A3),0)",
        ["before SINGLE((A1:A2,C1:C3))"] = "(A1:A2,C1:C3)",
        ["before Sales[Qty]"] = "S!$I$2:$I$4",
        ["before Sales[Qty]*2"] = "S!$I$2:$I$4*2",
        ["before Sales[[#Headers],[Qty]]"] = "S!$I$1",
        ["before SUM(LEN(Sales[Item]))"] = "SUM(LEN(S!$H$2:$H$4))",
        ["before SUM(Sales[Qty]*{1,2})"] = "SUM(S!$I$2:$I$4*{1,2})",
        ["before COUNTIF(Sales[Item],Sales[Item])"] = "COUNTIF(S!$H$2:$H$4,S!$H$2:$H$4)",
        ["before INDEX(Sales[Qty],MATCH(1,(Sales[Item]=\"b\")*1,0))"] = "INDEX(S!$I$2:$I$4,MATCH(1,(S!$H$2:$H$4=\"b\")*1,0))",
        ["before COMBIN(1E+15,2)"] = "COMBIN(1000000000000000,2)",
    };

    static ExcelTokenTests() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    [Fact]
    public async Task FormulasAreStoredAsExcelStoresThem()
    {
        Line[] lines = ReadLines();
        using MemoryStream file = await SaveAsync(lines);
        Dictionary<(string, CellRef), string> written = BiffFormulaText.Read(file.ToArray()).Formulas;

        var failures = new List<string>();
        for (int i = 0; i < lines.Length; i++)
        {
            string actual = written.GetValueOrDefault(("S", CellOf(i)), "value");
            if (actual != (lines[i].Cellwright ?? lines[i].Excel))
                failures.Add($"{lines[i].Formula} ({lines[i].Entered})\n  Excel {lines[i].Excel}\n  here  {actual}");
        }

        Assert.True(lines.Length > 2_900, "The formulas are not all there.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {lines.Length}:\n" + string.Join("\n", failures.Take(20)));
    }

    [Fact]
    public async Task WhatWasStoredReadsAsItWasEntered()
    {
        Line[] lines = ReadLines();
        using MemoryStream file = await SaveAsync(lines);
        Worksheet sheet = (await Spreadsheet.LoadAsync(file, options: null, TestContext.Current.CancellationToken)).Sheets["S"];

        var failures = new List<string>();
        for (int i = 0; i < lines.Length; i++)
        {
            if (lines[i].Cellwright == "value")
                continue;

            CellRef cell = CellOf(i);
            string? read = sheet.Cell(cell.Row, cell.Column).Formula;
            if (read != ReadsAs.GetValueOrDefault($"{lines[i].Entered} {lines[i].Formula}", lines[i].Formula))
                failures.Add($"{lines[i].Formula} ({lines[i].Entered}) reads as {read}");

            bool isArray = (lines[i].Cellwright ?? lines[i].Excel).StartsWith("array", StringComparison.Ordinal);
            if (sheet.ArrayFormulas.TryGetValue(cell, out _) != isArray)
                failures.Add($"{lines[i].Formula} ({lines[i].Entered}) {(isArray ? "is no array formula any more" : "has become an array formula")}");
        }

        Assert.True(failures.Count == 0, $"{failures.Count} of {lines.Length}:\n" + string.Join("\n", failures.Take(20)));
    }

    private static CellRef CellOf(int line) => new(2 + (2 * line), 20);

    private static async Task<MemoryStream> SaveAsync(Line[] lines)
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        book.Sheets.Add("Q");
        book.Sheets.Add("P");
        sheet["H1"] = "Item";
        sheet["I1"] = "Qty";
        sheet.Tables.Add("Sales", RangeRef.Parse("H1:I4"));
        book.Names.Add("Nums", "=S!$A$1:$A$5");
        book.Names.Add("Arr", "={1,2,3}");
        book.Names.Add("One", "=S!$A$1");
        book.Names.Add("Calc", "=S!$A$1:$A$5*2");

        // A formula of a sheet that keeps a table of origins and is not in it is one from before.
        sheet.FormulaOriginOverrides = [];
        for (int i = 0; i < lines.Length; i++)
        {
            CellRef cell = CellOf(i);
            sheet.Cell(cell.Row, cell.Column).SetFormula(lines[i].Formula);
            if (lines[i].Entered == "array")
                sheet.ArrayFormulas[cell] = new RangeRef(cell);
            if (lines[i].Entered != "before")
                sheet.FormulaOriginOverrides[cell] = FormulaOrigin.Entered;
            else
                sheet.FormulaOriginOverrides.Remove(cell);
        }

        var file = new MemoryStream();
        await book.SaveXlsAsync(file, options: null, TestContext.Current.CancellationToken);
        file.Position = 0;
        return file;
    }

    private static Line[] ReadLines() =>
    [
        .. File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Excel", "formula-tokens.jsonl")).Select(static text =>
        {
            using JsonDocument line = JsonDocument.Parse(text);
            JsonElement root = line.RootElement;
            return new Line(
                root.GetProperty("formula").GetString()!,
                root.GetProperty("entered").GetString()!,
                root.GetProperty("excel").GetString()!,
                root.TryGetProperty("cellwright", out JsonElement known) ? known.GetString() : null);
        }),
    ];
}
