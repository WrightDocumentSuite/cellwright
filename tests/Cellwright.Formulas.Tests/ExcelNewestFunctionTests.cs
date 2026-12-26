using System.Text.Json;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Functions Excel got last: <c>GROUPBY</c>, <c>PIVOTBY</c>, <c>PERCENTOF</c>, <c>TRIMRANGE</c> with
/// the dots in a range, the regular expressions, and functions passed by their names.
/// </summary>
/// <remarks>
/// A line with <c>cells</c> begins a sheet, and the questions below it were asked on it, each in
/// column AZ and <c>rows</c> rows below the one before. <c>"refused"</c> stands where Excel does not
/// take the formula. What Excel wrote in the language of its interface (<c>Итого</c>, <c>СУММ</c>)
/// is in English here, as the engine writes it. A <c>cellwright</c> entry is what the engine
/// knowingly answers instead; <c>docs/formulas.md</c> says why.
/// </remarks>
public sealed class ExcelNewestFunctionTests
{
    private const string Refused = "refused";

    [Theory]
    [InlineData("excel-grouping.jsonl", 3000, 71)]
    [InlineData("excel-regular-expressions.jsonl", 1450, 40)]
    [InlineData("excel-trimmed-references.jsonl", 470, 3)]
    [InlineData("excel-functions-as-values.jsonl", 410, 16)]
    public void TheyAnswerAsInExcel(string fileName, int atLeast, int knownDifferences)
    {
        var failures = new List<string>();
        int count = 0;
        int known = 0;
        foreach (List<JsonElement> lines in SheetsOf(fileName))
        {
            Workbook book = Open(lines[0], out Worksheet sheet);
            int step = lines[0].GetProperty("rows").GetInt32();
            for (int i = 1; i < lines.Count; i++)
            {
                if (!IsRefused(Expected(lines[i])))
                    sheet.Cell(PlaceOf(i, step)).SetFormula(FormulaOf(lines[i]));
            }

            book.Calculate();
            for (int i = 1; i < lines.Count; i++)
            {
                JsonElement expected = Expected(lines[i]);
                string formula = FormulaOf(lines[i]);
                count++;
                if (lines[i].TryGetProperty("cellwright", out _))
                    known++;
                if (IsRefused(expected))
                {
                    if (!IsRefusedHere(formula))
                        failures.Add($"{formula}: is taken");
                    continue;
                }

                CellRef place = PlaceOf(i, step);
                RangeRef area = sheet.Cell(place).SpillRange ?? new RangeRef(place, place);
                CellValue[,] shown = ArraySurvey.Shown(sheet, area);
                if (!ArraySurvey.AreSame(expected, shown, tolerance: 1e-14))
                    failures.Add(ArraySurvey.Describe(formula, expected, shown));
            }
        }

        Assert.True(count >= atLeast, $"Only {count} questions were read; the file looks wrong.");
        Assert.True(known <= knownDifferences, $"{known} questions are known to be answered otherwise.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {count} changed:\n{string.Join("\n", failures.Take(25))}");
    }

    private static CellRef PlaceOf(int question, int step) => new(1 + (step * (question - 1)), 52);

    private static string FormulaOf(JsonElement line) => line.GetProperty("formula").GetString()!;

    private static JsonElement Expected(JsonElement line) =>
        line.TryGetProperty("cellwright", out JsonElement own) ? own : line.GetProperty("excel");

    private static bool IsRefused(JsonElement answer) => answer.ValueKind == JsonValueKind.String && answer.GetString() == Refused;

    private static bool IsRefusedHere(string formula)
    {
        var book = Workbook.Create();
        book.Sheets.Add("S");
        try
        {
            book.Evaluate(formula);
            return false;
        }
        catch (FormulaParseException)
        {
            return true;
        }
    }

    private static Workbook Open(JsonElement setup, out Worksheet sheet)
    {
        var book = Workbook.Create();
        sheet = book.Sheets.Add("S");
        foreach (JsonProperty cell in setup.GetProperty("cells").EnumerateObject())
        {
            // A formula begins with =, and an apostrophe marks a text that looks like something else.
            string? text = cell.Value.ValueKind == JsonValueKind.String ? cell.Value.GetString() : null;
            if (text is ['=', ..])
                sheet.Cell(cell.Name).SetFormula(text[1..]);
            else
                sheet[cell.Name] = text is ['\'', ..] ? CellValue.Text(text[1..]) : ArraySurvey.ToCell(cell.Value);
        }

        if (setup.TryGetProperty("names", out JsonElement names))
        {
            foreach (JsonProperty name in names.EnumerateObject())
                book.Names.Add(name.Name, name.Value.GetString()!.TrimStart('='));
        }

        return book;
    }

    private static List<List<JsonElement>> SheetsOf(string fileName)
    {
        var sheets = new List<List<JsonElement>>();
        foreach (JsonElement line in ArraySurvey.Lines(fileName))
        {
            if (line.TryGetProperty("cells", out _))
                sheets.Add([]);
            sheets[^1].Add(line);
        }

        return sheets;
    }
}
