using System.Text.Json;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>Formulas over ranges and arrays, typed the way Excel takes them today.</summary>
public sealed class FormulasEnteredTodayTests
{
    /// <summary>
    /// What the formula shows, spilled cells included, and whether it is one of today's kind. Where
    /// Excel marks a formula that means the same either way, the engine need not: such a formula
    /// computes with arrays inside and nowhere takes one value of a range.
    /// </summary>
    [Fact]
    public void TheyAnswerAsInExcel()
    {
        var survey = new ThreeWaysSurvey("now", static (_, _) => { });
        survey.Run(static (sheet, line) =>
        {
            bool isDynamic = sheet.SpillTable.ContainsKey(ArraySurvey.Home) || sheet.DynamicAnchors.Contains(ArraySurvey.Home);
            bool expected = line.GetProperty("dynamic").GetBoolean();
            if (line.TryGetProperty("cellwright", out JsonElement own) && own.TryGetProperty("dynamic", out JsonElement known))
                return isDynamic == known.GetBoolean() ? null : $"known to be {(isDynamic ? "plain" : "dynamic")}, which has changed";
            if (isDynamic == expected)
                return null;
            if (!expected)
                return "dynamic, and plain in Excel";

            bool meansTheSame = !line.TryGetProperty("shown", out _) && line.TryGetProperty("before", out JsonElement before) &&
                before.GetRawText() == line.GetProperty("now").GetRawText();
            return meansTheSame ? null : "plain, and dynamic in Excel";
        });
    }
}

/// <summary>The same formulas the way they were typed before there were dynamic arrays, and the way older files hold them.</summary>
public sealed class FormulasEnteredBeforeTests
{
    [Fact]
    public void TheyAnswerAsInExcel() => new ThreeWaysSurvey("before", static (sheet, home) =>
    {
        sheet.FormulaOriginOverrides!.Remove(home);
    }).Run();
}

/// <summary>The same formulas entered with Ctrl+Shift+Enter.</summary>
public sealed class ArrayFormulaSurveyTests
{
    [Fact]
    public void TheyAnswerAsInExcel() => new ThreeWaysSurvey("array", static (sheet, home) =>
    {
        sheet.ArrayFormulas[home] = new RangeRef(home, home);
    }).Run();

    /// <summary>One formula for three rows of three columns: what repeats, and where there is nothing left to show.</summary>
    [Fact]
    public void OverAnAreaTheyFillItAsInExcel()
    {
        RangeRef area = RangeRef.Parse("T2:V4");
        var failures = new List<string>();
        int count = 0;
        foreach (JsonElement line in ArraySurvey.Lines("excel-array-areas.jsonl"))
        {
            // Which cell CELL describes without being told is that of the selection in Excel.
            string formula = line.GetProperty("formula").GetString()!;
            if (formula is "CELL(\"row\")" or "CELL(\"address\")")
                continue;

            count++;
            Workbook book = ArraySurvey.Open(out Worksheet sheet);
            sheet.Cell(ArraySurvey.Home).SetFormula(formula);
            sheet.ArrayFormulas[ArraySurvey.Home] = area;
            book.Calculate();
            CellValue[,] shown = ArraySurvey.Shown(sheet, area);
            if (!ArraySurvey.AreSame(line.GetProperty("values"), shown))
                failures.Add(ArraySurvey.Describe(formula, line.GetProperty("values"), shown));
        }

        Assert.True(count > 140, $"Only {count} formulas were read; the survey file looks wrong.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {count} changed:\n{string.Join("\n", failures.Take(25))}");
    }
}

/// <summary>
/// Formulas that go by the cell in line with their own, in other rows than the one all the others
/// were asked in. The answer changes from row to row there, and beside the data there is none.
/// </summary>
public sealed class FormulasInOtherRowsTests
{
    [Fact]
    public void TheyAnswerAsInExcel()
    {
        var failures = new List<string>();
        int count = 0;
        Workbook book = ArraySurvey.Open(out Worksheet sheet);
        foreach (JsonElement line in ArraySurvey.Lines("excel-array-places.jsonl"))
        {
            string formula = line.GetProperty("formula").GetString()!;
            CellRef cell = CellRef.Parse(line.GetProperty("cell").GetString()!);
            foreach (string way in new[] { "now", "before", "array" })
            {
                count++;
                if (ArraySurvey.ReadsWholeColumns(formula))
                    book = ArraySurvey.Open(out sheet);

                sheet.Cell(cell).SetFormula(formula);
                if (way == "before")
                    sheet.FormulaOriginOverrides!.Remove(cell);
                else if (way == "array")
                    sheet.ArrayFormulas[cell] = new RangeRef(cell);

                book.Calculate();
                CellValue[,] shown = ArraySurvey.Shown(sheet, sheet.Cell(cell).SpillRange ?? new RangeRef(cell));
                if (!ArraySurvey.AreSame(line.GetProperty(way), shown))
                    failures.Add($"{cell} {way}: {ArraySurvey.Describe(formula, line.GetProperty(way), shown)}");

                sheet.ArrayFormulas.Clear();
                sheet.Cell(cell).Clear();
            }
        }

        Assert.True(count > 1000, $"Only {count} answers were read; the survey file looks wrong.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {count} changed:\n{string.Join("\n", failures.Take(25))}");
    }
}

/// <summary>
/// The search functions, asked for six keys at a time in 800 columns of numbers, texts, logical
/// values, errors and gaps, in every order. Many of the columns are not sorted the way the search
/// supposes: what comes back then is what Excel's own way of searching happens to run into, and
/// the engine runs into the same.
/// </summary>
public sealed class ExcelLookupSurveyTests
{
    [Fact]
    public void SearchesFindWhatExcelFinds()
    {
        var failures = new List<string>();
        int count = 0;
        foreach (JsonElement line in ArraySurvey.Lines("excel-lookup-searches.jsonl"))
        {
            var book = Workbook.Create();
            Worksheet sheet = book.Sheets.Add("S");
            Worksheet column = book.Sheets.Add("P");
            for (int i = 1; i <= 20; i++)
                sheet[i, 1] = i;

            int length = 0;
            foreach (JsonElement value in line.GetProperty("values").EnumerateArray())
            {
                length++;
                if (value.ValueKind != JsonValueKind.Null)
                    column[length, 1] = ArraySurvey.ToCell(value);
            }

            string keys = "{" + string.Join(";", line.GetProperty("keys").EnumerateArray().Select(Literal)) + "}";
            foreach (JsonProperty found in line.GetProperty("found").EnumerateObject())
            {
                const string Whole = "whole ";
                bool isWhole = found.Name.StartsWith(Whole, StringComparison.Ordinal);
                string formula = found.Name[(isWhole ? Whole.Length : 0)..].Replace("key", keys, StringComparison.Ordinal)
                    .Replace("column", isWhole ? "P!A:A" : $"P!A1:A{length}", StringComparison.Ordinal)
                    .Replace("rows", isWhole ? "A:A" : $"A1:A{length}", StringComparison.Ordinal);
                sheet.Cell("C1").SetFormula(formula);
                book.Calculate(new CalculateOptions { Force = true });

                int row = 0;
                foreach (JsonElement expected in found.Value.EnumerateArray())
                {
                    count++;
                    CellValue actual = sheet[++row, 3];
                    if (!ArraySurvey.IsSame(expected, actual))
                        failures.Add($"{line.GetProperty("values").GetRawText()} {formula} [{row}]: expected {expected.GetRawText()}, got {actual}");
                }
            }
        }

        Assert.True(count > 17_000, $"Only {count} answers were read; the survey file looks wrong.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {count} changed:\n{string.Join("\n", failures.Take(25))}");
    }

    private static string Literal(JsonElement key) =>
        key.ValueKind == JsonValueKind.String ? "\"" + key.GetString() + "\"" : key.GetRawText().ToUpperInvariant();
}

/// <summary>Asks the formulas of <c>excel-array-formulas.jsonl</c>, entered in one of the three ways.</summary>
internal sealed class ThreeWaysSurvey(string way, Action<Worksheet, CellRef> enter)
{
    /// <summary>Runs through the file.</summary>
    /// <param name="check">Another look at the formula once it is calculated; says what is wrong with it.</param>
    public void Run(Func<Worksheet, JsonElement, string?>? check = null)
    {
        var failures = new List<string>();
        int count = 0;
        int known = 0;
        Workbook book = ArraySurvey.Open(out Worksheet sheet);
        foreach (JsonElement line in ArraySurvey.Lines("excel-array-formulas.jsonl"))
        {
            if (!line.TryGetProperty(way, out JsonElement expected))
                continue;

            count++;
            string formula = line.GetProperty("formula").GetString()!;
            if (line.TryGetProperty("cellwright", out JsonElement own) && own.TryGetProperty(way, out JsonElement difference))
            {
                known++;
                expected = difference;
            }

            if (ArraySurvey.ReadsWholeColumns(formula))
                book = ArraySurvey.Open(out sheet);

            sheet.Cell(ArraySurvey.Home).SetFormula(formula);
            enter(sheet, ArraySurvey.Home);
            book.Calculate();

            // A plain formula with a function of today fills its neighbours here; Excel shows the first value.
            RangeRef? area = way == "before" ? new RangeRef(ArraySurvey.Home, ArraySurvey.Home) : null;
            CellValue[,] shown = ArraySurvey.Shown(sheet, area);

            // Excel stops looking for a rate somewhat earlier.
            double tolerance = formula.Contains("XIRR", StringComparison.Ordinal) ? 1e-7 : 1e-9;
            if (!ArraySurvey.AreSame(expected, shown, tolerance))
                failures.Add(ArraySurvey.Describe(formula, expected, shown));
            else if (check?.Invoke(sheet, line) is { } complaint)
                failures.Add($"{formula}: {complaint}");

            sheet.ArrayFormulas.Clear();
            sheet.Cell(ArraySurvey.Home).Clear();
        }

        Assert.True(count > 6000, $"Only {count} formulas were read; the survey file looks wrong.");
        Assert.True(known < 120, $"{known} formulas are known to answer otherwise; the survey file looks wrong.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {count} changed:\n{string.Join("\n", failures.Take(25))}");
    }
}
