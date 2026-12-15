using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Holds the engine to what Excel answered, case by case. The survey files beside this one
/// were produced by Excel 16.0 (build 20326) under a Russian regional format: the same
/// formulas typed into a cell, under six settings of the decimal and group separators.
/// </summary>
/// <remarks>
/// Each line says what Excel answered and, where this engine knowingly answers something else,
/// what that is. Both are asserted: an agreement that breaks is a regression, and a known
/// difference that disappears should be struck from the file on purpose, not by accident. The
/// known differences are of two kinds — letters Excel under that locale refuses and this
/// engine accepts (<c>dd.mm.yyyy</c>, <c>General</c>), and a handful of formats nobody is
/// expected to write (the calendar codes <c>e</c>, <c>b</c> and <c>g</c>, a grouping comma
/// inside an exponent's mantissa).
/// </remarks>
public sealed class ExcelSurveyTests
{
    [Fact]
    public void TextAndValueTextFunctionsAnswerAsExcelDid()
    {
        var failures = new List<string>();
        int checkedCases = 0;
        int agreed = 0;
        var cultures = new Dictionary<(string Decimal, string Group), CultureInfo>();

        Workbook book = SurveySheet(out Worksheet sheet);
        foreach (JsonElement row in ReadLines("excel-text-survey.jsonl"))
        {
            string formula = row.GetProperty("formula").GetString()!;
            string excel = row.GetProperty("excel").GetString()!;
            bool excelError = row.TryGetProperty("error", out JsonElement flag) && flag.GetBoolean();
            bool differs = row.TryGetProperty("cellwright", out JsonElement own);
            string expected = differs ? own.GetString()! : excel;
            bool expectedError = differs
                ? row.TryGetProperty("cellwrightError", out JsonElement ownFlag) && ownFlag.GetBoolean()
                : excelError;

            CultureInfo? culture = null;
            if (row.TryGetProperty("decimal", out JsonElement decimalSeparator))
            {
                (string, string) key = (decimalSeparator.GetString()!, row.GetProperty("group").GetString()!);
                if (!cultures.TryGetValue(key, out culture))
                    cultures[key] = culture = Russian(key.Item1, key.Item2);
            }

            sheet.Cell("M20").SetFormula(formula);
            book.Calculate(new CalculateOptions { Force = true, FormatCulture = culture });
            CellValue actual = sheet["M20"];

            checkedCases++;
            if (!differs)
                agreed++;
            string shown = actual.IsNumber
                ? actual.GetNumber().ToString("R", CultureInfo.InvariantCulture)
                : actual.ToString();
            if (shown != expected || actual.IsError != expectedError)
            {
                failures.Add(
                    $"{formula} [{(culture is null ? "invariant" : culture.NumberFormat.NumberDecimalSeparator + "|" + culture.NumberFormat.NumberGroupSeparator)}]: " +
                    $"expected '{expected}', got '{shown}'{(differs ? $" (Excel: '{excel}')" : "")}");
            }
        }

        Assert.True(checkedCases > 2400, $"Only {checkedCases} cases were read; the survey file looks wrong.");
        Assert.True(agreed > 2250, $"Only {agreed} cases are expected to agree with Excel; the survey file looks wrong.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {checkedCases} cases changed:\n{string.Join("\n", failures.Take(25))}");
    }

    /// <summary>
    /// <c>INDEX</c> with a zero, an omitted or a single index, over ranges and over arrays:
    /// what comes back is a row, a column, the whole source, a cell — or, for a single index
    /// into a rectangle, <c>#REF!</c> from a range and a row from an array. And what it is
    /// like to be handed the result: over a range it is a reference, so an aggregate skips
    /// the text in it, <c>A1:INDEX(…)</c> is a range and <c>ROW</c> knows where it points.
    /// The two known differences are a formula that is nothing but such a reference, which
    /// Excel spills and this engine reads by implicit intersection, as it does a bare
    /// <c>=A1:A3</c>.
    /// </summary>
    [Fact]
    public void IndexAnswersAsExcelDid()
    {
        var failures = new List<string>();
        int agreed = 0;

        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Sheet1");
        for (int r = 1; r <= 3; r++)
        {
            sheet[r, 1] = r;
            sheet[r, 2] = r * 10;
            sheet[r, 3] = r * 100;
        }

        // A number typed as text, for the cases that ask whether it is skipped or coerced.
        sheet["E2"] = "5";

        foreach (JsonElement row in ReadLines("excel-index-survey.jsonl"))
        {
            string formula = row.GetProperty("formula").GetString()!;
            string excel = row.GetProperty("excel").GetString()!;
            bool excelError = row.TryGetProperty("error", out JsonElement flag) && flag.GetBoolean();
            bool differs = row.TryGetProperty("cellwright", out JsonElement own);
            string expected = differs ? own.GetString()! : excel;
            bool expectedError = differs
                ? row.TryGetProperty("cellwrightError", out JsonElement ownFlag) && ownFlag.GetBoolean()
                : excelError;
            if (!differs)
                agreed++;

            sheet.Cell("M20").SetFormula(formula);
            book.Calculate(new CalculateOptions { Force = true });
            CellValue actual = sheet["M20"];
            string shown = actual.IsNumber
                ? actual.GetNumber().ToString("R", CultureInfo.InvariantCulture)
                : actual.ToString();
            if (shown != expected || actual.IsError != expectedError)
                failures.Add($"{formula}: expected '{expected}', got '{shown}'{(differs ? $" (Excel: '{excel}')" : "")}");
        }

        Assert.True(agreed >= 110, $"Only {agreed} cases are expected to agree with Excel; the survey file looks wrong.");
        Assert.True(failures.Count == 0, string.Join("\n", failures));
    }

    /// <summary>
    /// Which formulas are stored as dynamic arrays. Excel decides when the formula is entered;
    /// here the calculation decides, from what the formula did. The two agree wherever this
    /// engine evaluates a formula over a whole range at all — the known differences in the file
    /// are the functions it does not yet apply element by element.
    /// </summary>
    [Fact]
    public async Task FormulasAreStoredAsDynamicArraysWhereExcelStoresThemSo()
    {
        var failures = new List<string>();
        int agreed = 0;
        foreach (JsonElement row in ReadLines("excel-dynamic-formulas.jsonl"))
        {
            string formula = row.GetProperty("formula").GetString()!;
            string excel = row.GetProperty("excel").GetString()!;
            bool differs = row.TryGetProperty("cellwright", out JsonElement own);
            string expected = differs ? own.GetString()! : excel;
            if (!differs)
                agreed++;

            var book = Workbook.Create();
            Worksheet sheet = book.Sheets.Add("Sheet1");
            for (int r = 1; r <= 3; r++)
            {
                sheet[r, 1] = r;
                sheet[r, 2] = r * 10;
                sheet[r, 3] = r * 100;
            }

            book.Names.Add("MyCell", "Sheet1!$A$1");
            book.Names.Add("MyRange", "Sheet1!$A$1:$A$3");
            sheet.Cell("Z10").SetFormula(formula);
            book.Calculate();

            using var saved = new MemoryStream();
            await book.SaveAsync(saved, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
            saved.Position = 0;
            string xml;
            using (var archive = new ZipArchive(saved, ZipArchiveMode.Read))
            using (var reader = new StreamReader(archive.GetEntry("xl/worksheets/sheet1.xml")!.Open()))
                xml = await reader.ReadToEndAsync(TestContext.Current.CancellationToken);

            int at = xml.IndexOf("<c r=\"Z10\"", StringComparison.Ordinal);
            string cell = xml[at..(xml.IndexOf("</c>", at, StringComparison.Ordinal) + 4)];
            string actual = cell.Contains("t=\"array\"", StringComparison.Ordinal) && cell.Contains(" cm=\"", StringComparison.Ordinal)
                ? "dynamic"
                : "plain";
            if (actual != expected)
                failures.Add($"{formula}: expected {expected}, got {actual} (Excel: {excel})");
        }

        Assert.True(agreed >= 75, $"Only {agreed} formulas are expected to agree with Excel; the survey file looks wrong.");
        Assert.True(failures.Count == 0, string.Join("\n", failures));
    }

    /// <summary>The sheet the survey formulas were typed into.</summary>
    private static Workbook SurveySheet(out Worksheet sheet)
    {
        var book = Workbook.Create();
        sheet = book.Sheets.Add("Sheet1");
        for (int r = 1; r <= 3; r++)
        {
            sheet[r, 1] = r;
            sheet[r, 2] = r * 10;
            sheet[r, 3] = r * 100;
        }

        sheet["F1"] = 0.5;
        sheet["F2"] = 45000;
        sheet["F3"] = 1234.5;
        sheet.Cell("G1").SetFormula("\"\"");
        sheet["G2"] = "x";
        return book;
    }

    /// <summary>
    /// The culture of the Excel the survey ran in, with the separators of one of its settings.
    /// Everything a platform's locale data might spell differently is pinned.
    /// </summary>
    private static CultureInfo Russian(string decimalSeparator, string groupSeparator)
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("ru-RU").Clone();
        culture.NumberFormat.NumberDecimalSeparator = decimalSeparator;
        culture.NumberFormat.NumberGroupSeparator = groupSeparator;
        culture.NumberFormat.NegativeSign = "-";
        culture.NumberFormat.PositiveSign = "+";
        culture.NumberFormat.PercentSymbol = "%";
        culture.NumberFormat.CurrencySymbol = "\u20BD";
        return CultureInfo.ReadOnly(culture);
    }

    private static IEnumerable<JsonElement> ReadLines(string fileName)
    {
        foreach (string line in File.ReadLines(Path.Combine(TestDirectory(), fileName)))
        {
            if (line.Length == 0)
                continue;
            using JsonDocument document = JsonDocument.Parse(line);
            yield return document.RootElement.Clone();
        }
    }

    private static string TestDirectory()
    {
        for (DirectoryInfo? directory = new(AppContext.BaseDirectory); directory is not null; directory = directory.Parent)
        {
            if (File.Exists(Path.Combine(directory.FullName, "Cellwright.slnx")))
                return Path.Combine(directory.FullName, "tests", "Cellwright.Formulas.Tests");
        }

        throw new DirectoryNotFoundException("The tests are not running from inside the repository.");
    }
}
