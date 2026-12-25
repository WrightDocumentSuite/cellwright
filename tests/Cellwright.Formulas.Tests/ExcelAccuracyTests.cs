using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Holds the numbers to Excel's: what Excel 16.0 (build 20326) computed for some thirty-one thousand
/// formulas chosen where an answer is easy to get wrong: ends of months, first and last days of the
/// calendar, halves, sums that should come to nothing, tails of distributions, text that looks like
/// a number.
/// </summary>
/// <remarks>
/// As in <see cref="ExcelSurveyTests"/>, a line says what Excel answered and, where this engine
/// knowingly answers something else, what that is and why. Both are asserted. The numbers are
/// compared to as many digits as the two can agree on: a series of divisions or a search for a root
/// ends in noise that differs with every order of operations.
/// </remarks>
public sealed partial class ExcelAccuracyTests
{
    /// <summary>Bonds, coupons, odd periods and the days between two dates, under both calendars.</summary>
    [Fact]
    public void SecuritiesAnswerAsExcelDid() => Check("excel-securities.jsonl", 1e-10, 4_516, 143);

    /// <summary>Depreciation, rounding, powers, whole steps and what is left near zero.</summary>
    [Fact]
    public void NumberRulesAnswerAsExcelDid() => Check("excel-number-rules.jsonl", 1e-13, 3_511, 2);

    /// <summary>
    /// Sums over cells, and what the sum leaves when it should be nothing: that is where the order
    /// of the additions shows, so the leftover is compared as it is.
    /// </summary>
    [Fact]
    public void SumsAnswerAsExcelDid() => Check("excel-sums.jsonl", 1e-14, 550, 0);

    /// <summary>Which text is a number, and which number it is: in arithmetic, functions and criteria.</summary>
    [Fact]
    public void NumbersInTextAreReadAsExcelReadsThem() => Check("excel-number-texts.jsonl", 1e-13, 1_007, 3);

    /// <summary>Distributions and their inverses from the middle to the far tails.</summary>
    [Fact]
    public void DistributionsAnswerAsExcelDid() => Check("excel-distributions.jsonl", 1e-12, 2_762, 143);

    /// <summary>Determinants, inverses and products of matrices, the nearly singular among them.</summary>
    [Fact]
    public void MatricesAnswerAsExcelDid() => Check("excel-matrices.jsonl", 1e-12, 368, 2);

    /// <summary>
    /// Nearly every function at the limits of its arguments, and which of several errors it answers
    /// with; the units of <c>CONVERT</c>, complex numbers, formats without a digit before the point.
    /// </summary>
    [Fact]
    public void FunctionsAnswerAsExcelDid() => Check("excel-functions.jsonl", 1e-12, 5_646, 35);

    /// <summary>
    /// The functions Excel 2013 brought and those that came to this library as late: bits and bases,
    /// combinations with repetition, growth rates, complex hyperbolics, sines of pi and of angles,
    /// amounts in Thai words, what an XPath finds in an XML text.
    /// </summary>
    [Fact]
    public void NewerFunctionsAnswerAsExcelDid() => Check("excel-newer-functions.jsonl", 1e-12, 2_495, 8);

    /// <summary>
    /// <c>ROUND</c> and its relatives, whole steps and numbers written as text, where the sixteenth
    /// digit is all that matters. These are the same to the last bit.
    /// </summary>
    [Fact]
    public void RoundingAnswersAsExcelDidToTheLastBit() => Check("excel-rounding.jsonl", 0, 2_092, 2);

    /// <summary>
    /// Sines, whole powers, growth, products and quotients to the last bit. Everything here comes
    /// from additions and multiplications alone, so it is the same on every system.
    /// </summary>
    [Fact]
    public void ArithmeticAnswersAsExcelDidToTheLastBit() => Check("excel-last-bit.jsonl", 0, 2_211, 0);

    /// <summary>
    /// Logarithms, broken powers, hyperbolic functions and their inverses. They rest on the
    /// logarithm and the exponential of the platform, which may be off by one bit.
    /// </summary>
    [Fact]
    public void ElementaryFunctionsAnswerAsExcelDid() => Check("excel-elementary.jsonl", 4.5e-16, 2_156, 0);

    /// <summary>
    /// Texts that look the same: characters nobody sees, accents apart from their letters, joined
    /// letters. Which functions take them for the same is part of it.
    /// </summary>
    [Fact]
    public void TextsThatLookTheSameCompareAsInExcel() => Check("excel-same-texts.jsonl", 0, 1_122, 34);

    /// <summary>
    /// <c>FORECAST.ETS</c> and its companions: the weights chosen, the season found, the step read
    /// from dates of all kinds, and what is said about a date inside the data or far from it.
    /// </summary>
    [Fact]
    public void ForecastsAnswerAsExcelDid() => Check("excel-smoothing.jsonl", 1e-9, 2_152, 18);

    /// <summary>
    /// What <c>INDIRECT</c> takes for a reference in either notation. The formula of each line stands
    /// in the row the line names, because <c>R[-1]C</c> counts from there.
    /// </summary>
    [Fact]
    public void IndirectReadsReferencesAsExcelDoes()
    {
        Workbook book = ReferenceBook(out Worksheet sheet);
        var cases = new List<(int Row, string Formula, JsonElement Line)>();
        foreach (JsonElement line in ReadLines("excel-indirect.jsonl"))
        {
            string formula;
            if (line.TryGetProperty("formula", out JsonElement written))
            {
                formula = written.GetString()!;
            }
            else
            {
                string text = line.GetProperty("text").GetString()!.Replace("\"", "\"\"", StringComparison.Ordinal);
                string call = $"INDIRECT(\"{text}\",{(line.GetProperty("a1").GetBoolean() ? "TRUE" : "FALSE")})";
                formula = $"CELL(\"address\",{call})&\"|\"&ROWS({call})&\"|\"&COLUMNS({call})&\"|\"&AREAS({call})";
            }

            cases.Add((line.GetProperty("row").GetInt32(), formula, line));
        }

        // The surveys were three sheets, so a row may be named more than once.
        var failures = new List<string>();
        int differ = 0;
        while (cases.Count > 0)
        {
            var asked = new Dictionary<int, (string Formula, JsonElement Line)>();
            cases.RemoveAll(c => asked.TryAdd(c.Row, (c.Formula, c.Line)));
            foreach ((int row, (string formula, _)) in asked)
                sheet.Cell(row, FormulaColumn).SetFormula(formula);

            // A name of a spill is known only when the spill is there.
            book.Calculate(new CalculateOptions { Force = true });
            book.Calculate(new CalculateOptions { Force = true });
            foreach ((int row, (string formula, JsonElement line)) in asked)
            {
                bool differs = line.TryGetProperty("cellwright", out JsonElement own);
                differ += differs ? 1 : 0;
                string expected = (differs ? own : line.GetProperty("excel")).GetString()!;
                string actual = sheet[row, FormulaColumn].ToString();
                if (actual != expected)
                    failures.Add($"E{row} {formula}: expected {expected}, got {actual}");
            }
        }

        Assert.Equal(26, differ);
        Assert.True(failures.Count == 0, $"{failures.Count} cases changed:\n{string.Join("\n", failures.Take(25))}");
    }

    /// <summary>The column the formulas are typed into.</summary>
    private const int FormulaColumn = 5;

    /// <summary>The sheets, names and the table the survey of <c>INDIRECT</c> had around it.</summary>
    private static Workbook ReferenceBook(out Worksheet sheet)
    {
        var book = Workbook.Create();
        sheet = book.Sheets.Add("Main");
        Worksheet other = book.Sheets.Add("Data 1");
        book.Sheets.Add("R1C1x");

        foreach ((string name, string refersTo) in new[]
        {
            ("total", "Main!$B$2:$C$4"), ("near", "'Data 1'!$B$7"), ("shifted", "Main!B$2"), ("whole", "Main!$B:$B"),
            ("unq", "Main!A1"), ("both", "Main!$A$1:Main!$B$2"), ("col", "Sales[Qty]"), ("tab", "Sales"),
            ("heads", "Sales[[#Headers],[Qty]]"), ("hash", "Main!$K$1#"),
            ("Rate", "0.5"), ("words", "\"A1\""), ("lost", "#REF!"), ("again", "total"), ("braces", "(Main!$A$1)"),
            ("plus", "+Main!$A$1"), ("single", "@Main!$A$1"), ("two", "Main!$A$1,Main!$C$3"),
            ("cross", "Main!$A$1:$B$5 Main!$B$2:$C$3"), ("moved", "OFFSET(Main!$A$1,2,2)"),
            ("chosen", "IF(TRUE,Main!$A$1)"), ("joined", "Main!$A$1:INDEX(Main!$A$1:$C$9,3,3)"),
        })
        {
            book.Names.Add(name, refersTo);
        }

        book.Names.Add("own", "'Data 1'!$D$4", other);
        sheet["H1"] = "Qty";
        sheet["I1"] = "Sum";
        sheet["H2"] = 1;
        sheet["H3"] = 2;
        sheet.Tables.Add("Sales", "H1:I3");
        sheet.Cell("K1").SetFormula("SEQUENCE(3)");
        return book;
    }

    /// <summary>
    /// Asks every formula of a file and compares the answers. A formula with cells of its own gets a
    /// calculation to itself; the others share one.
    /// </summary>
    private static void Check(string fileName, double tolerance, int lines, int knownDifferences)
    {
        var failures = new List<string>();
        int read = 0;
        int differ = 0;
        var plain = new Dictionary<(bool From1904, bool Criteria), List<JsonElement>>();
        Workbook own = Workbook.Create();
        Worksheet cells = own.Sheets.Add("Sheet1");
        Worksheet condition = own.Sheets.Add("D"); // what DSUM and DAVERAGE choose by: all of the column
        condition["A10"] = "h";
        condition["A11"] = "<>7777";
        foreach (JsonElement line in ReadLines(fileName))
        {
            read++;
            differ += line.TryGetProperty("cellwright", out _) ? 1 : 0;
            if (line.TryGetProperty("cells", out JsonElement given))
            {
                cells.Range("A1:H8").Clear();
                foreach (JsonProperty cell in given.EnumerateObject())
                    cells[cell.Name] = Value(cell.Value);
                cells.Cell("Z100").SetFormula(line.GetProperty("formula").GetString()!);
                own.Calculate(new CalculateOptions { Force = true });
                Compare(line, cells["Z100"], ExcelDateSystem.Date1900, tolerance, failures);
                continue;
            }

            (bool, bool) kind = (line.TryGetProperty("1904", out _), line.TryGetProperty("criteria", out _));
            if (!plain.TryGetValue(kind, out List<JsonElement>? group))
                plain[kind] = group = [];
            group.Add(line);
        }

        foreach (((bool from1904, bool criteria), List<JsonElement> group) in plain)
        {
            var book = Workbook.Create();
            if (from1904)
                book.DateSystem = ExcelDateSystem.Date1904;
            Worksheet sheet = book.Sheets.Add("Sheet1");
            if (criteria)
                WriteCriteriaCells(sheet);
            for (int i = 0; i < group.Count; i++)
                sheet.Cell(i + 1, FormulaColumn).SetFormula(group[i].GetProperty("formula").GetString()!);
            book.Calculate();
            for (int i = 0; i < group.Count; i++)
                Compare(group[i], sheet[i + 1, FormulaColumn], book.DateSystem, tolerance, failures);
        }

        Assert.Equal(lines, read);
        Assert.Equal(knownDifferences, differ);
        Assert.True(failures.Count == 0, $"{failures.Count} of {read} cases changed:\n{string.Join("\n", failures.Take(25))}");
    }

    private static void Compare(JsonElement line, CellValue actual, ExcelDateSystem system, double tolerance, List<string> failures)
    {
        bool differs = line.TryGetProperty("cellwright", out JsonElement own);
        JsonElement expected = differs ? own : line.GetProperty("excel");
        bool same = expected.ValueKind switch
        {
            JsonValueKind.Number => actual.Kind is CellValueKind.Number or CellValueKind.DateTime or CellValueKind.TimeSpan &&
                Near(expected.GetDouble(), actual.ToSerialNumber(system), tolerance),
            JsonValueKind.True or JsonValueKind.False => actual.IsBoolean && actual.GetBoolean() == expected.GetBoolean(),
            _ => actual.ToString() == expected.GetString() ||
                (tolerance > 0 && SameComplex(expected.GetString()!, actual.ToString())),
        };
        if (same)
            return;

        var message = new StringBuilder(line.GetProperty("formula").GetString()).Append(": expected ").Append(expected.GetRawText())
            .Append(", got ").Append(actual.IsNumber ? actual.GetNumber().ToString("R", CultureInfo.InvariantCulture) : actual.ToString());
        if (differs)
            message.Append(" (Excel: ").Append(line.GetProperty("excel").GetRawText()).Append(')');
        if (line.TryGetProperty("cells", out JsonElement cells))
            message.Append(" over ").Append(cells.GetRawText());
        failures.Add(message.ToString());
    }

    /// <summary>Zero is only ever near itself: a leftover of 5E-17 is the mistake being looked for.</summary>
    private static bool Near(double expected, double actual, double tolerance) =>
        expected.Equals(actual) || Math.Abs(expected - actual) <= tolerance * Math.Min(Math.Abs(expected), Math.Abs(actual));

    /// <summary>
    /// The text of a complex number shows fifteen digits, and the last of them depends on the
    /// exponential of the platform.
    /// </summary>
    private static bool SameComplex(string expected, string actual)
    {
        Match first = ComplexNumber().Match(expected);
        Match second = ComplexNumber().Match(actual);
        return first.Success && second.Success && first.Groups["unit"].Value == second.Groups["unit"].Value &&
            Near(Part(first, "real"), Part(second, "real"), FifteenthDigit) &&
            Near(Part(first, "imaginary"), Part(second, "imaginary"), FifteenthDigit);

        static double Part(Match number, string name) =>
            number.Groups[name].Success ? double.Parse(number.Groups[name].Value, CultureInfo.InvariantCulture) : 0;
    }

    private const double FifteenthDigit = 1.01e-14;

    [GeneratedRegex(@"^(?<real>[+-]?\d+(\.\d+)?(E[+-]\d+)?)??(?<imaginary>[+-]?\d+(\.\d+)?(E[+-]\d+)?)(?<unit>[ij])$", RegexOptions.ExplicitCapture)]
    private static partial Regex ComplexNumber();

    /// <summary>The cells the criteria were asked over: numbers, and text that reads like them.</summary>
    private static void WriteCriteriaCells(Worksheet sheet)
    {
        CellValue[] values =
        [
            0.0625, "1:30", 43845, "2020-01-15", 1.5, "1 1/2", -1, "(1)", 1000, "1,000", 1, "\u20AC1", "1%", 0.01,
            46147, "5-5", 43845.0625, "2020-01-15 1:30", "abc", default, true,
        ];
        for (int i = 0; i < values.Length; i++)
        {
            if (!values[i].IsBlank)
                sheet[i + 1, 1] = values[i];
        }
    }

    private static CellValue Value(JsonElement element) => element.ValueKind switch
    {
        JsonValueKind.Number => element.GetDouble(),
        JsonValueKind.String => element.GetString()!,
        _ => element.GetBoolean(),
    };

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
