using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// What Excel 16.0 (build 20326) answered to formulas over ranges and arrays, and the workbook it
/// was asked against. The files beside this one hold the answers, one formula to a line.
/// </summary>
/// <remarks>
/// Every formula stood in T2 of sheet S, unless its line names another cell, and was entered three
/// times: the way a formula is typed today, the way it was typed before there were dynamic arrays,
/// and with Ctrl+Shift+Enter. Where a line has a <c>cellwright</c> entry the engine knowingly answers
/// something else, for the reason <c>why</c> gives. The tests assert both, as
/// <see cref="ExcelSurveyTests"/> does: a known difference that disappears is struck from the file on
/// purpose.
/// </remarks>
internal static partial class ArraySurvey
{
    /// <summary>The cell every formula was asked in.</summary>
    public static readonly CellRef Home = new(2, 20);

    /// <summary>Opens the workbook the questions were asked against, with sheet S at hand.</summary>
    public static Workbook Open(out Worksheet sheet)
    {
        var book = Workbook.Create();
        using JsonDocument data = JsonDocument.Parse(File.ReadAllText(PathOf("excel-array-workbook.json")));
        foreach (JsonProperty table in data.RootElement.GetProperty("sheets").EnumerateObject())
        {
            Worksheet target = book.Sheets.Add(table.Name);
            var formulas = new List<CellRef>();
            foreach (JsonProperty cell in table.Value.EnumerateObject())
            {
                if (cell.Value.ValueKind == JsonValueKind.Object)
                {
                    target.Cell(cell.Name).SetFormula(cell.Value.GetProperty("formula").GetString()!);
                    formulas.Add(CellRef.Parse(cell.Name));
                }
                else
                {
                    target[cell.Name] = ToCell(cell.Value);
                }
            }

            // Formulas the way a file brings them, so that one without an entry reads the old way.
            target.FormulaOriginOverrides = [];
            foreach (CellRef formula in formulas)
                target.FormulaOriginOverrides[formula] = FormulaOrigin.Entered;
        }

        foreach (JsonProperty name in data.RootElement.GetProperty("names").EnumerateObject())
            book.Names.Add(name.Name, name.Value.GetString()!);
        foreach (JsonProperty table in data.RootElement.GetProperty("tables").EnumerateObject())
        {
            string[] place = table.Value.GetString()!.Split('!');
            book.Sheets[place[0]].Tables.Add(table.Name, place[1]);
        }

        sheet = book.Sheets["S"];
        return book;
    }

    /// <summary>
    /// Whether a formula looks at whole rows or columns. What an earlier formula left behind would
    /// count there, so such a one gets a workbook of its own.
    /// </summary>
    public static bool ReadsWholeColumns(string formula) => WholeColumns().IsMatch(formula);

    /// <summary>The lines of one of the files.</summary>
    public static IEnumerable<JsonElement> Lines(string fileName)
    {
        foreach (string line in File.ReadLines(PathOf(fileName)))
        {
            using JsonDocument document = JsonDocument.Parse(line);
            yield return document.RootElement.Clone();
        }
    }

    /// <summary>What a formula shows: its value, or every value it spilled.</summary>
    public static CellValue[,] Shown(Worksheet sheet, RangeRef? area)
    {
        RangeRef range = area ?? sheet.Cell(Home).SpillRange ?? new RangeRef(Home, Home);
        var values = new CellValue[range.RowCount, range.ColumnCount];
        for (int row = 0; row < range.RowCount; row++)
        {
            for (int column = 0; column < range.ColumnCount; column++)
                values[row, column] = sheet[range.Start.Row + row, range.Start.Column + column];
        }

        return values;
    }

    /// <summary>Whether the values are the expected ones: a single one, or rows of them.</summary>
    public static bool AreSame(JsonElement expected, CellValue[,] actual, double tolerance = 1e-9)
    {
        if (expected.ValueKind != JsonValueKind.Array)
            return actual.Length == 1 && IsSame(expected, actual[0, 0], tolerance);
        if (expected.GetArrayLength() != actual.GetLength(0) || expected[0].GetArrayLength() != actual.GetLength(1))
            return false;

        for (int row = 0; row < actual.GetLength(0); row++)
        {
            for (int column = 0; column < actual.GetLength(1); column++)
            {
                if (!IsSame(expected[row][column], actual[row, column], tolerance))
                    return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Whether a value is the expected one. An empty cell shows as a zero, and an error is given by
    /// its name, on its own or as <c>{"error": "…"}</c>.
    /// </summary>
    public static bool IsSame(JsonElement expected, CellValue actual, double tolerance = 1e-9) => expected.ValueKind switch
    {
        JsonValueKind.Null => actual.IsBlank || (actual.IsNumber && actual.GetNumber() == 0),
        JsonValueKind.True or JsonValueKind.False => actual.IsBoolean && actual.GetBoolean() == expected.GetBoolean(),
        JsonValueKind.Object => actual.IsError && actual.ToString() == expected.GetProperty("error").GetString(),
        JsonValueKind.String when actual.IsError => actual.ToString() == expected.GetString(),
        JsonValueKind.String => actual.IsText && actual.GetText() == expected.GetString(),
        _ => IsNear(expected.GetDouble(), actual, tolerance),
    };

    /// <summary>What was expected and what came, for a message.</summary>
    public static string Describe(string formula, JsonElement expected, CellValue[,] actual)
    {
        IEnumerable<string> rows = Enumerable.Range(0, Math.Min(6, actual.GetLength(0))).Select(row => string.Join(
            ", ", Enumerable.Range(0, Math.Min(6, actual.GetLength(1))).Select(column => actual[row, column].ToString())));
        string wanted = expected.GetRawText();
        return $"{formula}: expected {(wanted.Length > 200 ? wanted[..200] : wanted)}, got [{string.Join("; ", rows)}]";
    }

    public static string PathOf(string fileName)
    {
        for (DirectoryInfo? directory = new(AppContext.BaseDirectory); directory is not null; directory = directory.Parent)
        {
            if (File.Exists(Path.Combine(directory.FullName, "Cellwright.slnx")))
                return Path.Combine(directory.FullName, "tests", "Cellwright.Formulas.Tests", fileName);
        }

        throw new DirectoryNotFoundException("The tests are not running from inside the repository.");
    }

    public static CellValue ToCell(JsonElement value) => value.ValueKind switch
    {
        JsonValueKind.Null => CellValue.Blank,
        JsonValueKind.Number => CellValue.Number(value.GetDouble()),
        JsonValueKind.True or JsonValueKind.False => CellValue.Boolean(value.GetBoolean()),
        JsonValueKind.String => CellValue.Text(value.GetString()!),
        _ => CellValue.Error(value.GetProperty("error").GetString() == "#N/A" ? ExcelError.NotAvailable : ExcelError.DivisionByZero),
    };

    private static bool IsNear(double expected, CellValue actual, double tolerance)
    {
        if (actual.IsBlank)
            return expected == 0;
        if (actual.Kind is not (CellValueKind.Number or CellValueKind.DateTime or CellValueKind.TimeSpan))
            return false;

        double difference = Math.Abs(expected - actual.ToSerialNumber());
        return difference <= tolerance * Math.Max(1, Math.Abs(expected));
    }

    [GeneratedRegex(@"\b([A-Z]+:[A-Z]+|\d+:\d+)\b")]
    private static partial Regex WholeColumns();
}
