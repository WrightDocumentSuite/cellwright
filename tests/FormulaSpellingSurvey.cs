using System.Text.Json;

namespace Cellwright.Tests.Shared;

/// <summary>
/// What Excel 16.0 (build 20326) stored for formulas typed into a cell: the text it shows in the
/// formula bar beside the text it wrote to the file. Both test projects read the same answers —
/// the core for the spelling, the engine for the values.
/// </summary>
/// <remarks>
/// <para>
/// The formulas were typed on sheet <c>S</c> of the workbook <see cref="CreateWorkbook"/>
/// rebuilds. Most rows without a value come from a second run that called every built-in
/// function under a variable of the same name, <c>LET(abs,5,ABS(1)+abs)</c>, to learn which of
/// the two Excel means in front of a bracket.
/// </para>
/// <para>
/// Where the engine knowingly answers something else than Excel, the row says so under
/// <c>cellwright</c>. A known difference that disappears should be struck from the file on
/// purpose, not by accident.
/// </para>
/// </remarks>
internal static class FormulaSpellingSurvey
{
    private const string FileName = "excel-formula-spelling.jsonl";

    /// <summary>
    /// One answer: the formula as shown, as stored, the value it calculated to, and what the
    /// engine makes of it where that is something else.
    /// </summary>
    public sealed record Answer(string Formula, string File, string? Value, string? Cellwright)
    {
        public override string ToString() => Formula;
    }

    /// <summary>Every recorded answer, in the order the formulas were typed.</summary>
    public static IReadOnlyList<Answer> Read()
    {
        var answers = new List<Answer>();
        foreach (string line in System.IO.File.ReadLines(Path.Combine(TestsDirectory(), FileName)))
        {
            if (line.Length == 0)
                continue;
            using JsonDocument document = JsonDocument.Parse(line);
            JsonElement row = document.RootElement;
            answers.Add(new Answer(
                row.GetProperty("formula").GetString()!,
                row.GetProperty("file").GetString()!,
                row.TryGetProperty("value", out JsonElement value) ? value.GetString() : null,
                row.TryGetProperty("cellwright", out JsonElement own) ? own.GetString() : null));
        }

        return answers;
    }

    /// <summary>The workbook the formulas were typed into, without the formulas themselves.</summary>
    public static Workbook CreateWorkbook()
    {
        Workbook book = Workbook.Create();
        Worksheet main = book.Sheets.Add("S");
        for (int row = 1; row <= 5; row++)
        {
            main[$"A{row}"] = row;
            main[$"B{row}"] = $"t{row}";
        }

        main.Cell("L1").SetFormula("SEQUENCE(3)");

        Worksheet data = book.Sheets.Add("Data");
        string[] headers = ["Item", "Amount", "Owner's", "#id"];
        for (int column = 0; column < headers.Length; column++)
            data[1, column + 1] = headers[column];
        for (int row = 2; row <= 4; row++)
        {
            data[$"A{row}"] = $"p{row}";
            data[$"B{row}"] = 10 * row;
            data[$"C{row}"] = "me";
            data[$"D{row}"] = row;
        }

        data.Tables.Add("Sales", "A1:D4");

        Worksheet other = book.Sheets.Add("Other");
        other.Cell("C1").SetFormula("SEQUENCE(4)");
        book.Sheets.Add("x")["A1"] = 7;
        book.Sheets.Add("My Sheet")["A1"] = 9;

        book.Names.Add("Rate", "0.2");
        book.Names.Add("Rate", "0.5", other);
        return book;
    }

    private static string TestsDirectory()
    {
        for (DirectoryInfo? directory = new(AppContext.BaseDirectory); directory is not null; directory = directory.Parent)
        {
            if (System.IO.File.Exists(Path.Combine(directory.FullName, "Cellwright.slnx")))
                return Path.Combine(directory.FullName, "tests");
        }

        throw new DirectoryNotFoundException("The tests are not running from inside the repository.");
    }
}
