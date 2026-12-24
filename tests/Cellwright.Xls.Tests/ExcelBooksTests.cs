using System.Globalization;
using System.Text;
using Cellwright.Formulas;
using Cellwright.Formulas.Engine;
using Cellwright.Formulas.Parsing;
using Xunit;

namespace Cellwright.Xls.Tests;

/// <summary>
/// Small workbooks that Excel 16.0 saved in each of its formats: read from the binary ones and
/// held against the <c>.xlsx</c> of the same book, which has the formulas as text.
/// </summary>
/// <remarks>
/// The corpus tests do this with other people's files where those are at hand. These books were
/// made for what such files seldom have: array formulas next to dynamic ones, names and sheets
/// that are easily taken for something else, references off the edge of the old grid, links to
/// other workbooks, deleted sheets, tables that a formula of an earlier sheet refers to and every
/// kind of conditional format. The names ending in 95 are those of the format of Excel 5 and 95.
/// </remarks>
public sealed class ExcelBooksTests
{
    /// <summary>Where a binary format holds something else than the <c>.xlsx</c>, and what that is.</summary>
    private static readonly Dictionary<string, string> Known = new(StringComparer.Ordinal)
    {
        // A function that came after Excel 5 is stored there as what it answered.
        ["names-95.xls S!P34"] = "#N/A",
        ["deleted-95.xls S!H28"] = "#N/A",

        // Off the edge of the sheet there was then.
        ["links.xls S!O1"] = "#REF!+A1",
        ["links-95.xls S!O1"] = "#REF!+A1",

        // Of two rows that are the same Excel 5 keeps the signs the other way round.
        ["links-95.xls S!H12"] = "SUM(A$2:B2)",
        ["links-95.xls S!I12"] = "SUM(B$2:C2)",
        ["links-95.xls S!J12"] = "SUM(C$2:D2)",

        // The new format numbers the workbooks it links to, the old ones have them by path.
        ["links S!B1"] = "'[Other Book.xlsx]Data'!A1",
        ["links S!B2"] = "SUM('[Other Book.xlsx]Data'!A1:A3)",
        ["links S!B3"] = "SUM('[Other Book.xlsx]Data:R 1'!A1)",
        ["links S!B4"] = "'Other Book.xlsx'!Rate",
        ["links S!B5"] = "'[Other Book.xlsx]Data'!Mine",
        ["links S!B6"] = "'[second.xls]T'!$A$1+A1",
        ["links S!B7"] = "'[Other Book.xlsx]R 1'!A1*2",
        ["links S!B8"] = "SUM('[Other Book.xlsx]Data'!A:A)",
        ["links Ext"] = "'[Other Book.xlsx]Data'!$A$1",

        // There the file does not say which sheet the name belongs to.
        ["links.xlsb S!B5"] = "'Other Book.xlsx'!Mine",
    };

    static ExcelBooksTests() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    [Theory]
    [InlineData("arrays.xlsx", "arrays.xls")]
    [InlineData("arrays.xlsx", "arrays.xlsb")]
    [InlineData("names.xlsx", "names.xls")]
    [InlineData("names.xlsx", "names.xlsb")]
    [InlineData("names.xlsx", "names-95.xls")]
    [InlineData("links.xlsx", "links.xls")]
    [InlineData("links.xlsx", "links.xlsb")]
    [InlineData("links.xlsx", "links-95.xls")]
    [InlineData("edges-from-xls.xlsx", "edges.xls")]
    [InlineData("edges.xlsx", "edges.xlsb")]
    [InlineData("edges-from-95.xlsx", "edges-95.xls")]
    [InlineData("deleted.xlsx", "deleted.xls")]
    [InlineData("deleted.xlsx", "deleted.xlsb")]
    [InlineData("deleted.xlsx", "deleted-95.xls")]
    [InlineData("tables.xlsx", "tables.xlsb")]
    public async Task FormulasAndNamesReadAsExcelWritesThem(string text, string binary)
    {
        Workbook expected = await OpenAsync(text);
        Workbook actual = await OpenAsync(binary);
        Assert.Equal(expected.Sheets.Select(static sheet => sheet.Name), actual.Sheets.Select(static sheet => sheet.Name));

        // An .xlsx has a filled formula in its first cell only until something is computed.
        SharedFormulaExpander.Expand(expected, new ProgramCache(expected), onWarning: null);

        bool marksDynamicArrays = binary.EndsWith(".xlsb", StringComparison.Ordinal);
        var failures = new List<string>();
        int formulas = 0;
        foreach (Worksheet sheet in expected.Sheets)
        {
            Worksheet other = actual.Sheets[sheet.Name];
            foreach (CellRef cell in CellsOf(sheet).Union(CellsOf(other)))
            {
                string at = $"{sheet.Name}!{cell}";
                string? formula = sheet.Cell(cell.Row, cell.Column).Formula;
                formulas += formula is null ? 0 : 1;
                Expect(at, Expected(binary, at) ?? formula, other.Cell(cell.Row, cell.Column).Formula);
                Expect(at + " value", Shown(sheet, cell), Shown(other, cell));
                Expect(at + " kind", KindOf(sheet, cell, marksDynamicArrays), KindOf(other, cell, marksDynamicArrays));
            }
        }

        foreach (string name in NamesOf(expected).Keys.Union(NamesOf(actual).Keys))
            Expect(name, Expected(binary, name) ?? NamesOf(expected).GetValueOrDefault(name), NamesOf(actual).GetValueOrDefault(name));

        Assert.True(formulas > 2, "The book has no formulas; the file looks wrong.");
        Assert.True(failures.Count == 0, string.Join("\n", failures));

        void Expect(string what, string? wanted, string? got)
        {
            if (wanted != got)
                failures.Add($"{binary} {what}: expected {wanted}, got {got}");
        }
    }

    /// <summary>
    /// What was read computes to what Excel had stored, which takes the arrays, the places that
    /// want one value and the names seen from another sheet to be read for what they are.
    /// </summary>
    [Theory]
    [InlineData("arrays.xls")]
    [InlineData("arrays.xlsb")]
    [InlineData("names.xls")]
    [InlineData("names.xlsb")]
    [InlineData("names-95.xls")]
    [InlineData("deleted.xls")]
    [InlineData("deleted.xlsb")]
    [InlineData("deleted-95.xls")]
    [InlineData("tables.xlsx")]
    [InlineData("tables.xlsb")]
    public async Task FormulasComputeToWhatExcelStored(string file)
    {
        Workbook stored = await OpenAsync(file);
        Workbook computed = await OpenAsync(file);
        computed.Calculate(new CalculateOptions { Force = true });

        var failures = new List<string>();
        foreach (Worksheet sheet in stored.Sheets)
        {
            Worksheet other = computed.Sheets[sheet.Name];
            foreach (CellRef cell in CellsOf(sheet).Union(CellsOf(other)))
            {
                // The formula of a function the format has no number for is lost, its value is not.
                if (Known.GetValueOrDefault($"{file} {sheet.Name}!{cell}") == "#N/A")
                    continue;

                if (Shown(sheet, cell) != Shown(other, cell))
                    failures.Add($"{sheet.Name}!{cell} {sheet.Cell(cell.Row, cell.Column).Formula}: Excel {Shown(sheet, cell)}, here {Shown(other, cell)}");
            }
        }

        Assert.True(failures.Count == 0, string.Join("\n", failures));
    }

    [Theory]
    [InlineData("rules.xlsx", "rules.xls")]
    [InlineData("rules.xlsx", "rules.xlsb")]
    [InlineData("names.xlsx", "names.xls")]
    [InlineData("names.xlsx", "names.xlsb")]
    [InlineData("edges-from-xls.xlsx", "edges.xls")]
    [InlineData("edges.xlsx", "edges.xlsb")]
    [InlineData("validations.xlsx", "validations.xls")]
    [InlineData("validations.xlsx", "validations.xlsb")]
    [InlineData("periods.xlsx", "periods.xlsb")]
    public async Task RulesReadAsExcelWritesThem(string text, string binary)
    {
        Workbook expected = await OpenAsync(text);
        Workbook actual = await OpenAsync(binary);
        bool isOld = binary.EndsWith(".xls", StringComparison.Ordinal);

        int rules = 0;
        foreach (Worksheet sheet in expected.Sheets)
        {
            Worksheet other = actual.Sheets[sheet.Name];
            string[] formats = [.. sheet.ConditionalFormats.Select(rule => Describe(rule, isOld)).Order(StringComparer.Ordinal)];
            string[] validations = [.. sheet.Validations.Select(Describe).Order(StringComparer.Ordinal)];
            Assert.Equal(formats, other.ConditionalFormats.Select(rule => Describe(rule, isOld)).Order(StringComparer.Ordinal));
            Assert.Equal(validations, other.Validations.Select(Describe).Order(StringComparer.Ordinal));
            rules += formats.Length + validations.Length;
        }

        Assert.True(rules > 0, "The book has no rules; the file looks wrong.");
    }

    /// <summary>
    /// The old format has no word for these. Excel writes a formula that asks the same, and the
    /// rule reads as that formula.
    /// </summary>
    [Fact]
    public async Task RulesTheOldFormatLacksReadAsTheFormulaExcelPutInTheirPlace()
    {
        Worksheet sheet = (await OpenAsync("rules.xls")).Sheets[0];
        Assert.Equal("LARGE(($I$1:$I$10),MIN( 3,COUNT($I$1:$I$10)))<=I1", FormulaAt("I1:I10"));
        Assert.Equal("K1>AVERAGE( IF(ISERROR($K$1:$K$10), \"\", IF(ISBLANK($K$1:$K$10), \"\", $K$1:$K$10)))", FormulaAt("K1:K10"));
        Assert.Equal("(N1-AVERAGE($N$1:$N$10))>=STDEVP($N$1:$N$10)*(1)", FormulaAt("N1:N10"));
        Assert.Equal("AND(COUNTIF($P$1:$P$10, P1)>1,NOT(ISBLANK(P1)))", FormulaAt("P1:P10"));

        string FormulaAt(string range) =>
            Assert.Single(Assert.Single(sheet.ConditionalFormats, rule => rule.Ranges[0] == RangeRef.Parse(range)).Formulas);
    }

    private static async Task<Workbook> OpenAsync(string name) => await Spreadsheet.LoadAsync(
        Path.Combine(AppContext.BaseDirectory, "Fixtures", "Excel", name), options: null, TestContext.Current.CancellationToken);

    /// <summary>What is known of a place in one file, or else in every binary format of the book.</summary>
    private static string? Expected(string file, string place) =>
        Known.TryGetValue($"{file} {place}", out string? here) ? here
        : Known.GetValueOrDefault($"{file.Split('.', '-')[0]} {place}");

    private static IEnumerable<CellRef> CellsOf(Worksheet sheet) =>
        sheet.UsedRange is { } used ? Enumerable.Range(used.Start.Row, used.RowCount).SelectMany(row =>
            Enumerable.Range(used.Start.Column, used.ColumnCount).Select(column => new CellRef(row, column))) : [];

    /// <summary>The value of a cell, a date as the number it is stored as.</summary>
    private static string Shown(Worksheet sheet, CellRef cell)
    {
        CellValue value = sheet[cell.Row, cell.Column];
        return value.Kind is CellValueKind.Number or CellValueKind.DateTime or CellValueKind.TimeSpan
            ? value.ToSerialNumber().ToString("G13", CultureInfo.InvariantCulture)
            : value.ToString();
    }

    /// <summary>
    /// How a formula was entered and the cells it fills. The old formats know no dynamic arrays:
    /// there Excel writes one as if it had been entered with Ctrl+Shift+Enter over the cells it
    /// filled.
    /// </summary>
    private static string KindOf(Worksheet sheet, CellRef cell, bool marksDynamicArrays)
    {
        if (sheet.ArrayFormulas.TryGetValue(cell, out RangeRef range))
            return $"array over {range}";
        if (!sheet.SpillTable.TryGetValue(cell, out range) && !sheet.DynamicAnchors.Contains(cell))
            return "plain";
        return $"{(marksDynamicArrays ? "dynamic" : "array")} over {(range == default ? new RangeRef(cell) : range)}";
    }

    /// <summary>The names of a book, but for the one Excel keeps for the range of a filter: that is read as the filter.</summary>
    private static Dictionary<string, string> NamesOf(Workbook book) => book.Names
        .Where(static name => !name.Name.EndsWith("_FilterDatabase", StringComparison.Ordinal) && name.Name != "_ФильтрБазыДанных")
        .ToDictionary(static name => (name.Scope is null ? "" : name.Scope.Name + "!") + name.Name, static name => name.RefersTo);

    private static string Describe(DataValidation rule) =>
        $"{string.Join(",", rule.Ranges)} {rule.Type} {rule.Operator} [{rule.Formula1}] [{rule.Formula2}]";

    /// <summary>A rule as both files can say it.</summary>
    private static string Describe(ConditionalFormatRule rule, bool isOld)
    {
        string place = $"{string.Join(",", rule.Ranges)} {rule.Priority}{(rule.StopIfTrue ? " stops" : "")}";

        // The text format keeps the look of a data bar in an extension, and such a rule is
        // carried through as it is without being taken apart.
        if (rule.IsOpaque || rule.Type == ConditionalFormatType.DataBar)
            return $"{place} a bar";

        ConditionalFormatType type = rule.Type;
        string formulas = string.Join("; ", rule.Formulas);
        if (isOld && type is not (ConditionalFormatType.CellIs or ConditionalFormatType.ColorScale or ConditionalFormatType.IconSet))
        {
            bool hasFormula = type is not (ConditionalFormatType.Top10 or ConditionalFormatType.AboveAverage or
                ConditionalFormatType.UniqueValues or ConditionalFormatType.DuplicateValues);
            if (!hasFormula || formulas.Contains("$10", StringComparison.Ordinal))
                formulas = "a formula in its place";
            type = ConditionalFormatType.Expression;
        }

        IEnumerable<ConditionalValue> thresholds = rule.ColorScale?.Values ?? rule.IconSet?.Values ?? [];
        string measured = string.Join("; ", thresholds.Select(static value => $"{value.Type} {value.Value?.Replace("S!", "", StringComparison.Ordinal)} {value.GreaterThanOrEqual}"));

        // SUM was entered in English in an Excel that takes only Russian names in a rule.
        return $"{place} {type} {rule.Operator} [{formulas.Replace("_xludf.", "", StringComparison.Ordinal)}] {measured}" +
            (isOld ? "" : $" {rule.Text} {rule.TimePeriod} {rule.Rank} {rule.Bottom} {rule.Percent} {rule.Above} {rule.EqualAverage} {rule.StandardDeviation}");
    }
}
