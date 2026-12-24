using Cellwright.Formulas.Parsing;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Structured references: <c>Table[Column]</c> and its relatives. They name a table rather than
/// coordinates, so what matters is that they follow the table and read the right band of it.
/// </summary>
public sealed class StructuredReferenceTests
{
    private static Worksheet Sheet()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = "Item";
        sheet["B1"] = "Qty";
        sheet["C1"] = "Price";
        for (int row = 2; row <= 5; row++)
        {
            sheet[row, 1] = $"item{row - 1}";
            sheet[row, 2] = row - 1;
            sheet[row, 3] = (row - 1) * 100;
        }

        sheet[6, 1] = "Total";
        sheet[6, 2] = 10;
        sheet[6, 3] = 1000;
        sheet.Tables.Add(new ExcelTable
        {
            Name = "Sales",
            Range = RangeRef.Parse("A1:C6"),
            Columns = ["Item", "Qty", "Price"],
            HasHeaderRow = true,
            HasTotalsRow = true,
        });

        return sheet;
    }

    [Theory]
    [InlineData("SUM(Sales[Qty])", 10.0)]
    [InlineData("SUM(Sales[Price])", 1000.0)]
    [InlineData("COUNT(Sales[Qty])", 4.0)]
    [InlineData("SUM(Sales[[#Data],[Qty]])", 10.0)]
    [InlineData("SUM(Sales[[#Totals],[Qty]])", 10.0)]
    [InlineData("SUM(Sales[[#All],[Qty]])", 20.0)]
    [InlineData("SUM(Sales[[Qty]:[Price]])", 1010.0)]
    [InlineData("COUNTA(Sales[[#Headers],[Qty]])", 1.0)]
    [InlineData("SUM(Sales[#Data])", 1010.0)]
    public void BandsAndColumnsResolveAgainstTheTable(string formula, double expected)
    {
        Assert.Equal(expected, Sheet().Evaluate(formula, "E1").GetNumber(), precision: 8);
    }

    [Fact]
    public void ThisRowReadsTheRowTheFormulaSitsOn()
    {
        Worksheet sheet = Sheet();

        // Naming the table works from anywhere; the bare form only inside the table itself.
        Assert.Equal(3.0, sheet.Evaluate("Sales[@Qty]", "E4").GetNumber());
        Assert.Equal(300.0, sheet.Evaluate("[@Price]", "A4").GetNumber());
        Assert.Equal(900.0, sheet.Evaluate("[@Qty]*[@Price]", "A4").GetNumber());
    }

    [Fact]
    public void ColumnNamesWithSpacesAndEscapesWork()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = "Unit price";
        sheet["A2"] = 25;
        sheet.Tables.Add(new ExcelTable
        {
            Name = "Items",
            Range = RangeRef.Parse("A1:A2"),
            Columns = ["Unit price"],
        });

        Assert.Equal(25.0, sheet.Evaluate("SUM(Items[Unit price])", "C1").GetNumber());
        Assert.Equal(25.0, sheet.Evaluate("SUM(Items[[Unit price]])", "C1").GetNumber());
    }

    [Fact]
    public void UnknownTablesAndColumnsGiveReferenceErrors()
    {
        Worksheet sheet = Sheet();

        Assert.Equal(ExcelError.Reference, sheet.Evaluate("SUM(Missing[Qty])", "E1").GetError());
        Assert.Equal(ExcelError.Reference, sheet.Evaluate("SUM(Sales[Nope])", "E1").GetError());

        // A bare this-row reference outside the table has no table to read. One that names the
        // table and a column of it only lacks the row.
        Assert.Equal(ExcelError.Reference, sheet.Evaluate("[@Qty]", "E20").GetError());
        Assert.Equal(ExcelError.Reference, sheet.Evaluate("Sales[@Nope]", "E20").GetError());
        Assert.Equal(ExcelError.Value, sheet.Evaluate("Sales[@Qty]", "E20").GetError());
    }

    /// <summary>
    /// Excel's answers for tables with and without a row of headings and one of totals: the first
    /// row and how many there are, or <c>#REF!</c> for a band the table goes without.
    /// </summary>
    [Theory]
    [InlineData("[#Totals]", "5+1", "#REF!", "5+1", "#REF!")]
    [InlineData("[[#Totals],[Qty]]", "5+1", "#REF!", "5+1", "#REF!")]
    [InlineData("[[#Data],[#Totals],[Qty]]", "2+4", "2+3", "2+4", "2+3")]
    [InlineData("[#Headers]", "1+1", "#REF!", "#REF!", "1+1")]
    [InlineData("[[#Headers],[Item]:[Qty]]", "1+1", "#REF!", "#REF!", "1+1")]
    [InlineData("[[#Headers],[#Data]]", "1+4", "2+3", "2+3", "1+4")]
    [InlineData("[#All]", "1+5", "2+3", "2+4", "1+4")]
    [InlineData("[#Data]", "2+3", "2+3", "2+3", "2+3")]
    [InlineData("[Qty]", "2+3", "2+3", "2+3", "2+3")]
    [InlineData("[]", "2+3", "2+3", "2+3", "2+3")]
    public void ABandTheTableGoesWithoutIsNotThere(string band, string whole, string bare, string summed, string titled)
    {
        Worksheet sheet = FourTables();
        Assert.Equal([whole, bare, summed, titled], new[] { "Whole", "Bare", "Summed", "Titled" }.Select(table =>
            sheet.Evaluate($"ROW(INDEX({table}{band},1,1))&\"+\"&ROWS({table}{band})", "N9").ToString()));
    }

    /// <summary>In Excel the row of a formula counts only beside the data, not beside headings or totals.</summary>
    [Theory]
    [InlineData("Whole")]
    [InlineData("Bare")]
    [InlineData("Summed")]
    [InlineData("Titled")]
    public void ThisRowIsOneOfTheData(string table)
    {
        Worksheet sheet = FourTables();
        Assert.Equal(
            ["#VALUE!", "1", "2", "5", "#VALUE!", "#VALUE!"],
            Enumerable.Range(1, 6).Select(row => sheet.Evaluate($"{table}[@Qty]", $"N{row}").ToString()));
    }

    /// <summary>The same three records in tables with headings and totals, with neither, and with one of the two.</summary>
    private static Worksheet FourTables()
    {
        Worksheet sheet = Workbook.Create().Sheets.Add("S");
        Add("Whole", "A1:B5", hasHeadings: true, hasTotals: true);
        Add("Bare", "D2:E4", hasHeadings: false, hasTotals: false);
        Add("Summed", "G2:H5", hasHeadings: false, hasTotals: true);
        Add("Titled", "J1:K4", hasHeadings: true, hasTotals: false);
        return sheet;

        void Add(string name, string range, bool hasHeadings, bool hasTotals)
        {
            RangeRef area = RangeRef.Parse(range);
            int column = area.Start.Column;
            string[] items = ["a", "b", "c"];
            int[] quantities = [1, 2, 5];
            for (int i = 0; i < 3; i++)
            {
                sheet[i + 2, column] = items[i];
                sheet[i + 2, column + 1] = quantities[i];
            }

            if (hasHeadings)
            {
                sheet[1, column] = "Item";
                sheet[1, column + 1] = "Qty";
            }

            if (hasTotals)
            {
                sheet[5, column] = "Total";
                sheet[5, column + 1] = 8;
            }

            sheet.Tables.Add(new ExcelTable
            {
                Name = name,
                Range = area,
                Columns = ["Item", "Qty"],
                HasHeaderRow = hasHeadings,
                HasTotalsRow = hasTotals,
            });
        }
    }

    [Fact]
    public void ReferencesFollowTheTableWhenRowsAreInserted()
    {
        Worksheet sheet = Sheet();
        sheet.Cell("E1").SetFormula("SUM(Sales[Qty])");
        sheet.Workbook.Calculate();
        Assert.Equal(10.0, sheet["E1"].GetNumber());

        sheet.InsertRows(3);
        sheet["B3"] = 7;
        sheet.Workbook.Calculate();

        // The table grew a row and the formula, untouched, now covers it as well.
        Assert.Equal("SUM(Sales[Qty])", sheet.Cell("E1").Formula);
        Assert.Equal(17.0, sheet["E1"].GetNumber());
    }

    [Fact]
    public void EditingACellInsideTheTableRecalculatesWhatReadsIt()
    {
        Worksheet sheet = Sheet();
        sheet.Cell("E1").SetFormula("SUM(Sales[Qty])");
        sheet.Workbook.Calculate();

        sheet["B3"] = 20;
        sheet.Workbook.Calculate();

        Assert.Equal(28.0, sheet["E1"].GetNumber());
    }

    /// <summary>A file holds the long form of <c>[@Qty]</c>, with or without the table's name.</summary>
    [Fact]
    public async Task ThisRowReferencesCalculateTheSameAfterSavingAndLoading()
    {
        Worksheet sheet = Sheet();
        sheet.Cell("E3").SetFormula("Sales[@Qty]*Sales[@Price]");
        sheet.Cell("E4").SetFormula("SUM(Sales[@[Qty]:[Price]])");
        sheet.Workbook.Calculate();
        Assert.Equal(400.0, sheet["E3"].GetNumber());

        using var saved = new MemoryStream();
        await sheet.Workbook.SaveAsync(saved, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        saved.Position = 0;
        Workbook loaded = await Workbook.LoadAsync(saved, cancellationToken: TestContext.Current.CancellationToken);
        loaded.Calculate(new CalculateOptions { Force = true });
        Worksheet reloaded = loaded.Sheets[sheet.Name];

        Assert.Equal("Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]", reloaded.Cell("E3").Formula);
        Assert.Equal(sheet["E3"], reloaded["E3"]);
        Assert.Equal(sheet["E4"], reloaded["E4"]);
        Assert.Equal(900.0, reloaded.Evaluate("[[#This Row],[Qty]]*[[#This Row],[Price]]", "A4").GetNumber());
    }

    /// <summary>
    /// The row left at the edge after the totals or the header row was deleted is data. Taken
    /// for the row that is gone, it would silently drop out of every sum.
    /// </summary>
    [Theory]
    [InlineData(6, 1, 10.0)]
    [InlineData(5, 2, 6.0)]
    [InlineData(1, 1, 10.0)]
    [InlineData(1, 2, 9.0)]
    public void ReferencesCoverEveryDataRowThatADeletionLeaves(int first, int count, double expected)
    {
        Worksheet sheet = Sheet();

        sheet.DeleteRows(first, count);

        Assert.Equal(expected, sheet.Evaluate("SUM(Sales[Qty])", "E1").GetNumber());
    }

    [Theory]
    [InlineData("SUM(Sales[Qty])")]
    [InlineData("Sales[@Qty]*2")]
    [InlineData("SUM(Sales[[#All],[Qty]:[Price]])")]
    [InlineData("[@[Unit price]]")]
    public void RenderingReproducesTheOriginalSpelling(string formula)
    {
        FormulaProgram program = FormulaParser.Parse(formula, Workbook.Create());

        Assert.Equal(formula, FormulaRenderer.Render(program, null));
    }

    [Fact]
    public void ParsingSplitsTheSpecIntoBandsAndColumns()
    {
        Assert.Equal(
            new TableRef("Sales", "Qty", null, TableArea.None, "Sales[Qty]"),
            TableRef.Parse("Sales", "[Qty]", "Sales[Qty]"));

        Assert.Equal(
            new TableRef("Sales", "Qty", "Price", TableArea.All, "Sales[[#All],[Qty]:[Price]]"),
            TableRef.Parse("Sales", "[[#All],[Qty]:[Price]]", "Sales[[#All],[Qty]:[Price]]"));

        Assert.Equal(
            new TableRef(null, "Unit price", null, TableArea.ThisRow, "[@[Unit price]]"),
            TableRef.Parse(null, "[@[Unit price]]", "[@[Unit price]]"));
    }
}
