using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Names that belong to a sheet, names seen from another one, and names of several areas.
/// </summary>
public sealed class NameScopeTests
{
    [Theory]
    [InlineData("Main", "Rate", "5")]
    [InlineData("Data", "Rate", "7")]
    [InlineData("Main", "Data!Rate", "7")]
    [InlineData("Data", "Data!Rate", "7")]
    [InlineData("Main", "Rate+Data!Rate", "12")]
    [InlineData("Main", "SUM(Data!Box)", "30")]
    [InlineData("Data", "SUM(Box)", "30")]
    // The name of the workbook, seen from a sheet that has none of its own.
    [InlineData("Data", "Main!Rate", "5")]
    // The name of the workbook, also where the sheet has one of its own.
    [InlineData("Data", "[0]!Rate", "5")]
    [InlineData("Data", "[0]!Rate+Rate", "12")]
    [InlineData("Main", "Box", "#NAME?")]
    [InlineData("Main", "Data!Nothing", "#NAME?")]
    [InlineData("Main", "[0]!Box", "#NAME?")]
    // The areas of a name are taken one after the other, also where two of them overlap.
    [InlineData("Main", "SUM(Areas)", "53")]
    [InlineData("Main", "AREAS(Areas)", "3")]
    [InlineData("Main", "INDEX(Areas,1,1,2)", "20")]
    [InlineData("Main", "SUM(Areas Data!A1:B1)", "11")]
    [InlineData("Main", "Areas", "#VALUE!")]
    public void ANameIsLookedUpFromWhereItIsUsed(string sheet, string formula, string expected) =>
        Assert.Equal(expected, Sample().Sheets[sheet].Evaluate(formula, "H1").ToString());

    [Fact]
    public void AFormulaFollowsTheCellsBehindANameOfAnotherSheet()
    {
        Workbook book = Sample();
        Worksheet main = book.Sheets["Main"];
        main.Cell("E1").SetFormula("SUM(Data!Box)");
        main.Cell("E2").SetFormula("SUM(Areas)");
        book.Calculate();
        Assert.Equal(30, main["E1"].GetNumber());

        book.Sheets["Data"]["B2"] = 100;
        book.Calculate();
        Assert.Equal(110, main["E1"].GetNumber());
        Assert.Equal(213, main["E2"].GetNumber());
    }

    [Theory]
    [InlineData("Facts", "Facts!Rate*SUM(Facts!Box)")]
    [InlineData("Q1 2026", "'Q1 2026'!Rate*SUM('Q1 2026'!Box)")]
    [InlineData("R2D2", "'R2D2'!Rate*SUM('R2D2'!Box)")]
    public void ANameKeepsItsSheetWhenThatIsRenamed(string name, string expected)
    {
        Workbook book = Sample();
        Worksheet main = book.Sheets["Main"];
        main.Cell("E1").SetFormula("Data!Rate*SUM(Data!Box)");
        book.Sheets["Data"].Name = name;
        book.Calculate(new CalculateOptions { Force = true });

        Assert.Equal(expected, main.Cell("E1").Formula);
        Assert.Equal(210, main["E1"].GetNumber());
    }

    [Fact]
    public void ANameOfASheetThatIsGoneIsAReferenceError()
    {
        Workbook book = Sample();
        Worksheet main = book.Sheets["Main"];
        main.Cell("E1").SetFormula("Data!Rate");
        main.Cell("E2").SetFormula("SUM(Data!Box)");
        book.Sheets.Remove("Data");
        book.Calculate(new CalculateOptions { Force = true });

        Assert.Equal(ExcelError.Reference, main["E1"].GetError());
        Assert.Equal(ExcelError.Reference, main["E2"].GetError());
    }

    /// <summary>
    /// Names Excel takes for something else unless they stand in apostrophes: cells of either
    /// style, a logical value, a number and signs that end a word.
    /// </summary>
    [Theory]
    [InlineData("R2D2", "'R2D2'!A1")]
    [InlineData("c5x", "'c5x'!A1")]
    [InlineData("A1", "'A1'!A1")]
    [InlineData("TRUE", "'TRUE'!A1")]
    [InlineData("2026", "'2026'!A1")]
    [InlineData("a'b", "'a''b'!A1")]
    [InlineData("Цена€", "'Цена€'!A1")]
    [InlineData("«Итоги»", "'«Итоги»'!A1")]
    [InlineData("a\u00A0b", "'a\u00A0b'!A1")]
    [InlineData("Лист1", "Лист1!A1")]
    [InlineData("Q1x", "Q1x!A1")]
    [InlineData("_a", "_a!A1")]
    public void ASheetNameStandsInApostrophesWhereItNeedsThem(string name, string expected)
    {
        Workbook book = Workbook.Create();
        Worksheet data = book.Sheets.Add("Data");
        Worksheet main = book.Sheets.Add("Main");
        data["A1"] = 4;
        main.Cell("A1").SetFormula("Data!A1");
        data.Name = name;
        Assert.Equal(expected, main.Cell("A1").Formula);

        book.Calculate(new CalculateOptions { Force = true });
        Assert.Equal(4, main["A1"].GetNumber());
        Assert.Equal(4, main.Evaluate(expected, "B1").GetNumber());
    }

    /// <summary>
    /// Main and Data hold 1, 2, 3 and 10, 20 in columns A and B. Rate is 5 in the workbook and 7
    /// on Data, Box is Data!B1:B2 on Data alone, and Areas are three ranges of Data.
    /// </summary>
    private static Workbook Sample()
    {
        Workbook book = Workbook.Create();
        Worksheet main = book.Sheets.Add("Main");
        Worksheet data = book.Sheets.Add("Data");
        foreach (Worksheet sheet in (Worksheet[])[main, data])
        {
            sheet["A1"] = 1;
            sheet["A2"] = 2;
            sheet["A3"] = 3;
            sheet["B1"] = 10;
            sheet["B2"] = 20;
        }

        book.Names.Add("Rate", "5");
        book.Names.Add("Rate", "7", data);
        book.Names.Add("Box", "Data!$B$1:$B$2", data);
        book.Names.Add("Areas", "Data!$A$1:$A$2,Data!$B$2,Data!$B$1:$B$2");
        return book;
    }
}
