using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Circular references, with and without iteration. Every expected value in the theories
/// below was read from Excel 16.0 (build 20326) recalculating a workbook with the same
/// formulas twice: after the first pass and after the second.
/// </summary>
public sealed class IterativeCalculationTests
{
    /// <summary>
    /// One recalculation is as many rounds as the settings allow; the second pass starts from
    /// where the first one stopped. Sheets are separated by '|' and named before a ':'.
    /// </summary>
    [Theory]
    // The order inside a round is by position — row by row, left to right — not by dependency.
    [InlineData("S: B1=A2+1; A2=0.5*B1", 1, 0.001, "S!B1=1; S!A2=0.5", "S!B1=1.5; S!A2=0.75")]
    [InlineData("S: A2=B1+1; B1=0.5*A2", 1, 0.001, "S!B1=0; S!A2=1", "S!B1=0.5; S!A2=1.5")]
    [InlineData("S: B1=A1+1; A1=0.5*B1", 1, 0.001, "S!A1=0; S!B1=1", "S!A1=0.5; S!B1=1.5")]
    [InlineData("S: A1=B1+1; B1=0.5*A1", 1, 0.001, "S!A1=1; S!B1=0.5", "S!A1=1.5; S!B1=0.75")]
    [InlineData("S: A2=A1+1; A1=0.5*A2", 1, 0.001, "S!A1=0; S!A2=1", "S!A1=0.5; S!A2=1.5")]
    [InlineData("S: A1=A2+1; A2=0.5*A1", 1, 0.001, "S!A1=1; S!A2=0.5", "S!A1=1.5; S!A2=0.75")]
    // Sheets go in the alphabetical order of their names, whatever the tab order is.
    [InlineData("Zeta: A1=Alpha!A1+1 | Alpha: A1=0.5*Zeta!A1", 1, 0.001, "Zeta!A1=1; Alpha!A1=0", "Zeta!A1=1.5; Alpha!A1=0.5")]
    [InlineData("Zeta: A1=0.5*Alpha!A1 | Alpha: A1=Zeta!A1+1", 1, 0.001, "Zeta!A1=0.5; Alpha!A1=1", "Zeta!A1=0.75; Alpha!A1=1.5")]
    [InlineData("Z: A1='a'!A1+1 | a: A1=0.5*Z!A1", 1, 0.001, "Z!A1=1; a!A1=0", "Z!A1=1.5; a!A1=0.5")]
    [InlineData("a-b: A1=ab!A1+1 | ab: A1=0.5*'a-b'!A1", 1, 0.001, "a-b!A1=1; ab!A1=0", "a-b!A1=1.5; ab!A1=0.5")]
    [InlineData("ab: A1='a-b'!A1+1 | a-b: A1=0.5*ab!A1", 1, 0.001, "ab!A1=1; a-b!A1=0.5", "ab!A1=1.5; a-b!A1=0.75")]
    [InlineData("f: A1='\u00E9'!A1+1 | \u00E9: A1=0.5*f!A1", 1, 0.001, "f!A1=1; \u00E9!A1=0", "f!A1=1.5; \u00E9!A1=0.5")]
    [InlineData("a9: A1='a10'!A1+1 | a10: A1=0.5*'a9'!A1", 1, 0.001, "a9!A1=1; a10!A1=0", "a9!A1=1.5; a10!A1=0.5")]
    [InlineData("ab: A1='a b'!A1+1 | a b: A1=0.5*ab!A1", 1, 0.001, "ab!A1=1; a b!A1=0", "ab!A1=1.5; a b!A1=0.5")]
    [InlineData("\u041B\u0438\u0441\u0442: A1=Sheet!A1+1 | Sheet: A1=0.5*\u041B\u0438\u0441\u0442!A1", 1, 0.001, "\u041B\u0438\u0441\u0442!A1=1; Sheet!A1=0", "\u041B\u0438\u0441\u0442!A1=1.5; Sheet!A1=0.5")]
    [InlineData("\u044F: A1=\u0411!A1+1 | \u0411: A1=0.5*\u044F!A1", 1, 0.001, "\u044F!A1=1; \u0411!A1=0", "\u044F!A1=1.5; \u0411!A1=0.5")]
    [InlineData("C: A1=B!A1+1 | A: A1='C'!A1+1 | B: A1=A!A1+1", 1, 0.001, "C!A1=3; A!A1=1; B!A1=2", "C!A1=6; A!A1=4; B!A1=5")]
    // A longer cycle and a formula downstream of it take part in the same walk.
    [InlineData("S: C1=B1+1; B1=A1*2; A1=C1+10; D1=A1+B1+C1", 1, 0.001, "S!A1=10; S!B1=20; S!C1=21; S!D1=51", "S!A1=31; S!B1=62; S!C1=63; S!D1=156")]
    // A dependent that sits above the cycle reads the value of the round before.
    [InlineData("S: A1=B2*2; B2=B2+1; C3=A1+B2", 1, 0.001, "S!A1=0; S!B2=1; S!C3=1", "S!A1=2; S!B2=2; S!C3=4")]
    // What the cycle reads is calculated first, wherever it sits.
    [InlineData("S: A1=A1+D1; D1=5+5", 1, 0.001, "S!A1=10; S!D1=10", "S!A1=20; S!D1=10")]
    // The defaults: a hundred rounds, stopping once nothing moved by 0.001.
    [InlineData("S: E4:=6; E5=0.1*(E4+E6); E6=E4+E5", 100, 0.001, "S!E5=1.3332600000000001; S!E6=7.33326", "S!E5=1.333326; S!E6=7.333326")]
    [InlineData("S: A1=A1+1; C1=A1*2", 100, 0.001, "S!A1=100; S!C1=200", "S!A1=200; S!C1=400")]
    [InlineData("S: A1=A1+1; B1=B1+A1", 2, 0.001, "S!A1=2; S!B1=3", "S!A1=4; S!B1=10")]
    // A change equal to the limit is not small enough to stop; one below it is.
    [InlineData("S: A1=A1+1", 7, 1.0, "S!A1=7", "S!A1=14")]
    [InlineData("S: A1=A1+1", 7, 1.5, "S!A1=1", "S!A1=2")]
    // One slow cell keeps every cycle of the workbook going.
    [InlineData("S: A1=A1+1; B1=B1+0.5", 5, 0.6, "S!A1=5; S!B1=2.5", "S!A1=10; S!B1=5")]
    // A zero limit never stops early, so the cycle reaches its fixed point in doubles.
    [InlineData("S: E4:=6; E5=0.1*(E4+E6); E6=E4+E5", 100, 0.0, "S!E5=1.3333333333333333; S!E6=7.333333333333333", "S!E5=1.3333333333333333; S!E6=7.333333333333333")]
    // No rounds allowed: nothing is evaluated at all.
    [InlineData("S: A1=A1+1", 0, 0.001, "S!A1=0", "S!A1=0")]
    public void IterationMatchesExcel(string layout, int maxIterations, double maxChange, string afterFirst, string afterSecond)
    {
        Workbook book = Build(layout);
        book.Iteration.Enabled = true;
        book.Iteration.MaxIterations = maxIterations;
        book.Iteration.MaxChange = maxChange;

        book.Calculate();
        AssertNumbers(book, afterFirst);

        book.Calculate();
        AssertNumbers(book, afterSecond);
    }

    [Fact]
    public void TextIsNotAChange_SoAGrowingStringTakesOneRoundPerPass()
    {
        Workbook book = Build("S: A1=A1&\"x\"");
        book.Iteration.Enabled = true;
        book.Iteration.MaxIterations = 3;

        CalculationSummary first = book.Calculate();
        Assert.Equal("x", book.Sheets["S"]["A1"].GetText());
        Assert.Equal(1, first.Iterations);
        Assert.True(first.IterationConverged);

        book.Calculate();
        Assert.Equal("xx", book.Sheets["S"]["A1"].GetText());
    }

    [Fact]
    public void OnlyANumericResultCountsAsChange()
    {
        // Excel, with a limit of 5 and B1 moving by one a round: text turning into 100 keeps
        // the pass going, 100 turning back into text does not, so each pass is two rounds.
        Workbook book = Build("S: A1=IF(ISNUMBER(A1),\"t\",100); B1=B1+1");
        book.Iteration.Enabled = true;
        book.Iteration.MaxIterations = 6;
        book.Iteration.MaxChange = 5;
        Worksheet sheet = book.Sheets["S"];

        Assert.Equal(2, book.Calculate().Iterations);
        Assert.Equal("t", sheet["A1"].GetText());
        Assert.Equal(2.0, sheet["B1"].GetNumber());

        Assert.Equal(2, book.Calculate().Iterations);
        Assert.Equal("t", sheet["A1"].GetText());
        Assert.Equal(4.0, sheet["B1"].GetNumber());
    }

    [Fact]
    public void ACellTurningIntoAnErrorDoesNotHoldTheOthersBack()
    {
        // Excel: one round on the first pass (0 → #DIV/0!), two on the second (error → 100 → error).
        Workbook book = Build("S: A1=IF(ISERROR(A1),100,1/0); B1=B1+1");
        book.Iteration.Enabled = true;
        book.Iteration.MaxIterations = 6;
        book.Iteration.MaxChange = 5;
        Worksheet sheet = book.Sheets["S"];

        Assert.Equal(1, book.Calculate().Iterations);
        Assert.Equal(ExcelError.DivisionByZero, sheet["A1"].GetError());
        Assert.Equal(1.0, sheet["B1"].GetNumber());

        Assert.Equal(2, book.Calculate().Iterations);
        Assert.Equal(ExcelError.DivisionByZero, sheet["A1"].GetError());
        Assert.Equal(3.0, sheet["B1"].GetNumber());
    }

    [Fact]
    public void AnErrorInsideTheCycleStaysAnError()
    {
        Workbook book = Build("S: A1=IF(A1>=2,1/0,A1+1); B1=A1");
        book.Iteration.Enabled = true;
        book.Iteration.MaxIterations = 4;

        CalculationSummary summary = book.Calculate();

        Assert.Equal(ExcelError.DivisionByZero, book.Sheets["S"]["A1"].GetError());
        Assert.Equal(ExcelError.DivisionByZero, book.Sheets["S"]["B1"].GetError());
        Assert.Equal(2, summary.ErrorCells);
    }

    [Fact]
    public void TheSummaryReportsRoundsAndConvergence()
    {
        Workbook book = Build("S: E4:=6; E5=0.1*(E4+E6); E6=E4+E5; G1=E4*2");
        book.Iteration.Enabled = true;
        var warnings = new List<WorkbookWarning>();

        CalculationSummary summary = book.Calculate(new CalculateOptions { OnWarning = warnings.Add });

        Assert.Equal(5, summary.Iterations);
        Assert.True(summary.IterationConverged);
        Assert.Equal(3, summary.CalculatedCells);
        Assert.Equal(0, summary.SkippedCells);
        Assert.Equal(["S!E5", "S!E6"], summary.CircularCells);
        Assert.Empty(warnings);
        Assert.True(book.IsFullyCalculated);
    }

    [Fact]
    public void RunningOutOfRoundsIsReported()
    {
        Workbook book = Build("S: A1=A1+1");
        book.Iteration.Enabled = true;
        book.Iteration.MaxIterations = 10;
        var warnings = new List<WorkbookWarning>();

        CalculationSummary summary = book.Calculate(new CalculateOptions { OnWarning = warnings.Add });

        Assert.Equal(10, summary.Iterations);
        Assert.False(summary.IterationConverged);
        Assert.Contains(warnings, w => w.Code == "IterationDidNotConverge");
        Assert.DoesNotContain(warnings, w => w.Code == "CircularReference");
    }

    [Fact]
    public void ALazyReadDoesNotMoveTheCycleOn()
    {
        Workbook book = Build("S: A1=A1+1");
        book.Iteration.Enabled = true;
        book.Calculate();

        // Another pass would add another hundred; a read is not a recalculation.
        Assert.Equal(100.0, book.Sheets["S"].Cell("A1").CalculatedValue.GetNumber());
        Assert.Equal(100.0, book.Sheets["S"].Cell("A1").CalculatedValue.GetNumber());
    }

    [Fact]
    public void AWorkbookWithoutCyclesIsUnaffectedByTheSetting()
    {
        Workbook book = Build("S: A1:=2; A2=A1*3; A3=A2+4");
        book.Iteration.Enabled = true;

        CalculationSummary summary = book.Calculate();

        Assert.Equal(10.0, book.Sheets["S"]["A3"].GetNumber());
        Assert.Equal(0, summary.Iterations);
        Assert.True(summary.IterationConverged);
        Assert.False(summary.HasCircularReferences);
        Assert.Equal(0, book.Calculate().CalculatedCells);
    }

    // Iteration off ------------------------------------------------------------------------------

    [Fact]
    public void WithIterationOff_ANewCycleAndItsDependentsShowZero()
    {
        // Excel: G9=G9+1 shows 0, H9=G9+5 shows 0 as well, I9=F9+5 calculates normally.
        Workbook book = Build("S: F9=1+1; G9=G9+1; H9=G9+5; I9=F9+5");
        var warnings = new List<WorkbookWarning>();

        CalculationSummary summary = book.Calculate(new CalculateOptions { OnWarning = warnings.Add });

        Worksheet sheet = book.Sheets["S"];
        Assert.Equal(0.0, sheet["G9"].GetNumber());
        Assert.Equal(0.0, sheet["H9"].GetNumber());
        Assert.Equal(7.0, sheet["I9"].GetNumber());
        Assert.Equal(["S!G9"], summary.CircularCells);
        Assert.Equal(2, summary.SkippedCells);
        Assert.Equal(2, summary.CalculatedCells);
        Assert.Equal(0, summary.Iterations);
        Assert.Single(warnings, w => w.Code == "CircularReference");
        WorkbookWarning dependents = Assert.Single(warnings, w => w.Code == "CircularDependents");
        Assert.Equal(CellRef.Parse("H9"), dependents.Cell);
        Assert.False(book.IsFullyCalculated);
    }

    [Fact]
    public async Task WithIterationOff_ALoadedCycleKeepsItsCachedValues()
    {
        // The file is produced with iteration on, so it carries real cached values; Excel
        // leaves exactly these alone once iteration is switched off, dependents included.
        Workbook source = Build("S: A9=A9*0.5+1; B9=B9+1; C9=A9+B9+D9; D9:=4; E9=C9*2; F9=1+1");
        source.Iteration.Enabled = true;
        source.Iteration.MaxIterations = 3;
        source.Calculate();
        double a9 = source.Sheets["S"]["A9"].GetNumber();
        double c9 = source.Sheets["S"]["C9"].GetNumber();
        double e9 = source.Sheets["S"]["E9"].GetNumber();

        Workbook book = await RoundTripAsync(source);
        book.Iteration.Enabled = false;
        Worksheet sheet = book.Sheets["S"];

        CalculationSummary summary = book.Calculate(new CalculateOptions { Force = true });

        Assert.Equal(a9, sheet["A9"].GetNumber());
        Assert.Equal(3.0, sheet["B9"].GetNumber());
        Assert.Equal(c9, sheet["C9"].GetNumber());
        Assert.Equal(e9, sheet["E9"].GetNumber());
        Assert.Equal(4, summary.SkippedCells);

        // An input of a stalled formula changes nothing either: the formula is not calculated.
        sheet["D9"] = 10;
        book.Calculate();
        Assert.Equal(c9, sheet["C9"].GetNumber());
    }

    [Fact]
    public void WithIterationOff_BreakingTheCycleCalculatesWhatItStalled()
    {
        Workbook book = Build("S: A9=A9*A9; C9=A9+D9; D9:=4; E9=C9*2");
        Worksheet sheet = book.Sheets["S"];
        book.Calculate();
        Assert.Equal(0.0, sheet["E9"].GetNumber());

        sheet["A9"] = 2;
        CalculationSummary summary = book.Calculate();

        Assert.Equal(6.0, sheet["C9"].GetNumber());
        Assert.Equal(12.0, sheet["E9"].GetNumber());
        Assert.False(summary.HasCircularReferences);
        Assert.Equal(0, summary.SkippedCells);
        Assert.True(book.IsFullyCalculated);
    }

    [Fact]
    public void EveryCellOfATangledComponentIsCircular()
    {
        // A and B form one loop, C closes a second loop through both. A traversal that only
        // marks the path it is on when it meets a visited cell would miss C.
        Workbook book = Build("S: A1=B1+C1; B1=A1+1; C1=B1+1");

        CalculationSummary summary = book.Calculate();

        Assert.Equal(["S!A1", "S!B1", "S!C1"], summary.CircularCells);
    }

    [Fact]
    public void SwitchingIterationOnStartsFromTheHeldValues()
    {
        Workbook book = Build("S: A1=A1+1");
        book.Calculate();
        Assert.Equal(0.0, book.Sheets["S"]["A1"].GetNumber());

        book.Iteration.Enabled = true;
        book.Iteration.MaxIterations = 4;
        book.Calculate();

        Assert.Equal(4.0, book.Sheets["S"]["A1"].GetNumber());
    }

    // The setting in the file --------------------------------------------------------------------

    [Fact]
    public async Task TheSettingRoundTripsThroughTheFile()
    {
        Workbook source = Build("S: A1=A1+1");
        source.Iteration.Enabled = true;
        source.Iteration.MaxIterations = 25;
        source.Iteration.MaxChange = 0.5;

        Workbook book = await RoundTripAsync(source);

        Assert.True(book.Iteration.Enabled);
        Assert.Equal(25, book.Iteration.MaxIterations);
        Assert.Equal(0.5, book.Iteration.MaxChange);
    }

    [Fact]
    public async Task TheDefaultsAreNotWritten_AndReadBackAsDefaults()
    {
        Workbook book = await RoundTripAsync(Build("S: A1=1+1"));

        Assert.False(book.Iteration.Enabled);
        Assert.Equal(IterationSettings.DefaultMaxIterations, book.Iteration.MaxIterations);
        Assert.Equal(IterationSettings.DefaultMaxChange, book.Iteration.MaxChange);
    }

    [Fact]
    public async Task SwitchingIterationOffRemovesItFromTheFile()
    {
        Workbook source = Build("S: A1=A1+1");
        source.Iteration.Enabled = true;
        Workbook loaded = await RoundTripAsync(source);

        loaded.Iteration.Enabled = false;
        Workbook again = await RoundTripAsync(loaded);

        Assert.False(again.Iteration.Enabled);
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(IterationSettings.MaxIterationsLimit + 1)]
    public void ARoundCountOutsideExcelsRangeIsRejected(int value)
    {
        var settings = new IterationSettings();

        Assert.Throws<ArgumentOutOfRangeException>(() => settings.MaxIterations = value);
    }

    [Theory]
    [InlineData(-0.1)]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    public void AMeaninglessChangeLimitIsRejected(double value)
    {
        var settings = new IterationSettings();

        Assert.Throws<ArgumentOutOfRangeException>(() => settings.MaxChange = value);
    }

    [Fact]
    public void ChangingTheSettingMarksTheWorkbookAsNotCalculated()
    {
        Workbook book = Build("S: A1=1+1");
        book.Calculate();
        Assert.True(book.IsFullyCalculated);

        book.Iteration.Enabled = true;

        Assert.False(book.IsFullyCalculated);
    }

    // Helpers ------------------------------------------------------------------------------------

    /// <summary>
    /// Builds a workbook from "Sheet: A1=formula; B1:=number | Other: ..." — sheets in tab
    /// order, cells in the order given, which the engine must not depend on.
    /// </summary>
    private static Workbook Build(string layout)
    {
        var book = Workbook.Create();
        var pending = new List<(Worksheet Sheet, string Cell, string Content, bool Value)>();
        foreach (string sheetSpec in layout.Split('|', StringSplitOptions.TrimEntries))
        {
            int colon = sheetSpec.IndexOf(':', StringComparison.Ordinal);
            Worksheet sheet = book.Sheets.Add(sheetSpec[..colon].Trim());
            foreach (string cellSpec in sheetSpec[(colon + 1)..].Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
            {
                int assign = cellSpec.IndexOf('=', StringComparison.Ordinal);
                bool isValue = assign > 0 && cellSpec[assign - 1] == ':';
                string cell = cellSpec[..(isValue ? assign - 1 : assign)];
                pending.Add((sheet, cell, cellSpec[(assign + 1)..], isValue));
            }
        }

        // Formulas go in once every sheet exists, so a reference to a later sheet binds.
        foreach ((Worksheet sheet, string cell, string content, bool isValue) in pending)
        {
            if (isValue)
                sheet[cell] = double.Parse(content, System.Globalization.CultureInfo.InvariantCulture);
            else
                sheet.Cell(cell).SetFormula(content);
        }

        return book;
    }

    private static void AssertNumbers(Workbook book, string expected)
    {
        foreach (string item in expected.Split(';', StringSplitOptions.TrimEntries))
        {
            string[] parts = item.Split('=');
            string[] address = parts[0].Split('!');
            double value = double.Parse(parts[1], System.Globalization.CultureInfo.InvariantCulture);
            Assert.Equal(value, book.Sheets[address[0]][address[1]].GetNumber());
        }
    }

    private static async Task<Workbook> RoundTripAsync(Workbook book)
    {
        using var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;
        return await Workbook.LoadAsync(stream, cancellationToken: TestContext.Current.CancellationToken);
    }
}
