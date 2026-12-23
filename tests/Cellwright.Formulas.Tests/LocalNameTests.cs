using System.Globalization;
using System.IO.Compression;
using System.Text;
using Cellwright.Formulas.Functions;
using Cellwright.Tests.Shared;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// What a word means inside <c>LET</c> and <c>LAMBDA</c>: a variable, a column, a function or a
/// sheet. The core spells the variables for the file by the same rules, so an engine that read a
/// formula differently would calculate something else than Excel does from that very file.
/// </summary>
public sealed class LocalNameTests
{
    /// <summary>
    /// Every formula of the survey in one workbook: as it was typed, and again after a save and a
    /// load, when the text has been through the file's spelling and back.
    /// </summary>
    /// <remarks>
    /// A file also says which formulas are dynamic arrays, so a formula that is nothing but a
    /// reference can answer as Excel does once it has been loaded.
    /// </remarks>
    [Fact]
    public async Task FormulasCalculateToWhatExcelCalculatedBeforeAndAfterSaving()
    {
        FormulaSpellingSurvey.Answer[] answers = [.. FormulaSpellingSurvey.Read().Where(static answer => answer.Value is not null)];
        Assert.True(answers.Count(static answer => answer.Cellwright is null) > 150, "The survey file looks wrong.");

        Workbook book = FormulaSpellingSurvey.CreateWorkbook();
        for (int i = 0; i < answers.Length; i++)
            book.Sheets["S"].Cell(CellOf(i)).SetFormula(answers[i].Formula);
        book.Calculate();
        AssertAnswers(answers, book, static (answer, actual) => Matches(answer.Cellwright ?? answer.Value!, actual));

        Workbook loaded = await SaveAndLoadAsync(book);
        loaded.Calculate(new CalculateOptions { Force = true });
        AssertAnswers(answers, loaded, IsExcelsAnswerOrOurs);
    }

    /// <summary>
    /// The text Excel stored, read the way a file is read. It may say more than what was typed —
    /// behind a colon Excel quotes a sheet name — so here agreeing with Excel is always right.
    /// </summary>
    [Fact]
    public void FormulasFromExcelFilesCalculateToWhatExcelCalculated()
    {
        Workbook book = FormulaSpellingSurvey.CreateWorkbook();
        FormulaSpellingSurvey.Answer[] answers =
            [.. FormulaSpellingSurvey.Read().Where(static answer => answer.Value is not null && FutureFunctions.UnqualifyAll(answer.File) != answer.Formula)];
        Assert.NotEmpty(answers);

        for (int i = 0; i < answers.Length; i++)
            book.Sheets["S"].Cell(CellOf(i)).SetFormula(FutureFunctions.UnqualifyAll(answers[i].File));
        book.Calculate();

        AssertAnswers(answers, book, IsExcelsAnswerOrOurs);
    }

    /// <summary>
    /// Text only a file can hold. Where a name was introduced with its prefix, the bare word is
    /// something else. Excel opened a file with each of these and showed the same values.
    /// </summary>
    [Theory]
    [InlineData("LET(_xlpm.a,1,SUM(A:A)+_xlpm.a)", 16.0)]
    [InlineData("LET(_xlpm.a,1,SUM(A:$A)+_xlpm.a)", 16.0)]
    [InlineData("LET(_xlpm.a1,5,_xlpm.a1+A1)", 6.0)]
    [InlineData("LET(_xlpm.x1,5,_xlpm.x1+1)", 6.0)]
    [InlineData("SUM(LET(_xlpm.x,Other!C1,_xlpm.x:Other!C4))", 10.0)]
    public void AWordWithoutThePrefixIsNotTheVariable(string formula, double expected) =>
        Assert.Equal(expected, Evaluate(formula).GetNumber());

    [Fact]
    public void ABareWordBesideAPrefixedNameIsAnOrdinaryName()
    {
        Assert.Equal(ExcelError.Name, Evaluate("LET(_xlpm.x,1,x+1)").GetError());
        Assert.Equal(1.2, Evaluate("LET(_xlpm.rate,1,_xlpm.rate+Rate)").GetNumber());
    }

    /// <summary>
    /// Excel does not let anyone type these names, but it calculates a file that has them, and
    /// that is what the core writes.
    /// </summary>
    [Theory]
    [InlineData("LET(x1,5,x1+1)", 6.0)]
    [InlineData("LET(q1,A2,q2,A3,q1*q2)", 6.0)]
    [InlineData("LET(x1,5,LET(x2,x1+1,x1*x2))", 30.0)]
    [InlineData("LAMBDA(a1,a2,a1-a2)(5,3)", 2.0)]
    public void ANameMayReadAsACell(string formula, double expected) =>
        Assert.Equal(expected, Evaluate(formula).GetNumber());

    /// <summary>
    /// This Excel does not have <c>LAMBDA</c>; the parameters follow its documentation and the
    /// rules <c>LET</c> was seen to follow.
    /// </summary>
    [Theory]
    [InlineData("LAMBDA(a,b,SUM(a:b))(A1,A3)", 6.0)]
    [InlineData("LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5)", 5.0)]
    [InlineData("LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5,2)", 7.0)]
    [InlineData("LAMBDA(_xlpm.x,_xlop.y,IF(ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(5)", 5.0)]
    [InlineData("LET(step,LAMBDA(x,x+1),step(2))", 3.0)]
    [InlineData("LET(sum,LAMBDA(x,x+1),SUM(A1:A3)+_xlpm.sum(1))", 8.0)]
    [InlineData("SUM(MAP(A1:A3,LAMBDA(c,c*2)))", 12.0)]
    public void LambdaParametersFollowTheSameRules(string formula, double expected) =>
        Assert.Equal(expected, Evaluate(formula).GetNumber());

    [Theory]
    [InlineData("LET(A1)")]
    [InlineData("LET(x)")]
    [InlineData("LET(x,1)")]
    [InlineData("LET(1,2,3)")]
    [InlineData("LET(A1:A3,2,3)")]
    [InlineData("LET([y],1,y)")]
    [InlineData("LAMBDA([],1)")]
    public void WhatCannotIntroduceANameIsRefused(string formula) =>
        Assert.Throws<FormulaParseException>(() => Evaluate(formula));

    /// <summary>What remains of <c>SUM(A1#)</c> once the anchor's row is deleted.</summary>
    [Fact]
    public void ASpillReferenceToADeletedCellIsARefError() =>
        Assert.Equal(ExcelError.Reference, Evaluate("SUM(#REF!#)").GetError());

    /// <summary>
    /// Filling a column down shares one formula, which is put together again for each cell from
    /// the compiled program. A prefix that told a variable from a column has to come through.
    /// </summary>
    [Fact]
    public async Task ASharedFormulaKeepsVariablesApartFromColumns()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        for (int row = 1; row <= 3; row++)
            sheet[$"A{row}"] = row;

        using MemoryStream package = await SaveAsync(book);
        await AddSharedColumnsAsync(
            package,
            "_xlfn.LET(_xlpm.a,A1,SUM(A:A)*_xlpm.a)",
            "_xlfn.LET(_xlpm.a,A1,_xlpm.b,$A$3,SUM(_xlpm.a:_xlpm.b))",
            "_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.y))(A1)");

        Workbook loaded = await Workbook.LoadAsync(package, cancellationToken: TestContext.Current.CancellationToken);
        loaded.Calculate(new CalculateOptions { Force = true });
        Worksheet shared = loaded.Sheets["S"];

        Assert.Equal("LET(_xlpm.a,A2,SUM(A:A)*_xlpm.a)", shared.Cell("C2").Formula);
        Assert.Equal("LET(a,A3,b,$A$3,SUM(a:b))", shared.Cell("D3").Formula);
        Assert.Equal("LAMBDA(x,[y],IF(ISOMITTED(y),x,y))(A2)", shared.Cell("E2").Formula);
        Assert.Equal([6.0, 12.0, 18.0], Column(shared, "C"));
        Assert.Equal([6.0, 5.0, 3.0], Column(shared, "D"));
        Assert.Equal([1.0, 2.0, 3.0], Column(shared, "E"));
    }

    /// <summary>
    /// In front of a bracket a worksheet function wins over a variable, and the core decides that
    /// by its own list. A function the engine has and the list lacks would be spelled as a
    /// variable in the file.
    /// </summary>
    [Fact]
    public void EveryFunctionOfTheEngineIsAWorksheetFunctionToTheCore()
    {
        // _FV is what a file writes for A1.Field; nobody can call it by that name.
        string[] missing = [.. FunctionRegistry.Names.Where(static name => name != "_FV" && !WorksheetFunctions.Contains(name))];
        Assert.True(missing.Length == 0, string.Join(", ", missing));
    }

    private static CellValue Evaluate(string formula)
    {
        Workbook book = FormulaSpellingSurvey.CreateWorkbook();
        book.Calculate();
        return book.Evaluate(formula);
    }

    /// <summary>Where Excel was given its formulas, ten rows apart so that arrays have room.</summary>
    private static string CellOf(int index) => $"T{1 + (10 * index)}";

    private static void AssertAnswers(
        FormulaSpellingSurvey.Answer[] answers, Workbook book, Func<FormulaSpellingSurvey.Answer, CellValue, bool> agrees)
    {
        var failures = new List<string>();
        for (int i = 0; i < answers.Length; i++)
        {
            CellValue actual = book.Sheets["S"][CellOf(i)];
            if (!agrees(answers[i], actual))
                failures.Add($"{answers[i].Formula}: got '{actual}', Excel '{answers[i].Value}', known here '{answers[i].Cellwright}'");
        }

        Assert.True(failures.Count == 0, $"{failures.Count} of {answers.Length} formulas differ:\n{string.Join("\n", failures)}");
    }

    private static bool IsExcelsAnswerOrOurs(FormulaSpellingSurvey.Answer answer, CellValue actual) =>
        Matches(answer.Value!, actual) || (answer.Cellwright is { } own && Matches(own, actual));

    /// <summary>Compares with the text of a value element, where a file keeps 1 for true and a serial number for a date.</summary>
    private static bool Matches(string expected, CellValue actual) => actual.Kind switch
    {
        CellValueKind.Text or CellValueKind.Error or CellValueKind.Blank => actual.ToString() == expected,
        CellValueKind.Boolean => expected == (actual.GetBoolean() ? "1" : "0"),
        _ => double.TryParse(expected, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) && number == actual.ToSerialNumber(),
    };

    private static double[] Column(Worksheet sheet, string column) =>
        [.. Enumerable.Range(1, 3).Select(row => sheet[$"{column}{row}"].GetNumber())];

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        stream.Position = 0;
        return stream;
    }

    private static async Task<Workbook> SaveAndLoadAsync(Workbook book)
    {
        using MemoryStream stream = await SaveAsync(book);
        return await Workbook.LoadAsync(stream, cancellationToken: TestContext.Current.CancellationToken);
    }

    /// <summary>Puts formulas into columns C, D, … of rows 1 to 3 as shared groups, which the library reads but never writes.</summary>
    private static async Task AddSharedColumnsAsync(MemoryStream package, params string[] formulas)
    {
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            ZipArchiveEntry entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                xml = await reader.ReadToEndAsync(TestContext.Current.CancellationToken);

            for (int row = 1; row <= 3; row++)
            {
                var cells = new StringBuilder();
                for (int i = 0; i < formulas.Length; i++)
                {
                    char column = (char)('C' + i);
                    cells.Append(row == 1
                        ? $"<c r=\"{column}1\"><f t=\"shared\" ref=\"{column}1:{column}3\" si=\"{i}\">{formulas[i]}</f><v>0</v></c>"
                        : $"<c r=\"{column}{row}\"><f t=\"shared\" si=\"{i}\"/><v>0</v></c>");
                }

                int end = xml.IndexOf("</row>", xml.IndexOf($"<row r=\"{row}\"", StringComparison.Ordinal), StringComparison.Ordinal);
                xml = xml.Insert(end, cells.ToString());
            }

            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open(), new UTF8Encoding(false));
            await writer.WriteAsync(xml);
        }

        package.Position = 0;
    }
}
