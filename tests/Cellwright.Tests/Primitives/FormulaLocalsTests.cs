using Cellwright.Tests.Shared;
using Xunit;

namespace Cellwright.Tests.Primitives;

/// <summary>
/// The names <c>LET</c> and <c>LAMBDA</c> introduce and the spill suffix of <c>A1#</c>, between
/// the way a person types them and the way a file has to spell them. Excel refuses to open a
/// workbook that gets this wrong, so the expectations are Excel's own files, not our reading of
/// the specification.
/// </summary>
public sealed class FormulaLocalsTests
{
    [Fact]
    public void TheFileSpellsEveryFormulaAsExcelDoes()
    {
        IReadOnlyList<FormulaSpellingSurvey.Answer> answers = FormulaSpellingSurvey.Read();
        Assert.True(answers.Count > 505, $"Only {answers.Count} answers were read; the survey file looks wrong.");

        AssertAll(answers, static answer => (Unquoted(answer.File), FutureFunctions.QualifyAll(answer.Formula, IsNameOfTheSurvey)));
    }

    /// <summary>
    /// The spill suffix is read back only behind one cell. Behind anything else — a variable, a
    /// range, a call — the file's own spelling stays, because it is the one the engine knows.
    /// </summary>
    [Fact]
    public void TheModelHoldsWhatExcelShowsInTheFormulaBar()
    {
        IReadOnlyList<FormulaSpellingSurvey.Answer> answers =
            [.. FormulaSpellingSurvey.Read().Where(static answer => !SpillsSomethingOtherThanACell(answer.File))];
        Assert.True(answers.Count > 490, $"Only {answers.Count} answers are left to compare.");

        AssertAll(answers, static answer => (answer.Formula, FutureFunctions.UnqualifyAll(Unquoted(answer.File), IsNameOfTheSurvey)));
    }

    /// <summary>Whether a word is a name or a table of the workbook: any other can be a function passed on.</summary>
    private static bool IsNameOfTheSurvey(string word) => word is "Rate" or "Sales";

    [Fact]
    public void ReadingAndWritingLeadsBackToTheSameFile()
    {
        IReadOnlyList<FormulaSpellingSurvey.Answer> answers = FormulaSpellingSurvey.Read();

        AssertAll(answers, static answer => (answer.File, FutureFunctions.QualifyAll(FutureFunctions.UnqualifyAll(answer.File))));
        AssertAll(answers, static answer => (answer.File, FutureFunctions.QualifyAll(answer.File)));
        AssertAll(answers, static answer => (answer.Formula, FutureFunctions.UnqualifyAll(answer.Formula)));
    }

    /// <summary>
    /// This Excel does not have <c>LAMBDA</c>, so these follow the grammar of MS-XLSX 2.2.2 and
    /// the text Excel for the web stores.
    /// </summary>
    [Theory]
    [InlineData("LAMBDA(x,x+1)(5)", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(5)")]
    [InlineData("LAMBDA(x, rate, x*(1+rate))", "_xlfn.LAMBDA(_xlpm.x, _xlpm.rate, _xlpm.x*(1+_xlpm.rate))")]
    [InlineData("LAMBDA(1)", "_xlfn.LAMBDA(1)")]
    [InlineData("LAMBDA(x,y)", "_xlfn.LAMBDA(_xlpm.x,y)")]
    [InlineData("LAMBDA(x,y,z)", "_xlfn.LAMBDA(_xlpm.x,_xlpm.y,z)")]
    [InlineData("MAP(A1:A3,LAMBDA(v,v*2))", "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))")]
    [InlineData("MAKEARRAY(2,3,LAMBDA(r,c,r*c))", "_xlfn.MAKEARRAY(2,3,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.r*_xlpm.c))")]
    [InlineData(
        "LET(rate,0.2,fn,LAMBDA(v,v*rate),fn(7)+v)",
        "_xlfn.LET(_xlpm.rate,0.2,_xlpm.fn,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*_xlpm.rate),_xlpm.fn(7)+v)")]
    [InlineData(
        "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(1)",
        "_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(1)")]
    [InlineData("LAMBDA([y],Sales[y]+y)", "_xlfn.LAMBDA(_xlop.y,Sales[y]+_xlpm.y)")]
    public void LambdaParametersAreSpelledLikeLetNames(string typed, string file)
    {
        Assert.Equal(file, FutureFunctions.QualifyAll(typed));
        Assert.Equal(typed, FutureFunctions.UnqualifyAll(file));
    }

    /// <summary>
    /// Excel will not let anyone type a name that reads as a cell, but it opens and calculates a
    /// file that has one. Leaving the name bare would cost the whole workbook instead.
    /// </summary>
    [Theory]
    [InlineData("LET(x1,5,x1+1)", "_xlfn.LET(_xlpm.x1,5,_xlpm.x1+1)")]
    [InlineData("LET(q1,A1,q2,A2,q1+q2)", "_xlfn.LET(_xlpm.q1,A1,_xlpm.q2,A2,_xlpm.q1+_xlpm.q2)")]
    [InlineData("LET(my.name,1,my.name+1)", "_xlfn.LET(_xlpm.my.name,1,_xlpm.my.name+1)")]
    public void NamesExcelWouldNotLetYouTypeStillOpen(string typed, string file)
    {
        Assert.Equal(file, FutureFunctions.QualifyAll(typed));
        Assert.Equal(typed, FutureFunctions.UnqualifyAll(file));
    }

    /// <summary>
    /// <c>A:$A</c> is a column whatever <c>a</c> stands for: Excel refuses a file that says
    /// <c>_xlpm.a:$A</c> and reads <c>A:$A</c> as the column.
    /// </summary>
    [Theory]
    [InlineData("LET(a,1,SUM(A:$A)+a)", "_xlfn.LET(_xlpm.a,1,SUM(A:$A)+_xlpm.a)")]
    [InlineData("LET(x,L1,SUM(x:$M$5))", "_xlfn.LET(_xlpm.x,L1,SUM(_xlpm.x:$M$5))")]
    public void ADollarSignSaysReference(string typed, string file)
    {
        Assert.Equal(file, FutureFunctions.QualifyAll(typed));
        Assert.Equal(typed, FutureFunctions.UnqualifyAll(file));
    }

    /// <summary>A macro command cannot be called from a cell, so its name is free for a variable.</summary>
    [Theory]
    [InlineData("step")]
    [InlineData("input")]
    [InlineData("result")]
    public void AVariableNamedLikeAMacroCommandCanBeCalled(string name) =>
        Assert.Equal(
            $"_xlfn.LET(_xlpm.{name},_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.{name}(2))",
            FutureFunctions.QualifyAll($"LET({name},LAMBDA(x,x+1),{name}(2))"));

    /// <summary>
    /// A file can say things nobody can type: a variable beside the column of the same letters,
    /// or a call of a variable whose name has since become a function. Without the prefix these
    /// would mean something else, so the model keeps it.
    /// </summary>
    [Theory]
    [InlineData("_xlfn.LET(_xlpm.a,1,SUM(A:A)+_xlpm.a)", "LET(_xlpm.a,1,SUM(A:A)+_xlpm.a)")]
    [InlineData("_xlfn.LET(_xlpm.a,A1,_xlpm.b,A3,SUM(a:b))", "LET(_xlpm.a,A1,_xlpm.b,A3,SUM(a:b))")]
    [InlineData("_xlfn.LET(_xlpm.a1,5,_xlpm.a1+A1)", "LET(_xlpm.a1,5,_xlpm.a1+A1)")]
    [InlineData("_xlfn.LET(_xlpm.take,5,_xlpm.take(1))", "LET(_xlpm.take,5,_xlpm.take(1))")]
    [InlineData("_xlfn.LET(_xlpm.x,1,x+1)", "LET(_xlpm.x,1,x+1)")]
    [InlineData("SUM(A5:_xlfn.ANCHORARRAY(A1))", "SUM(A5:_xlfn.ANCHORARRAY(A1))")]
    public void APrefixThatCarriesMeaningIsKept(string file, string model)
    {
        Assert.Equal(model, FutureFunctions.UnqualifyAll(file));
        Assert.Equal(file, FutureFunctions.QualifyAll(model));
    }

    /// <summary>Case does not matter to Excel, in the prefixes or in the names.</summary>
    [Fact]
    public void PrefixesAreRecognisedInAnyCase() =>
        Assert.Equal("LET(Rate,1,RATE+1)", FutureFunctions.UnqualifyAll("_XLFN.LET(_XLPM.Rate,1,_xlpm.RATE+1)"));

    /// <summary>
    /// Deleting the anchor's row leaves <c>#REF!#</c> behind, which Excel shows in the formula
    /// bar and refuses in a file.
    /// </summary>
    [Fact]
    public void ASpillReferenceToADeletedCellIsSpelledToo()
    {
        Assert.Equal("SUM(_xlfn.ANCHORARRAY(#REF!))", FutureFunctions.QualifyAll("SUM(#REF!#)"));
        Assert.Equal("SUM(#REF!#)", FutureFunctions.UnqualifyAll("SUM(_xlfn.ANCHORARRAY(#REF!))"));
    }

    /// <summary>A number sign is an operator only right behind an operand.</summary>
    [Theory]
    [InlineData("IF(A1>0,#N/A,#REF!)")]
    [InlineData("TEXT(A1,\"#,##0\")")]
    [InlineData("SUM(Sales[#Data])+SUM(Sales['#id])")]
    [InlineData("A1 #REF!")]
    [InlineData("Other!#REF!+1")]
    [InlineData("_xlpm.x+1")]
    [InlineData("OUTLET(x,1,x)")]
    [InlineData("\"LET(x,1,x)\"")]
    public void WhatNeedsNoRespellingIsTheSameString(string formula)
    {
        Assert.Same(formula, FutureFunctions.QualifyAll(formula));
        Assert.Same(formula, FutureFunctions.UnqualifyAll(formula));
    }

    /// <summary>
    /// Formula text is whatever somebody assigned to a cell. A cut-off one has to come out as
    /// something, not as an exception in the middle of a save.
    /// </summary>
    [Fact]
    public void UnfinishedFormulasDoNotThrow()
    {
        foreach (FormulaSpellingSurvey.Answer answer in FormulaSpellingSurvey.Read())
        {
            for (int length = 1; length < answer.File.Length; length++)
            {
                _ = FutureFunctions.UnqualifyAll(answer.File[..length]);
                _ = FutureFunctions.QualifyAll(answer.File[length..]);
                if (length < answer.Formula.Length)
                    _ = FutureFunctions.QualifyAll(answer.Formula[..length]);
            }
        }
    }

    /// <summary>
    /// Behind a colon Excel quotes even a plain sheet name, <c>_xlpm.x:'Other'!A1</c>. It opens
    /// and calculates the file either way, so the quotes are not part of the comparison.
    /// </summary>
    private static string Unquoted(string file) => file.Replace("'Other'!", "Other!", StringComparison.Ordinal);

    private static bool SpillsSomethingOtherThanACell(string file)
    {
        const string Call = "ANCHORARRAY(";
        for (int at = file.IndexOf(Call, StringComparison.Ordinal); at >= 0; at = file.IndexOf(Call, at + 1, StringComparison.Ordinal))
        {
            ReadOnlySpan<char> argument = file.AsSpan(at + Call.Length);
            argument = argument[..argument.IndexOf(')')];
            int bang = argument.LastIndexOf('!');
            if (!CellRef.TryParse(argument[(bang + 1)..].ToString().Replace("$", ""), null, out _))
                return true;
        }

        return false;
    }

    private static void AssertAll(
        IEnumerable<FormulaSpellingSurvey.Answer> answers,
        Func<FormulaSpellingSurvey.Answer, (string Expected, string? Actual)> compare)
    {
        var failures = new List<string>();
        int count = 0;
        foreach (FormulaSpellingSurvey.Answer answer in answers)
        {
            count++;
            (string expected, string? actual) = compare(answer);
            if (expected != actual)
                failures.Add($"{answer.Formula}\n    expected {expected}\n    got      {actual}");
        }

        Assert.True(failures.Count == 0, $"{failures.Count} of {count} differ:\n{string.Join("\n", failures.Take(25))}");
    }
}
