using System.Text.Json;
using Cellwright.Formulas.Functions;
using Cellwright.Formulas.Parsing;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// Where a formula from before dynamic arrays took one value of a range or an array. Excel shows
/// these places: opened today, such a formula has an <c>@</c> in each of them. The files beside
/// this one hold what it showed for every argument of every function in fifteen settings, and for
/// each formula of the <see cref="ArraySurvey"/>.
/// </summary>
public sealed class FormulaReadingTests
{
    /// <summary>What stands in an argument, and what stands around the call.</summary>
    private static readonly (string Inside, string Around)[] Settings =
    [
        ("array", ""), ("range", ""), ("array", "SUM"), ("range", "SUM"), ("array", "SUMPRODUCT"), ("range", "SUMPRODUCT"),
        ("operator", ""), ("operator", "SUMPRODUCT"), ("call", ""), ("call", "SUMPRODUCT"), ("if", ""), ("if", "SUMPRODUCT"),
        ("offset", ""), ("offset", "SUM"), ("row", ""),
    ];

    [Fact]
    public void EveryArgumentTakesOneValueWhereExcelPutsAnAt()
    {
        var failures = new List<string>();
        int count = 0;
        foreach (JsonElement line in ArraySurvey.Lines("excel-array-arguments.jsonl"))
        {
            string function = line.GetProperty("function").GetString()!;
            string[] arguments = [.. line.GetProperty("arguments").EnumerateArray().Select(static value => value.GetString()!)];
            int at = line.GetProperty("at").GetInt32() - 1;
            string[] marks = line.GetProperty("marks").GetString()!.Split(' ');
            Assert.Equal(Settings.Length, marks.Length);
            for (int i = 0; i < Settings.Length; i++)
            {
                // Refused by Excel, or it turned the formula into another one, or it was not asked.
                if (marks[i] is "!" or "?" or ".")
                    continue;

                count++;
                string plain = Write(function, arguments, at, Settings[i], "");
                string shown = Write(function, arguments, at, Settings[i], marks[i]);
                if (Compare(plain, shown) is { } difference)
                    failures.Add(difference);
            }
        }

        Assert.True(count > 15_000, $"Only {count} settings were read; the survey file looks wrong.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {count} differ:\n{string.Join("\n", failures.Take(25))}");
    }

    [Fact]
    public void EveryFormulaTakesOneValueWhereExcelPutsAnAt()
    {
        // What a name or a column of a table comes to is only known when the formula is calculated,
        // and then the engine goes by what it finds. How it reads these without that is no difference.
        string[] unknown =
        [
            "LET(x,A1:A3,IF({1,0},x,5))", "XLOOKUP(2,A1:A5,Nums)", "XLOOKUP(2,Nums,A1:A5)", "XLOOKUP(2,Nums,C1:C5)",
            "XLOOKUP(2,A1:A5,C1:C1)", "XLOOKUP(2,S:Q!B1:B2,S:Q!B1:B2)", "VLOOKUP(2,A1:C5,(A1,A2),0)",
        ];

        var failures = new List<string>();
        int count = 0;
        foreach (JsonElement line in ArraySurvey.Lines("excel-array-formulas.jsonl"))
        {
            string formula = line.GetProperty("formula").GetString()!;
            if (!line.TryGetProperty("before", out _) || formula.Contains("Sales[", StringComparison.Ordinal) || unknown.Contains(formula))
                continue;

            count++;
            string shown = line.TryGetProperty("shown", out JsonElement marked) ? marked.GetString()! : formula;
            if (Compare(formula, shown) is { } difference)
                failures.Add(difference);
        }

        Assert.True(count > 6000, $"Only {count} formulas were read; the survey file looks wrong.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {count} differ:\n{string.Join("\n", failures.Take(25))}");
    }

    /// <summary>
    /// A function that is handed values instead of references must be described that way: a range
    /// that reaches it as an array has lost where it lies.
    /// </summary>
    [Fact]
    public void FunctionsThatTakeReferencesAreHandedThem()
    {
        var failures = new List<string>();
        foreach (string name in FunctionRegistry.Names)
        {
            FunctionDefinition function = FunctionRegistry.Resolve(name)!;
            for (int count = Math.Max(1, function.MinArgs); count <= Math.Min(function.MaxArgs, 8); count++)
            {
                for (int i = 0; i < count; i++)
                {
                    if (function.Signature.KindAt(i, count) == ParameterKind.Reference && !function.WantsRawReferences)
                        failures.Add($"{name}, argument {i + 1} of {count}");
                }
            }
        }

        Assert.True(failures.Count == 0, string.Join("\n", failures));
    }

    /// <summary>Writes a call the way it was asked, with an <c>@</c> where the letters say Excel put one.</summary>
    private static string Write(string function, string[] arguments, int at, (string Inside, string Around) setting, string marks)
    {
        string Mark(char letter) => marks.Contains(letter) ? "@" : "";

        // Where the argument is a range anyway, that range was asked, and else one of another sheet.
        string argument = arguments[at];
        bool isRange = argument.Contains(':') && argument[0] != '"';
        string range = isRange ? argument : "P!A2:A3";
        string inside = Mark('a') + setting.Inside switch
        {
            "array" => isRange ? "{1;2}" : "{1;1}",
            "range" => range,
            "operator" => Mark('i') + range + "&\"\"",
            "call" => "ABS(" + Mark('i') + range + ")",
            "if" => "IF(" + Mark('i') + range + ",1,2)",
            "offset" => "OFFSET(A1," + Mark('i') + "{0;1},0)",
            _ => "ROW(" + Mark('i') + "A1:A2)",
        };

        string call = $"{Mark('f')}{function}({string.Join(",", arguments.Select((text, i) => i == at ? inside : text))})";
        return setting.Around.Length == 0 ? call : $"{setting.Around}({call})";
    }

    private static string? Compare(string plain, string shown)
    {
        FormulaProgram program = FormulaParser.Parse(plain);
        List<int> ours = FormulaReadings.MarksOf(program, WhatNamesAre);
        List<int> excel = MarksIn(program, FormulaParser.Parse(shown));
        return ours.Order().SequenceEqual(excel.Order())
            ? null
            : $"{plain}: Excel shows {shown}, the engine takes one value after {string.Join(", ", ours.Select(at => program.Instructions[at].Code))}";
    }

    /// <summary>
    /// The instructions of a formula behind which the marked spelling of it has an <c>@</c>, which
    /// is a call of SINGLE to the parser.
    /// </summary>
    private static List<int> MarksIn(FormulaProgram plain, FormulaProgram marked)
    {
        var marks = new List<int>();
        int at = 0;
        foreach (Instruction instruction in marked.Instructions)
        {
            if (IsSingle(marked, instruction) && !(at < plain.Instructions.Length && IsSingle(plain, plain.Instructions[at])))
                marks.Add(at - 1);
            else
                at++;
        }

        Assert.Equal(plain.Instructions.Length, at);
        return marks;
    }

    private static bool IsSingle(FormulaProgram program, Instruction instruction) =>
        instruction.Code == OpCode.Call && program.FunctionNames[instruction.Operand] == "SINGLE";

    private static Extent WhatNamesAre(string name) => name switch
    {
        "Nums" => Extent.Range,
        "Arr" or "Calc" => Extent.Array,
        "One" => Extent.One,
        _ => Extent.Unknown,
    };
}
