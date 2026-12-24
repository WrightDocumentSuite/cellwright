using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>
/// Resolves defined names to values. A name refers to a formula, so resolving one means
/// evaluating it; nesting is bounded to keep mutually referring names from looping. The name of a
/// table stands for its data.
/// </summary>
internal static class NameResolver
{
    internal const int MaxNameDepth = 8;

    /// <summary>Evaluates what a name refers to, or returns <c>#NAME?</c> when it is unknown.</summary>
    public static FormulaValue Resolve(string name, EvalContext context)
    {
        DefinedName? defined = context.Workbook.Names.Resolve(name, context.Sheet);
        if (defined is null)
            return context.ResolveTable(name) is { } table ? FormulaValue.Reference(table) : FormulaValue.Error(ExcelError.Name);

        if (context.NameDepth >= MaxNameDepth)
            return FormulaValue.Error(ExcelError.Reference);

        FormulaProgram? program = context.GetNameProgram(defined.RefersTo);
        if (program is null)
            return FormulaValue.Error(ExcelError.Name);

        context.NameDepth++;
        try
        {
            return context.EvaluateNested(program);
        }
        finally
        {
            context.NameDepth--;
        }
    }
}
