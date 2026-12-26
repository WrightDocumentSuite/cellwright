using Cellwright.Formulas.Functions;
using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>
/// Resolves defined names to values. A name refers to a formula, so resolving one means
/// evaluating it; nesting is bounded to keep mutually referring names from looping. The name of a
/// table stands for its data, and only what is neither can be the name of a function.
/// </summary>
internal static class NameResolver
{
    internal const int MaxNameDepth = 8;

    /// <summary>Evaluates what an instruction names.</summary>
    public static FormulaValue Resolve(FormulaProgram program, Instruction instruction, EvalContext context) =>
        Resolve(program.Strings[instruction.Operand], context, mayBeFunction: instruction.ArgCount > 0);

    /// <summary>Evaluates what a name refers to, or returns <c>#NAME?</c> when it is unknown.</summary>
    /// <param name="name">The name.</param>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="mayBeFunction">Whether it stands where the name of a function is one.</param>
    public static FormulaValue Resolve(string name, EvalContext context, bool mayBeFunction = false)
    {
        // An older Excel keeps a name without a meaning for every function it does not know, and
        // one of those must not hide the function.
        DefinedName? defined = name.StartsWith(FormulaLocals.FunctionPrefix, StringComparison.OrdinalIgnoreCase)
            ? null
            : context.Workbook.Names.Resolve(name, context.Sheet);
        if (defined is null)
        {
            return context.ResolveTable(name) is { } table ? FormulaValue.Reference(table)
                : mayBeFunction && FunctionRegistry.ResolveNamed(name) is { } function ? FormulaValue.Lambda(function.AsValue)
                : FormulaValue.Error(ExcelError.Name);
        }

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
