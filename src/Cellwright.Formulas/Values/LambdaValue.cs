using Cellwright.Formulas.Functions;
using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>A parameter of a <c>LAMBDA</c>: its local slot, and whether it was written <c>[name]</c>.</summary>
internal readonly record struct LambdaParameter(int Slot, bool IsOptional);

/// <summary>
/// Compile-time metadata of a <c>LAMBDA</c> expression inside a <see cref="FormulaProgram"/>.
/// </summary>
internal sealed class LambdaDefinition(LambdaParameter[] parameters, int bodyStart)
{
    /// <summary>The declared parameters, in order.</summary>
    public LambdaParameter[] Parameters { get; } = parameters;

    /// <summary>Index of the first instruction of the lambda's body expression.</summary>
    public int BodyStart { get; } = bodyStart;

    /// <summary>Index of the closing <see cref="OpCode.EndLambda"/> instruction.</summary>
    public int BodyEnd { get; internal set; }
}

/// <summary>
/// Something to be called with arguments: the closure a <c>LAMBDA</c> comes to, or a worksheet
/// function that is named without being called, as in <c>BYROW(A1:C9,SUM)</c>.
/// </summary>
internal sealed class LambdaValue
{
    public LambdaValue(FormulaProgram program, int lambdaIndex, FormulaValue[]? capturedLocals) =>
        Closure = new LambdaClosure(program, program.Lambdas[lambdaIndex], capturedLocals);

    public LambdaValue(FunctionDefinition function) => Function = function;

    /// <summary>The closure, unless this is a worksheet function.</summary>
    public LambdaClosure? Closure { get; }

    /// <summary>The worksheet function, unless this is a closure.</summary>
    public FunctionDefinition? Function { get; }

    /// <summary>
    /// Whether it can be handed so many arguments by a function such as <c>MAP</c>. A parameter
    /// of a <c>LAMBDA</c> may only be left without one when it was written in brackets.
    /// </summary>
    public bool Takes(int arguments)
    {
        if (Function is not null)
            return arguments >= Function.MinArgs && arguments <= Function.MaxArgs;

        LambdaParameter[] parameters = Closure!.Definition.Parameters;
        return parameters.Length == arguments || (parameters.Length > arguments && parameters[arguments].IsOptional);
    }

    /// <summary>What <c>VALUETOTEXT</c> has to say about it. One closure is like any other.</summary>
    public override string ToString() => Function?.Name ?? "λ";
}

/// <summary>What a <c>LAMBDA</c> needs to run: its place in the program and the variables around it.</summary>
/// <param name="Program">The program it is part of.</param>
/// <param name="Definition">Its parameters and where its body is.</param>
/// <param name="CapturedLocals">The variables there were when it was evaluated.</param>
internal sealed record LambdaClosure(FormulaProgram Program, LambdaDefinition Definition, FormulaValue[]? CapturedLocals);
