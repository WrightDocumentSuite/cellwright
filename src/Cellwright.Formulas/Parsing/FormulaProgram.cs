using Cellwright.Formulas.Functions;

namespace Cellwright.Formulas.Parsing;

/// <summary>
/// A parsed formula: a flat instruction array plus the operand pools it indexes. Programs are
/// immutable and shared between cells, so parsing the same text twice costs nothing after the
/// first time.
/// </summary>
internal sealed class FormulaProgram
{
    internal FormulaProgram(
        string text,
        Instruction[] instructions,
        double[] numbers,
        string[] strings,
        FormulaRef[] references,
        TableRef[] tableReferences,
        ArrayLiteral[] arrays,
        FunctionDefinition?[] functions,
        string[] functionNames,
        string[] localNames,
        LambdaDefinition[] lambdas,
        int[] brackets,
        bool isVolatile,
        bool dependsOnVisibility)
    {
        LocalNames = localNames;
        Lambdas = lambdas;
        Brackets = brackets;
        Text = text;
        Instructions = instructions;
        Numbers = numbers;
        Strings = strings;
        References = references;
        TableReferences = tableReferences;
        Arrays = arrays;
        Functions = functions;
        FunctionNames = functionNames;
        IsVolatile = isVolatile;
        DependsOnVisibility = dependsOnVisibility;
        EndsInSum = instructions is [.., { Code: OpCode.Add or OpCode.Subtract }] &&
            (brackets.Length == 0 || brackets[^1] != instructions.Length - 1);
    }

    /// <summary>Source text the program was compiled from, without the leading <c>=</c>.</summary>
    public string Text { get; }

    internal Instruction[] Instructions { get; }

    internal double[] Numbers { get; }

    internal string[] Strings { get; }

    internal FormulaRef[] References { get; }

    /// <summary>Structured references, resolved against the workbook's tables rather than coordinates.</summary>
    internal TableRef[] TableReferences { get; }

    internal ArrayLiteral[] Arrays { get; }

    /// <summary>Resolved functions; a null entry is an unknown name that evaluates to <c>#NAME?</c>.</summary>
    internal FunctionDefinition?[] Functions { get; }

    /// <summary>Names as written, parallel to <see cref="Functions"/>, for faithful rendering.</summary>
    internal string[] FunctionNames { get; }

    /// <summary>Names of the <c>LET</c> and <c>LAMBDA</c> bindings, indexed by slot. Empty when the formula has none.</summary>
    internal string[] LocalNames { get; }

    /// <summary>Compiled <c>LAMBDA</c> descriptors inside this program.</summary>
    internal LambdaDefinition[] Lambdas { get; }

    /// <summary>
    /// The instructions behind which a bracket closes, once for every pair. They compute nothing,
    /// but the binary formats keep the brackets a person wrote.
    /// </summary>
    internal int[] Brackets { get; }

    /// <summary>
    /// Whether an addition or a subtraction is the last thing the formula does. Brackets around the
    /// whole of it count as something more, in Excel as well.
    /// </summary>
    internal bool EndsInSum { get; }

    /// <summary>Whether the formula must be recalculated on every pass.</summary>
    public bool IsVolatile { get; }

    /// <summary>Whether the result changes when rows are hidden or shown.</summary>
    public bool DependsOnVisibility { get; }

    /// <summary>Where the formula takes one value of a range or an array, for the ways of entering it that differ in this.</summary>
    internal FormulaReadings Readings => _readings ??= FormulaReadings.Of(this);

    private FormulaReadings? _readings;

    /// <summary>Bind the relative references of a defined name for both evaluation and dependency tracking.</summary>
    internal FormulaProgram AtNameOrigin(CellRef origin)
    {
        FormulaRef[]? bound = null;
        for (int i = 0; i < References.Length; i++)
        {
            FormulaRef reference = References[i].AtNameOrigin(origin);
            if (reference != References[i])
                (bound ??= (FormulaRef[])References.Clone())[i] = reference;
        }

        return bound is null ? this : new FormulaProgram(Text, Instructions, Numbers, Strings, bound,
            TableReferences, Arrays, Functions, FunctionNames, LocalNames, Lambdas, Brackets, IsVolatile, DependsOnVisibility);
    }

    /// <summary>Maximum depth the evaluation stack can reach.</summary>
    internal int MaxStackDepth
    {
        get
        {
            int depth = 0;
            int max = 0;
            foreach (Instruction instruction in Instructions)
            {
                depth += StackDelta(instruction);
                max = Math.Max(max, depth);
            }

            return max;
        }
    }

    /// <summary>
    /// Finds two direct range arguments of a three-argument call: the last one and the first one
    /// or, when they stand <paramref name="together"/>, the one in the middle. What comes between
    /// them otherwise can be an expression of any length in the postfix program.
    /// </summary>
    internal bool TryGetRangePair(int call, bool together, out FormulaRef first, out FormulaRef last)
    {
        first = last = default;
        if (call < 3 || Instructions[call - 1].Code != OpCode.PushReference)
            return false;

        int index = call - 2;
        int needed = together ? 0 : 1;
        while (index >= 0 && needed > 0)
        {
            Instruction instruction = Instructions[index--];
            if (instruction.Code is OpCode.EndLambda or OpCode.Let)
                return false;
            needed -= StackDelta(instruction);
        }

        if (index < 0 || Instructions[index].Code != OpCode.PushReference)
            return false;
        first = References[Instructions[index].Operand];
        last = References[Instructions[call - 1].Operand];
        return true;
    }

    private static int StackDelta(Instruction instruction) => instruction.Code switch
    {
        OpCode.Call => 1 - instruction.ArgCount,
        OpCode.Invoke => -instruction.ArgCount,
        OpCode.PushLambda => 0,
        OpCode.EndLambda => 0,
        <= OpCode.PushLocal => 1,
        OpCode.Negate or OpCode.Plus or OpCode.Percent or OpCode.Let => 0,
        _ => -1,
    };

    /// <inheritdoc/>
    public override string ToString() => Text;
}

/// <summary>An array constant such as <c>{1,2;3,4}</c>, stored row-major.</summary>
internal sealed class ArrayLiteral(int rows, int columns, CellValue[] values)
{
    public int Rows { get; } = rows;

    public int Columns { get; } = columns;

    public CellValue[] Values { get; } = values;
}
