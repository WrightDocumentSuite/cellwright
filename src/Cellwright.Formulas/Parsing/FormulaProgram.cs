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
        bool isVolatile,
        bool dependsOnVisibility)
    {
        LocalNames = localNames;
        Lambdas = lambdas;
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

    /// <summary>Whether the formula must be recalculated on every pass.</summary>
    public bool IsVolatile { get; }

    /// <summary>Whether the result changes when rows are hidden or shown.</summary>
    public bool DependsOnVisibility { get; }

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
            TableReferences, Arrays, Functions, FunctionNames, LocalNames, Lambdas, IsVolatile, DependsOnVisibility);
    }

    /// <summary>
    /// Whether the formula hands the result of an array function to something that takes one
    /// value: the cell itself, an operator, or a function such as <c>IFERROR</c>. Excel stores
    /// such a formula as a dynamic array whatever it happens to return today — an empty
    /// <c>FILTER</c> is still a formula that spills once it has something to show.
    /// </summary>
    internal bool SpillsByDesign => _spillsByDesign ??= FindsArrayFunctionAtScalarPosition();

    private bool? _spillsByDesign;

    /// <summary>
    /// Functions whose result is an array by nature. <c>INDIRECT</c> is among them because
    /// Excel treats it so: what it points at is not known until it runs.
    /// </summary>
    private static readonly HashSet<string> ArrayFunctions = new(StringComparer.Ordinal)
    {
        "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "RANDARRAY", "TRANSPOSE", "MMULT", "MINVERSE",
        "MUNIT", "FREQUENCY", "MODE.MULT", "LINEST", "LOGEST", "TREND", "GROWTH", "TEXTSPLIT", "VSTACK",
        "HSTACK", "TOCOL", "TOROW", "TAKE", "DROP", "CHOOSEROWS", "CHOOSECOLS", "WRAPROWS", "WRAPCOLS",
        "EXPAND", "MAP", "SCAN", "MAKEARRAY", "BYROW", "BYCOL", "INDIRECT", "FIELDVALUE", "_FV",
    };

    /// <summary>
    /// Walks the program with one bit per stack value: whether it came from an array function.
    /// A function that takes ranges as they are — <c>SUM</c>, <c>COUNTIF</c> — absorbs such a
    /// value; anything else makes the formula a dynamic array.
    /// </summary>
    private bool FindsArrayFunctionAtScalarPosition()
    {
        bool any = false;
        foreach (FunctionDefinition? function in Functions)
            any |= function is not null && ArrayFunctions.Contains(function.Name);
        if (!any)
            return false;

        var stack = new List<bool>(8);
        bool[] locals = new bool[LocalNames.Length];
        for (int ip = 0; ip < Instructions.Length; ip++)
        {
            Instruction instruction = Instructions[ip];
            switch (instruction.Code)
            {
                case <= OpCode.PushTableReference:
                    stack.Add(false);
                    break;

                case OpCode.PushLocal:
                    stack.Add(locals[instruction.Operand]);
                    break;

                case OpCode.StoreLocal:
                    locals[instruction.Operand] = Pop();
                    break;

                case OpCode.Let or OpCode.EndLambda:
                    break;

                case OpCode.PushLambda:
                    stack.Add(false);
                    ip = Lambdas[instruction.Operand].BodyEnd - 1;
                    break;

                case OpCode.Invoke:
                    for (int i = 0; i <= instruction.ArgCount; i++)
                        Pop();
                    stack.Add(false);
                    break;

                case OpCode.Call:
                    {
                        bool fromArray = false;
                        for (int i = 0; i < instruction.ArgCount; i++)
                            fromArray |= Pop();

                        FunctionDefinition? function = Functions[instruction.Operand];
                        if (function is not null && ArrayFunctions.Contains(function.Name))
                        {
                            stack.Add(true);
                        }
                        else if (fromArray && function is { WantsRawReferences: true, Name: not "CHOOSE" })
                        {
                            // Taken as a range or an array, which is what the callee expected.
                            stack.Add(false);
                        }
                        else if (fromArray && function is { Name: "CHOOSE" or "IF" or "IFS" or "IFERROR" or "IFNA" or "SWITCH" })
                        {
                            // These hand one of their arguments on; where it lands decides.
                            stack.Add(true);
                        }
                        else if (fromArray)
                        {
                            return true;
                        }
                        else
                        {
                            stack.Add(false);
                        }

                        break;
                    }

                case OpCode.Negate or OpCode.Plus or OpCode.Percent:
                    if (stack.Count > 0 && stack[^1])
                        return true;
                    break;

                default:
                    {
                        bool right = Pop();
                        bool left = Pop();
                        if (left || right)
                            return true;
                        stack.Add(false);
                        break;
                    }
            }
        }

        return stack.Count > 0 && stack[^1];

        bool Pop()
        {
            if (stack.Count == 0)
                return false;
            bool top = stack[^1];
            stack.RemoveAt(stack.Count - 1);
            return top;
        }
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
    /// Finds the first and last direct range arguments of a three-argument call.
    /// The middle argument can be an expression of any length in the postfix program.
    /// </summary>
    internal bool TryGetRangePair(int call, out FormulaRef first, out FormulaRef last)
    {
        first = last = default;
        if (call < 3 || Instructions[call - 1].Code != OpCode.PushReference)
            return false;

        int index = call - 2;
        int needed = 1;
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
