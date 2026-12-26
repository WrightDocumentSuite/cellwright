using Cellwright.Formulas.Functions;
using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>
/// Runs a compiled program on a reusable stack. One evaluator instance serves a whole
/// calculation pass, so after warm-up the only allocations are the results themselves.
/// </summary>
internal sealed class Evaluator
{
    private FormulaValue[] _stack = new FormulaValue[64];
    private FormulaValue[] _locals = [];
    private InstructionSet _blankKeepers;
    private int _top;

    /// <summary>
    /// Whether the last evaluation went on with several values where a formula from before
    /// dynamic arrays takes one. Such a formula only means the same thing in Excel when it is
    /// stored as a dynamic array.
    /// </summary>
    public bool WentOnWithSeveral { get; private set; }

    /// <summary>
    /// Evaluates the program in the context's current cell, optionally as a formula copied by
    /// the supplied row and column offsets.
    /// </summary>
    public FormulaValue Evaluate(FormulaProgram program, EvalContext context, int rowDelta = 0, int columnDelta = 0)
    {
        Prepare(program);
        WentOnWithSeveral = false;

        FormulaReading reading = context.Reading;
        InstructionSet places = program.Readings.PlacesOf(reading);
        if (reading == FormulaReading.ArrayEntered)
        {
            // Over several cells Ctrl+Shift+Enter leaves no place that takes one value: INDEX and
            // the like, which answer once in a single cell, answer for every element then.
            if (context.Area.IsSingleCell)
                _blankKeepers = program.Readings.BlankKeepers;
            else
                places = default;
        }

        Instruction[] instructions = program.Instructions;
        for (int ip = 0; ip < instructions.Length; ip++)
        {
            Step(program, ref ip, context, rowDelta, columnDelta);
            if (places.Contains(ip) && IsWhole(_stack[_top - 1]))
                TakeOne(program, instructions[ip], context, reading);
        }

        return _top == 1 ? _stack[0] : FormulaValue.Error(ExcelError.Value);
    }

    /// <summary>
    /// Evaluates a program that is part of another formula: what a defined name stands for or
    /// what <c>INDIRECT</c> points at. Such a program always takes ranges and arrays whole.
    /// </summary>
    public FormulaValue EvaluateNested(FormulaProgram program, EvalContext context)
    {
        Prepare(program);
        for (int ip = 0; ip < program.Instructions.Length; ip++)
            Step(program, ref ip, context, 0, 0);

        return _top == 1 ? _stack[0] : FormulaValue.Error(ExcelError.Value);
    }

    public FormulaValue EvaluateLambda(
        LambdaClosure lambda, ReadOnlySpan<FormulaValue> args, EvalContext context)
    {
        FormulaProgram program = lambda.Program;
        Prepare(program);
        if (lambda.CapturedLocals is { } captured)
            captured.CopyTo(_locals.AsSpan());

        LambdaParameter[] parameters = lambda.Definition.Parameters;
        for (int i = 0; i < parameters.Length; i++)
            _locals[parameters[i].Slot] = i < args.Length ? args[i] : FormulaValue.Omitted;

        int end = lambda.Definition.BodyEnd - 1;
        for (int ip = lambda.Definition.BodyStart; ip < end; ip++)
            Step(program, ref ip, context, 0, 0);

        return _top == 1 ? _stack[0] : FormulaValue.Error(ExcelError.Value);
    }

    private void Prepare(FormulaProgram program)
    {
        _top = 0;
        _blankKeepers = default;
        EnsureCapacity(program.MaxStackDepth + 8);
        if (_locals.Length < program.LocalNames.Length)
            _locals = new FormulaValue[program.LocalNames.Length];
    }

    /// <summary>
    /// Cuts the range or array on top of the stack down to one value: the cell in line with the
    /// formula's own for a plain formula, the first one for a formula entered with
    /// Ctrl+Shift+Enter. A dynamic array formula goes on with all of them.
    /// </summary>
    private void TakeOne(FormulaProgram program, Instruction instruction, EvalContext context, FormulaReading reading)
    {
        ref FormulaValue top = ref _stack[_top - 1];
        if (reading == FormulaReading.Dynamic)
        {
            WentOnWithSeveral = true;
        }
        else if (reading == FormulaReading.SingleCell && top.IsReference)
        {
            top = RangeReader.IntersectionOf(top.AsReference, context) is { } cell
                ? FormulaValue.Reference(cell)
                : FormulaValue.Error(top.AsReference.ErrorAsValue);
        }
        else if (reading == FormulaReading.SingleCell && instruction.Code == OpCode.PushReference)
        {
            // Another workbook's range arrives as an array, but it still lies somewhere.
            top = context.ResolveExternal(program.References[instruction.Operand], intersecting: true);
        }
        else
        {
            top = FirstOf(top);
        }
    }

    /// <summary>The top left cell of a range or the first element of an array; any other value as it is.</summary>
    internal static FormulaValue FirstOf(in FormulaValue value)
    {
        if (value.IsReference)
        {
            return value.AsReference.Next is null
                ? FormulaValue.Reference(RangeReader.FirstCellOf(value.AsReference))
                : FormulaValue.Error(value.AsReference.ErrorAsValue);
        }

        if (!value.IsArray)
            return value;

        ArrayValue array = value.AsArray;
        if (array.Count == 0)
            return FormulaValue.Error(ExcelError.Value);
        FormulaValue first = array.ElementAt(0, 0);
        return first.IsReference ? FormulaValue.Reference(RangeReader.FirstCellOf(first.AsReference)) : first;
    }

    private void Step(
        FormulaProgram program,
        ref int ip,
        EvalContext context,
        int rowDelta,
        int columnDelta)
    {
        Instruction instruction = program.Instructions[ip];
        switch (instruction.Code)
        {
            case OpCode.PushNumber:
                Push(FormulaValue.Number(program.Numbers[instruction.Operand]));
                break;
            case OpCode.PushString:
                Push(FormulaValue.Text(program.Strings[instruction.Operand]));
                break;
            case OpCode.PushBoolean:
                Push(FormulaValue.Boolean(instruction.Operand != 0));
                break;
            case OpCode.PushError:
                Push(FormulaValue.Error((ExcelError)instruction.Operand));
                break;
            case OpCode.PushBlank:
                Push(FormulaValue.Omitted);
                break;
            case OpCode.PushReference:
                PushReference(program.References[instruction.Operand], context, rowDelta, columnDelta);
                break;
            case OpCode.PushName:
                Push(NameResolver.Resolve(program, instruction, context));
                break;
            case OpCode.PushTableReference:
                PushTableReference(program.TableReferences[instruction.Operand], context);
                break;
            case OpCode.PushArray:
                PushArray(program.Arrays[instruction.Operand]);
                break;
            case OpCode.PushLocal:
                Push(_locals[instruction.Operand]);
                break;
            case OpCode.StoreLocal:
                _locals[instruction.Operand] = Pop();
                break;
            case OpCode.Let or OpCode.EndLambda:
                break;
            case OpCode.PushLambda:
                PushLambda(program, instruction.Operand, ref ip);
                break;
            case OpCode.Invoke:
                InvokeOnStack(instruction.ArgCount, context);
                break;
            case OpCode.Call:
                Call(program, ip, context);
                break;
            case OpCode.Negate or OpCode.Plus or OpCode.Percent:
                _stack[_top - 1] = Operators.Unary(instruction.Code, _stack[_top - 1], context);
                break;
            default:
                FormulaValue right = Pop();
                FormulaValue left = Pop();
                Push(Operators.Binary(
                    instruction.Code, left, right, context, isLast: program.EndsInSum && ip == program.Instructions.Length - 1));
                break;
        }
    }

    /// <summary>Whether a value is a range or an array rather than one cell.</summary>
    private static bool IsWhole(in FormulaValue value) => value.Kind switch
    {
        FormulaValueKind.Array => true,
        FormulaValueKind.Reference => !value.AsReference.IsSingleCell,
        _ => false,
    };

    private void PushLambda(FormulaProgram program, int lambdaIndex, ref int ip)
    {
        FormulaValue[]? captured = program.LocalNames.Length > 0
            ? _locals.AsSpan(0, program.LocalNames.Length).ToArray()
            : null;
        Push(FormulaValue.Lambda(new LambdaValue(program, lambdaIndex, captured)));
        ip = program.Lambdas[lambdaIndex].BodyEnd - 1;
    }

    private void InvokeOnStack(int argCount, EvalContext context)
    {
        Span<FormulaValue> args = _stack.AsSpan(_top - argCount, argCount);
        FormulaValue target = _stack[_top - argCount - 1];
        FormulaValue result = target.IsLambda
            ? context.InvokeLambda(target.AsLambda, args)
            : target.IsError ? target : FormulaValue.Error(ExcelError.Value);

        _top -= argCount + 1;
        Push(result);
    }

    private void PushReference(
        in FormulaRef reference, EvalContext context, int rowDelta, int columnDelta)
    {
        FormulaRef shifted = rowDelta == 0 && columnDelta == 0
            ? reference
            : reference.Shift(rowDelta, columnDelta);

        if (shifted.IsExternal)
        {
            Push(context.ResolveExternal(shifted));
            return;
        }

        ReferenceValue? resolved = context.Resolve(shifted);
        Push(resolved is null ? FormulaValue.Error(ExcelError.Reference) : FormulaValue.Reference(resolved));
    }

    private void PushTableReference(in TableRef reference, EvalContext context)
    {
        ReferenceValue? resolved = context.Resolve(reference);
        Push(resolved is null
            ? FormulaValue.Error(reference.ErrorAt(context.Workbook, context.Sheet, context.Cell))
            : FormulaValue.Reference(resolved));
    }

    private void PushArray(ArrayLiteral literal) =>
        Push(FormulaValue.Array(new ArrayValue(literal.Rows, literal.Columns, literal.Values)));

    private void Call(FormulaProgram program, int ip, EvalContext context)
    {
        Instruction instruction = program.Instructions[ip];
        int argCount = instruction.ArgCount;
        FunctionDefinition? definition = program.Functions[instruction.Operand];
        Span<FormulaValue> args = _stack.AsSpan(_top - argCount, argCount);

        FormulaValue result;
        if (definition is not null)
        {
            if (ElementwiseCall.IsNeeded(definition.Signature, args))
            {
                WentOnWithSeveral |= ElementwiseCall.GoesByFirstCell(definition.Signature, args);
                result = ElementwiseCall.Run(definition, args, context, keepsBlanks: _blankKeepers.Contains(ip));
            }
            else
            {
                result = InvokeOnce(definition, args, context);
            }
        }
        else
        {
            string name = program.FunctionNames[instruction.Operand];
            FormulaValue named = NameResolver.Resolve(name, context);
            result = named.IsLambda
                ? context.InvokeLambda(named.AsLambda, args)
                : FormulaValue.Error(CellRef.TryParse(name, null, out _) ? ExcelError.Reference : ExcelError.Name);
        }

        _top -= argCount;
        Push(result);
    }

    /// <summary>Calls a function that was named rather than written with its arguments.</summary>
    internal static FormulaValue Invoke(FunctionDefinition definition, Span<FormulaValue> args, EvalContext context) =>
        ElementwiseCall.IsNeeded(definition.Signature, args)
            ? ElementwiseCall.Run(definition, args, context, keepsBlanks: false)
            : InvokeOnce(definition, args, context);

    /// <summary>
    /// Calls a function with arguments that are what it takes at a time: a range or an array
    /// only where the function is made for one.
    /// </summary>
    internal static FormulaValue InvokeOnce(FunctionDefinition definition, Span<FormulaValue> args, EvalContext context)
    {
        FunctionSignature signature = definition.Signature;
        bool findsNothing = false;
        for (int i = 0; i < args.Length; i++)
        {
            // Most arguments are values already, or one range for a function that takes ranges.
            ref FormulaValue arg = ref args[i];
            if (arg.IsScalar && !signature.ChoosesValues)
                continue;

            ParameterKind kind = signature.KindAt(i, args.Length);
            if (kind != ParameterKind.Range || !arg.IsReference || arg.AsReference.Next is not null)
                findsNothing |= !TryPrepare(definition, ref arg, i, args.Length, kind, context);
        }

        if (!definition.AcceptsErrors)
        {
            for (int i = 0; i < args.Length; i++)
            {
                if (args[i].IsError)
                    return IsAnyUnreadable(signature, args[..i], context) ? FormulaValue.Error(ExcelError.Value) : args[i];
            }

            if (findsNothing)
                return FormulaValue.Error(ExcelError.NotAvailable);
        }

        context.CancellationToken.ThrowIfCancellationRequested();
        return definition.Handler(context, args);
    }

    /// <summary>Whether text among the arguments in front of an error is one itself, where a number belongs.</summary>
    private static bool IsAnyUnreadable(FunctionSignature signature, ReadOnlySpan<FormulaValue> args, EvalContext context)
    {
        for (int i = 0; i < args.Length; i++)
        {
            if (signature.ReadsNumberAt(i) && args[i].IsScalar && args[i].AsScalar is { IsText: true } text &&
                Coercion.ToNumber(text, context.DateSystem).IsError && Coercion.ToBoolean(text).IsError)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Makes of an argument what the function gets to see. Returns <see langword="false"/> when it
    /// is several areas in which a lookup finds nothing: whatever is wrong with the other
    /// arguments comes before that.
    /// </summary>
    private static bool TryPrepare(
        FunctionDefinition definition, ref FormulaValue arg, int index, int count, ParameterKind kind, EvalContext context)
    {
        FunctionSignature signature = definition.Signature;
        if (arg.IsReference)
        {
            if (signature.RefusalOf(arg.AsReference, kind) is { } refusal)
            {
                if (refusal == ExcelError.NotAvailable && !definition.AcceptsErrors)
                    return false;

                arg = FormulaValue.Error(refusal);
                return true;
            }

            if (ValueRead(definition, arg.AsReference, kind, context) is { } value)
                arg = FormulaValue.Scalar(value);
        }
        else if (arg.IsArray && arg.AsArray.Referents is not null)
        {
            arg = FormulaValue.Array(ElementwiseCall.ReadRanges(arg.AsArray, signature.RangeElements, context));
        }
        else if (arg.IsLambda && !definition.AcceptsErrors && kind.TakesArraysApart())
        {
            arg = FormulaValue.Error(signature.RefusalOfFunction);
        }

        if (signature.ChoosesValues && arg.IsScalar && !arg.IsError &&
            signature.RefusalOf(arg, index, count, definition.MinArgs) is { } error)
        {
            arg = FormulaValue.Error(error);
        }

        return true;
    }

    /// <summary>
    /// The value a function gets to see in the place of a reference, or <see langword="null"/>
    /// where it works with ranges or wants to look for itself and is handed the reference.
    /// </summary>
    private static CellValue? ValueRead(
        FunctionDefinition definition, ReferenceValue reference, ParameterKind kind, EvalContext context)
    {
        switch (kind)
        {
            case ParameterKind.Strict or ParameterKind.StrictFlag:
                if (!reference.IsSingleCell)
                    return CellValue.Error(ExcelError.Value);

                // The field of a database function is a name or a number, and an error in its cell
                // is neither.
                CellValue value = FirstCell();
                return value.IsError && !definition.Signature.IsFromToolPak ? CellValue.Error(ExcelError.Value) : value;

            case ParameterKind.Option when context.Reading == FormulaReading.SingleCell:
                return RangeReader.Intersect(reference, context);

            case ParameterKind.Option:
                return FirstCell();

            case ParameterKind.Value or ParameterKind.Single when reference.IsSingleCell:
            case ParameterKind.Array when definition.Signature.ComputesWithArrays && reference.IsSingleCell:
                return FirstCell();

            case ParameterKind.Value or ParameterKind.Single or ParameterKind.Condition or ParameterKind.FirstCell
                when !definition.WantsRawReferences:
                return FirstCell();

            default:
                return null;
        }

        CellValue FirstCell() => context.ReadCell(reference.Sheet, reference.FirstRow, reference.FirstColumn);
    }

    private void Push(FormulaValue value)
    {
        EnsureCapacity(_top + 1);
        _stack[_top++] = value;
    }

    private FormulaValue Pop() => _top > 0 ? _stack[--_top] : FormulaValue.Error(ExcelError.Value);

    private void EnsureCapacity(int required)
    {
        if (_stack.Length < required)
            Array.Resize(ref _stack, Math.Max(required, _stack.Length * 2));
    }
}
