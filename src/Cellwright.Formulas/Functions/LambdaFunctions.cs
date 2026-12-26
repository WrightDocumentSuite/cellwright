using System.Diagnostics.CodeAnalysis;
using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions that run a <c>LAMBDA</c> over an array: <c>MAP</c>, <c>REDUCE</c>, <c>SCAN</c>,
/// <c>BYROW</c>, <c>BYCOL</c> and <c>MAKEARRAY</c>.
/// </summary>
/// <remarks>
/// Of a range the lambda is handed the cells themselves and not what is in them: <c>ROW(x)</c>
/// works, and an empty cell is still empty. It has to return one value each time, or else the
/// whole answer is <c>#CALC!</c>. Only <c>REDUCE</c> goes on with whatever it returns. A worksheet
/// function does in the place of a lambda, and one value it may return is a function.
/// </remarks>
internal static class LambdaFunctions
{
    /// <summary>
    /// How many elements an accumulator that is an array may have in all the empty rows of whole
    /// columns together. One that grows with each of them would take hours to a result that is
    /// too large anyway.
    /// </summary>
    private const long MaxElementsInEmptyRows = 100_000_000;

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("ISOMITTED", 1, 1, IsOmitted, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("MAP", 2, FunctionDefinition.Unlimited, Map, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("REDUCE", 3, 3, (c, a) => Fold(c, a, keepsSteps: false), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("SCAN", 3, 3, (c, a) => Fold(c, a, keepsSteps: true), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("MAKEARRAY", 3, 3, MakeArray, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("BYROW", 2, 2, (c, a) => ByLine(c, a, byColumn: false), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("BYCOL", 2, 2, (c, a) => ByLine(c, a, byColumn: true), wantsRawReferences: true, acceptsErrors: true);
    }

    private static FormulaValue IsOmitted(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        FormulaValue.Boolean(args[0].IsOmitted);

    /// <summary>
    /// <c>MAP(array1, …, lambda)</c>. Unlike arithmetic it repeats nothing: past the end of a
    /// smaller array the lambda is handed <c>#N/A</c>, even if that array is a single cell.
    /// </summary>
    private static FormulaValue Map(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        var sources = new Source[args.Length - 1];
        for (int i = 0; i < sources.Length; i++)
        {
            if (args[i].IsError)
                return args[i];

            // Excel accepts a single value for the first array, but not for any other.
            if (!Source.IsPossible(args[i]) || (i > 0 && args[i].IsScalar))
                return FormulaValue.Error(ExcelError.Value);
            sources[i] = new Source(args[i], context);
        }

        if (!TryGetLambda(args[^1], sources.Length, out LambdaValue? lambda))
            return FormulaValue.Error(ExcelError.Value);

        int fullRows = sources.Max(static source => source.FullRows);
        int fullColumns = sources.Max(static source => source.FullColumns);
        int rows = fullRows;
        int columns = fullColumns;
        if (!TellsEmptyCellsApart(lambda, context))
        {
            rows = sources.Max(source => source.FullRows < fullRows ? source.FullRows + 1 : source.Rows);
            columns = sources.Max(source => source.FullColumns < fullColumns ? source.FullColumns + 1 : source.Columns);
        }

        if ((rows < fullRows && columns < fullColumns) || (long)rows * columns > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Number);

        var results = new Results(rows * columns);
        var call = new FormulaValue[sources.Length];
        for (int at = 0; at < results.Values.Length; at++)
        {
            (int row, int column) = Math.DivRem(at, columns);
            for (int i = 0; i < call.Length; i++)
            {
                call[i] = row < sources[i].FullRows && column < sources[i].FullColumns
                    ? sources[i].ElementAt(row, column)
                    : FormulaValue.Error(ExcelError.NotAvailable);
            }

            if (!results.TryRun(at, lambda, call, context))
                return FormulaValue.Error(ExcelError.Calc);
        }

        return FormulaValue.Array(new ArrayValue(rows, columns, results.Values, results.Referents)
        {
            FullRows = fullRows,
            FullColumns = fullColumns,
        });
    }

    /// <summary>
    /// <c>REDUCE([initial], array, lambda)</c>, and <c>SCAN</c> with every step on the way. The
    /// initial value is handed on as it is, an array or an error included. Without one the first
    /// element takes its place.
    /// </summary>
    private static FormulaValue Fold(EvalContext context, ReadOnlySpan<FormulaValue> args, bool keepsSteps)
    {
        if (args[1].IsError)
            return args[1];
        if (!Source.IsPossible(args[1]) || !TryGetLambda(args[2], 2, out LambdaValue? lambda))
            return FormulaValue.Error(ExcelError.Value);

        var source = new Source(args[1], context);
        bool isPredictable = !TellsEmptyCellsApart(lambda, context);
        var steps = new List<CellValue>();
        long remaining = MaxElementsInEmptyRows;
        FormulaValue total = args[0];
        for (int row = 0; row < source.FullRows; row++)
        {
            FormulaValue before = total;
            for (int column = 0; column < source.FullColumns; column++)
            {
                FormulaValue element = source.ElementAt(row, column);
                context.CancellationToken.ThrowIfCancellationRequested();
                total = row == 0 && column == 0 && args[0].IsOmitted
                    ? element
                    : context.InvokeLambda(lambda, [total, element]);
                if (!keepsSteps)
                    continue;

                if (!TryGetOne(total, context, out CellValue step))
                    return FormulaValue.Error(ExcelError.Calc);
                if (steps.Count == ArrayValue.MaxCells)
                    return FormulaValue.Error(ExcelError.Number);
                steps.Add(total.IsLambda ? CellValue.Error(ExcelError.Calc) : step);
            }

            if (row < source.Rows - 1)
                continue;

            // The rows left out are like this one, so if it changed nothing neither will they.
            if (isPredictable && IsSame(before, total))
                break;
            if (total.IsArray && (remaining -= total.AsArray.Count) < 0)
                return FormulaValue.Error(ExcelError.Number);
        }

        return keepsSteps
            ? FormulaValue.Array(new ArrayValue(steps.Count / source.FullColumns, source.FullColumns, [.. steps]) { FullRows = source.FullRows })
            : total;
    }

    /// <summary><c>MAKEARRAY(rows, columns, lambda)</c>, where a size left out is one.</summary>
    private static FormulaValue MakeArray(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double rows = 1;
        double columns = 1;
        if ((!args[0].IsOmitted && !Args.TryNumber(context, args[0], out rows, out CellValue error)) ||
            (!args[1].IsOmitted && !Args.TryNumber(context, args[1], out columns, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        rows = Math.Truncate(rows);
        columns = Math.Truncate(columns);
        if (rows < 1 || columns < 1 || !TryGetLambda(args[2], 2, out LambdaValue? lambda))
            return FormulaValue.Error(ExcelError.Value);
        if (rows * columns > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Number);

        var results = new Results((int)rows * (int)columns);
        for (int at = 0; at < results.Values.Length; at++)
        {
            (int row, int column) = Math.DivRem(at, (int)columns);
            if (!results.TryRun(at, lambda, [FormulaValue.Number(row + 1), FormulaValue.Number(column + 1)], context))
                return FormulaValue.Error(ExcelError.Calc);
        }

        return FormulaValue.Array(new ArrayValue((int)rows, (int)columns, results.Values, results.Referents));
    }

    /// <summary><c>BYROW(array, lambda)</c> and <c>BYCOL</c>: one value for every row or column.</summary>
    private static FormulaValue ByLine(EvalContext context, ReadOnlySpan<FormulaValue> args, bool byColumn)
    {
        if (args[0].IsError)
            return args[0];
        if (!Source.IsPossible(args[0]) || !TryGetLambda(args[1], 1, out LambdaValue? lambda))
            return FormulaValue.Error(ExcelError.Value);

        var source = new Source(args[0], context);
        int fullCount = byColumn ? source.FullColumns : source.FullRows;
        int count = TellsEmptyCellsApart(lambda, context) ? fullCount
            : byColumn ? source.Columns
            : source.Rows;
        var results = new Results(count);
        for (int i = 0; i < count; i++)
        {
            if (!results.TryRun(i, lambda, [byColumn ? source.ColumnAt(i) : source.RowAt(i)], context))
                return FormulaValue.Error(ExcelError.Calc);
        }

        return FormulaValue.Array(byColumn
            ? new ArrayValue(1, count, results.Values, results.Referents) { FullColumns = fullCount }
            : new ArrayValue(count, 1, results.Values, results.Referents) { FullRows = fullCount });
    }

    /// <summary>The lambda an argument is, provided that it can be called with so many arguments.</summary>
    private static bool TryGetLambda(in FormulaValue value, int arguments, [NotNullWhen(true)] out LambdaValue? lambda)
    {
        lambda = value.IsLambda && value.AsLambda.Takes(arguments) ? value.AsLambda : null;
        return lambda is not null;
    }

    /// <summary>What a lambda returned for every element: one value each time, or one function.</summary>
    private struct Results(int count)
    {
        public CellValue[] Values { get; } = new CellValue[count];

        public object?[]? Referents { get; private set; }

        /// <summary>Calls a lambda for the element at a place, unless it returns more than fits there.</summary>
        public bool TryRun(int at, LambdaValue lambda, ReadOnlySpan<FormulaValue> args, EvalContext context)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            FormulaValue result = context.InvokeLambda(lambda, args);
            if (!TryGetOne(result, context, out Values[at]))
                return false;

            if ((result.IsLambda ? result.AsLambda : result.IsArray ? result.AsArray.LambdaAt(0, 0) : null) is { } returned)
                (Referents ??= new object?[Values.Length])[at] = returned;
            return true;
        }
    }

    private static bool TryGetOne(in FormulaValue result, EvalContext context, out CellValue value)
    {
        value = Operators.Dereference(result, context);
        return result.Kind switch
        {
            FormulaValueKind.Reference => result.AsReference.IsSingleCell,
            FormulaValueKind.Array => result.AsArray is { Count: 1, IsCut: false },
            _ => true,
        };
    }

    /// <summary>
    /// Whether a lambda may answer differently for two empty cells. As long as it does not, one
    /// of the empty rows of whole columns stands for all of them. It might if it asks for the
    /// place of a cell or goes from there to others, or if it calls what cannot be looked into.
    /// </summary>
    private static bool TellsEmptyCellsApart(LambdaValue value, EvalContext context)
    {
        if (value.Closure is not { } lambda)
            return value.Function!.IsVolatile || value.Function.Signature.Result == ResultKind.Position;

        FormulaProgram program = lambda.Program;
        if (program.IsVolatile)
            return true;

        for (int at = lambda.Definition.BodyStart; at < lambda.Definition.BodyEnd; at++)
        {
            Instruction instruction = program.Instructions[at];
            bool mayDiffer = instruction.Code switch
            {
                OpCode.Range or OpCode.Intersect or OpCode.Invoke => true,
                OpCode.Call => program.Functions[instruction.Operand]?.Signature.Result is null or ResultKind.Position,
                OpCode.PushLocal => lambda.CapturedLocals is { } captured && captured[instruction.Operand].IsLambda,
                OpCode.PushName => NameResolver.Resolve(program, instruction, context).IsLambda,
                _ => false,
            };
            if (mayDiffer)
                return true;
        }

        return false;
    }

    private static bool IsSame(in FormulaValue one, in FormulaValue other)
    {
        if (one.Kind != other.Kind || one.IsOmitted != other.IsOmitted)
            return false;

        switch (one.Kind)
        {
            case FormulaValueKind.Scalar:
                return one.AsScalar == other.AsScalar;

            case FormulaValueKind.Reference:
                return ReferenceEquals(one.AsReference, other.AsReference);

            case FormulaValueKind.Array:
                ArrayValue left = one.AsArray;
                ArrayValue right = other.AsArray;
                return ReferenceEquals(left, right) ||
                    (left.Rows == right.Rows && left.FullRows == right.FullRows &&
                     left.Columns == right.Columns && left.FullColumns == right.FullColumns &&
                     left.CountsOn == right.CountsOn && left.Referents is null && right.Referents is null &&
                     left.Values.AsSpan().SequenceEqual(right.Values));

            default:
                return false;
        }
    }

    /// <summary>What a lambda is run over: the cells of a range, or the elements of an array.</summary>
    private readonly struct Source
    {
        private readonly ReferenceValue? _range;
        private readonly ArrayValue? _array;

        public Source(in FormulaValue value, EvalContext context)
        {
            if (value.IsReference)
                _range = value.AsReference;
            else if (Operators.TryGetElements(value, context, out ArrayValue array))
                _array = array;
        }

        /// <summary>How many rows are read, the last of which stands for all the others.</summary>
        public int Rows => _range?.RowCount ?? _array!.Rows;

        /// <summary>How many columns are read.</summary>
        public int Columns => _range?.ColumnCount ?? _array!.Columns;

        /// <summary>How many rows there are.</summary>
        public int FullRows => _range?.FullRows ?? _array!.FullRows;

        /// <summary>How many columns there are.</summary>
        public int FullColumns => _range?.FullColumns ?? _array!.FullColumns;

        /// <summary>Whether an argument is anything to run a lambda over.</summary>
        public static bool IsPossible(in FormulaValue value) => !value.IsBlank;

        public FormulaValue ElementAt(int row, int column)
        {
            return _range is not null
                ? FormulaValue.Reference(_range.CellAt(row, column))
                : _array!.ElementAt(row, column);
        }

        public FormulaValue RowAt(int row) => _range is not null
            ? FormulaValue.Reference(_range.RowAt(row))
            : FormulaValue.Array(_array!.RowAt(row));

        public FormulaValue ColumnAt(int column) => _range is not null
            ? FormulaValue.Reference(_range.ColumnAt(column))
            : FormulaValue.Array(_array!.ColumnAt(column));
    }
}
