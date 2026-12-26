using Cellwright.Formulas.Functions;
using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>
/// Runs a function made for single values over a range or an array: once per element, with the
/// answers put together in the same shape. This is what makes <c>SUM(IF(A1:A9&gt;3,B1:B9))</c>
/// look at every row.
/// </summary>
internal static class ElementwiseCall
{
    /// <summary>Whether an argument is more than the function takes at a time.</summary>
    public static bool IsNeeded(FunctionSignature signature, ReadOnlySpan<FormulaValue> args)
    {
        for (int i = 0; i < args.Length; i++)
        {
            ref readonly FormulaValue arg = ref args[i];
            if (arg.Kind != FormulaValueKind.Scalar && IsTakenApart(arg, signature.KindAt(i, args.Length)))
                return true;
        }

        return false;
    }

    /// <summary>
    /// Whether the calls go by the first cell of a range where a single one goes by the cell in
    /// line with the formula, as the plain formula of a file still does: the type of <c>MATCH</c>.
    /// </summary>
    public static bool GoesByFirstCell(FunctionSignature signature, ReadOnlySpan<FormulaValue> args)
    {
        for (int i = 0; i < args.Length; i++)
        {
            if (args[i] is { IsReference: true, AsReference.IsSingleCell: false } &&
                signature.KindAt(i, args.Length) == ParameterKind.FirstCell && !signature.HasConditions)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Calls the function once per element. Every argument taken apart is laid over the same
    /// rectangle, a single row or column repeating across it and anything else that falls
    /// short leaving <c>#N/A</c>, as in arithmetic on arrays.
    /// </summary>
    /// <param name="definition">The function.</param>
    /// <param name="args">Its arguments.</param>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="keepsBlanks">
    /// Whether an empty cell that <c>IF</c> and the like hand on stays empty instead of becoming a zero.
    /// </param>
    public static FormulaValue Run(
        FunctionDefinition definition, ReadOnlySpan<FormulaValue> args, EvalContext context, bool keepsBlanks)
    {
        FunctionSignature signature = definition.Signature;
        var element = new FormulaValue[args.Length];
        var sources = new ArrayValue?[args.Length];
        for (int i = 0; i < args.Length; i++)
        {
            // Once there is a decision per element, what a function chooses from goes element by
            // element too: the ranges of IF, whether or not they end up chosen.
            ParameterKind kind = signature.KindAt(i, args.Length);
            if (kind == ParameterKind.Choice ? !IsMany(args[i]) : !IsTakenApart(args[i], kind))
            {
                element[i] = kind switch
                {
                    ParameterKind.Fallback => OneOf(args[i]),
                    ParameterKind.Position => Evaluator.FirstOf(args[i]),
                    ParameterKind.FirstCell when context.Reading != FormulaReading.SingleCell && !signature.HasConditions =>
                        Evaluator.FirstOf(args[i]),
                    _ => args[i],
                };
                continue;
            }

            // Several areas at once have no elements to go through, which is an error to a
            // function that looks at errors and the end of the call to any other.
            if (!Operators.TryGetElements(args[i], context, out ArrayValue source, mayCountOn: kind == ParameterKind.Choice))
            {
                element[i] = FormulaValue.Scalar(source.Values[0]);
                if (!definition.AcceptsErrors)
                    return element[i];
                continue;
            }

            sources[i] = source;
        }

        var call = new FormulaValue[args.Length];
        ArrayOverlay overlay = ArrayOverlay.Of(sources);
        ArrayRest rest = ArrayRest.IsAlike;
        if (overlay is { IsCut: true, IsTooLarge: false } && Array.Exists(sources, static source => source is { CountsOn: true }))
        {
            rest = RestBelow();
            if (rest == ArrayRest.Differs)
            {
                sources = Array.ConvertAll(sources, static source => source?.Counted());
                overlay = ArrayOverlay.Of(sources);
            }
        }

        if (overlay.IsTooLarge)
            return FormulaValue.Error(ExcelError.Value);

        int rows = overlay.Rows;
        int columns = overlay.Columns;
        var values = new CellValue[rows * columns];
        object?[]? referents = null;
        for (int row = 0, at = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++, at++)
            {
                FormulaValue result = ResultAt(row, column);
                object? referent = result.Kind switch
                {
                    FormulaValueKind.Reference when signature.MovesReferences => result.AsReference,
                    FormulaValueKind.Lambda => result.AsLambda,
                    FormulaValueKind.Array => result.AsArray.LambdaAt(0, 0),
                    _ => null,
                };
                if (referent is not null)
                {
                    (referents ??= new object?[values.Length])[at] = referent;
                    values[at] = CellValue.Error(ExcelError.Value);
                    continue;
                }

                CellValue value = FirstOf(result, context);
                values[at] = value.IsBlank && signature.HandsOnArguments && !keepsBlanks ? CellValue.Number(0) : value;
            }
        }

        // Without any array to go through, there is still the one answer.
        return FormulaValue.Array(new ArrayValue(rows, columns, values, referents)
        {
            FullRows = Math.Max(overlay.FullRows, rows),
            FullColumns = Math.Max(overlay.FullColumns, columns),
            CountsOn = rest == ArrayRest.CountsOn,
        });

        FormulaValue ResultAt(int row, int column)
        {
            for (int i = 0; i < call.Length; i++)
            {
                call[i] = sources[i] is { } source
                    ? ElementOf(source, row, column, signature.KindAt(i, call.Length))
                    : element[i];
            }

            return Evaluator.InvokeOnce(definition, call, context);
        }

        // Below the last row read, what a function decides by stays the same, and so does the
        // argument it chooses. That may be the one ROW counts on in: IF(A:A="",ROW(A:A)).
        ArrayRest RestBelow()
        {
            ArrayRest common = ArrayRest.IsAlike;
            for (int lane = 0; lane < overlay.Lanes; lane++)
            {
                (int row, int column) = overlay.LastHeld(lane);
                CellValue held = FirstOf(ResultAt(row, column), context);
                CellValue next = FirstOf(
                    overlay.FullRows > overlay.Rows ? ResultAt(row + 1, column) : ResultAt(row, column + 1), context);
                ArrayRest one = held == next ? ArrayRest.IsAlike
                    : held.IsNumber && next.IsNumber && next.GetNumber() - held.GetNumber() == 1 ? ArrayRest.CountsOn
                    : ArrayRest.Differs;
                if (lane > 0 && one != common)
                    return ArrayRest.Differs;
                common = one;
            }

            return common == ArrayRest.CountsOn && !overlay.FitsInFull ? ArrayRest.Differs : common;
        }
    }

    /// <summary>
    /// What a function that takes an array whole gets to see of one whose elements are ranges.
    /// To most of them each is an error, while <c>SUM(OFFSET(A1,{0;1},0,3))</c> adds up the first
    /// cells: Excel has no better answer unless a function such as <c>SUBTOTAL</c> stands between.
    /// </summary>
    public static ArrayValue ReadRanges(ArrayValue array, RangeElements elements, EvalContext context)
    {
        if (array.Referents is not { } referents || elements == RangeElements.Errors)
            return array;

        var values = (CellValue[])array.Values.Clone();
        for (int i = 0; i < values.Length; i++)
        {
            if (referents[i] is not ReferenceValue range)
                continue;

            values[i] = elements switch
            {
                RangeElements.FirstCells => context.ReadCell(range.Sheet, range.FirstRow, range.FirstColumn),
                RangeElements.NotAvailable => CellValue.Error(ExcelError.NotAvailable),
                _ => CellValue.Blank,
            };
        }

        return new ArrayValue(array.Rows, array.Columns, values)
        {
            FullRows = array.FullRows,
            FullColumns = array.FullColumns,
        };
    }

    private static bool IsTakenApart(in FormulaValue value, ParameterKind kind) => value.Kind switch
    {
        FormulaValueKind.Array when value.AsArray.IsRange => kind.TakesRangesApart(),
        FormulaValueKind.Array => kind.TakesArraysApart(),
        FormulaValueKind.Reference => !value.AsReference.IsSingleCell && kind.TakesRangesApart(),
        _ => false,
    };

    private static bool IsMany(in FormulaValue value) =>
        value.IsArray || (value.IsReference && !value.AsReference.IsSingleCell);

    /// <summary>What is left of an answer to fall back on when each of several keys needs one.</summary>
    private static FormulaValue OneOf(in FormulaValue value) => value.Kind switch
    {
        FormulaValueKind.Reference => FormulaValue.Error(ExcelError.Value),
        FormulaValueKind.Array => Evaluator.FirstOf(value),
        _ => value,
    };

    /// <summary>
    /// The element at a position. Where <c>OFFSET</c> made an array of ranges, a function that
    /// works with ranges is handed the range itself: <c>SUBTOTAL(3,OFFSET(…))</c> counts each of
    /// them. To anything that asks for a value such an element has none, and what is no range
    /// is refused where a range belongs.
    /// </summary>
    private static FormulaValue ElementOf(ArrayValue source, int row, int column, ParameterKind kind)
    {
        if (kind is ParameterKind.Reference or ParameterKind.FirstCell or ParameterKind.Strict or ParameterKind.StrictFlag &&
            source.ReferenceAt(row, column) is { } reference)
        {
            return FormulaValue.Reference(reference);
        }

        if (source.LambdaAt(row, column) is { } lambda)
            return FormulaValue.Lambda(lambda);

        CellValue value = source.Broadcast(row, column);
        return kind == ParameterKind.Reference && !value.IsError
            ? FormulaValue.Error(ExcelError.Value)
            : FormulaValue.Scalar(value);
    }

    /// <summary>What an answer that is itself a range or an array contributes: its first value.</summary>
    private static CellValue FirstOf(in FormulaValue result, EvalContext context) =>
        result.Kind == FormulaValueKind.Reference
            ? context.ReadCell(result.AsReference.Sheet, result.AsReference.FirstRow, result.AsReference.FirstColumn)
            : Operators.Dereference(result, context);
}
