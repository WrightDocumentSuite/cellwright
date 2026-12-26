using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>
/// Implements the formula operators. Arithmetic on ranges and arrays broadcasts element by
/// element, which is what makes patterns like <c>SUMPRODUCT((A1:A9&gt;3)*(B1:B9))</c> work.
/// </summary>
internal static class Operators
{
    /// <summary>Applies a binary operator to two evaluated operands.</summary>
    /// <param name="code">The operator.</param>
    /// <param name="left">What stands before it.</param>
    /// <param name="right">What stands after it.</param>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="isLast">Whether a sum is the whole formula, which then clears what cancelling left over.</param>
    public static FormulaValue Binary(
        OpCode code, in FormulaValue left, in FormulaValue right, EvalContext context, bool isLast = false)
    {
        if (code is OpCode.Range or OpCode.Union or OpCode.Intersect)
            return ReferenceOperator(code, left, right);

        if (IsMultiValued(left) || IsMultiValued(right))
            return Broadcast(code, left, right, context, isLast);

        CellValue result = Scalar(code, Dereference(left, context), Dereference(right, context), context, isLast);
        return FormulaValue.Scalar(result);
    }

    /// <summary>Applies a prefix or postfix unary operator.</summary>
    public static FormulaValue Unary(OpCode code, in FormulaValue operand, EvalContext context)
    {
        if (IsMultiValued(operand))
            return BroadcastUnary(code, operand, context);

        // A plus leaves everything as it is, an empty cell included: ISBLANK(+A1) is true.
        CellValue value = Dereference(operand, context);
        if (value.IsError || code == OpCode.Plus)
            return FormulaValue.Scalar(value);

        CellValue number = Coercion.ToNumber(value, context.DateSystem);
        if (number.IsError)
            return FormulaValue.Scalar(number);

        double result = code switch
        {
            OpCode.Negate => -number.GetNumber(),
            _ => Precision.Divide(number.GetNumber(), 100),
        };

        return FormulaValue.Number(result);
    }

    /// <summary>Reduces a value to a single cell value, applying implicit intersection.</summary>
    public static CellValue Dereference(in FormulaValue value, EvalContext context) => value.Kind switch
    {
        FormulaValueKind.Scalar => value.AsScalar,
        FormulaValueKind.Reference => RangeReader.Intersect(value.AsReference, context),
        FormulaValueKind.Lambda => CellValue.Error(ExcelError.Value),
        _ => value.AsArray.Count > 0 ? value.AsArray.Values[0] : CellValue.Error(ExcelError.Value),
    };

    /// <summary>
    /// What a cell makes of the result of a formula. A function is <c>#VALUE!</c> to whatever
    /// computes with it, but a cell that is left with one shows <c>#CALC!</c>.
    /// </summary>
    public static FormulaValue ToShow(in FormulaValue value) => value.Kind switch
    {
        FormulaValueKind.Lambda => FormulaValue.Error(ExcelError.Calc),
        FormulaValueKind.Array => FormulaValue.Array(value.AsArray.ToShow()),
        _ => value,
    };

    private static CellValue Scalar(
        OpCode code, in CellValue left, in CellValue right, EvalContext context, bool isLast = false)
    {
        if (left.IsError)
            return left;

        // Text that is no number comes before an error behind it: ="x"+NA() is #VALUE!.
        bool computes = code != OpCode.Concat && code is < OpCode.Equal or > OpCode.GreaterOrEqual;
        if (computes)
            return Arithmetic(code, left, right, context, isLast);
        if (right.IsError)
            return right;

        if (code == OpCode.Concat)
            return Concat(left, right, context);

        return Compare(code, left, right, context);
    }

    private static CellValue Concat(in CellValue left, in CellValue right, EvalContext context) =>
        CellValue.Text(Join(Coercion.ToText(left, context.DateSystem), Coercion.ToText(right, context.DateSystem)));

    /// <summary>
    /// Puts two texts together. What a cell cannot hold is cut off without a word, unlike with
    /// <c>CONCAT</c> and <c>TEXTJOIN</c>.
    /// </summary>
    public static string Join(string left, string right) => left.Length + right.Length <= SheetLimits.MaxCellTextLength
        ? left + right
        : string.Concat(left, right.AsSpan(0, SheetLimits.MaxCellTextLength - left.Length));

    private static CellValue Compare(OpCode code, in CellValue left, in CellValue right, EvalContext context)
    {
        int order = Coercion.Compare(left, right, context.DateSystem);
        bool result = code switch
        {
            OpCode.Equal => order == 0,
            OpCode.NotEqual => order != 0,
            OpCode.Less => order < 0,
            OpCode.LessOrEqual => order <= 0,
            OpCode.Greater => order > 0,
            _ => order >= 0,
        };

        return CellValue.Boolean(result);
    }

    private static CellValue Arithmetic(
        OpCode code, in CellValue left, in CellValue right, EvalContext context, bool isLast)
    {
        CellValue a = Coercion.ToNumber(left, context.DateSystem);
        if (a.IsError)
            return a;
        CellValue b = Coercion.ToNumber(right, context.DateSystem);
        if (b.IsError)
            return b;

        double x = a.GetNumber();
        double y = b.GetNumber();
        switch (code)
        {
            case OpCode.Add:
                return Sum(x, Precision.Add(x, y), isLast);
            case OpCode.Subtract:
                return Sum(x, Precision.Add(x, -y), isLast);
            case OpCode.Multiply:
                return CellValue.Number(Precision.Settle(Precision.Multiply(x, y)));
            case OpCode.Divide:
                return Precision.IsLost(y) ? CellValue.Error(ExcelError.DivisionByZero) : CellValue.Number(Precision.Settle(Precision.Divide(x, y)));
            case OpCode.Power:
                return Precision.Power(x, y, isOperator: true);
            default:
                return CellValue.Error(ExcelError.Value);
        }
    }

    private static CellValue Sum(double left, double result, bool isLast) =>
        CellValue.Number(isLast ? Precision.Clear(left, result) : result);

    private static FormulaValue ReferenceOperator(OpCode code, in FormulaValue left, in FormulaValue right)
    {
        // An end of the range that is itself an error carries that error out, as it does through
        // every other operator: a range whose corner was deleted is #REF!, not a type mismatch.
        if (left.Kind == FormulaValueKind.Scalar && left.AsScalar.IsError)
            return left;
        if (right.Kind == FormulaValueKind.Scalar && right.AsScalar.IsError)
            return right;

        if (left.Kind != FormulaValueKind.Reference || right.Kind != FormulaValueKind.Reference)
            return FormulaValue.Error(ExcelError.Value);

        ReferenceValue a = left.AsReference;
        ReferenceValue b = right.AsReference;
        switch (code)
        {
            case OpCode.Union:
                return ReferenceEquals(a.Sheet, b.Sheet) && !a.SpansSheets && !b.SpansSheets
                    ? FormulaValue.Reference(ReferenceValue.Union(a, b))
                    : FormulaValue.Error(ExcelError.Value);

            case OpCode.Intersect:
                ReferenceValue? intersection = ReferenceValue.Intersect(a, b);
                return intersection is null
                    ? FormulaValue.Error(ExcelError.Null)
                    : FormulaValue.Reference(intersection);

            default:
                return ReferenceEquals(a.Sheet, b.Sheet) && !a.SpansSheets && !b.SpansSheets
                    ? FormulaValue.Reference(ReferenceValue.Cover(a, b))
                    : FormulaValue.Error(ExcelError.Value);
        }
    }

    private static bool IsMultiValued(in FormulaValue value) =>
        value.IsArray || (value.IsReference && !value.AsReference.IsSingleCell);

    private static FormulaValue Broadcast(
        OpCode code, in FormulaValue left, in FormulaValue right, EvalContext context, bool isLast)
    {
        if (!TryGetElements(left, context, out ArrayValue a, mayCountOn: true))
            return FormulaValue.Scalar(a.Values[0]);
        if (!TryGetElements(right, context, out ArrayValue b, mayCountOn: true))
            return FormulaValue.Scalar(b.Values[0]);

        ArrayOverlay overlay = ArrayOverlay.Of(a, b);
        ArrayRest rest = ArrayRest.IsAlike;
        if ((a.CountsOn || b.CountsOn) && !overlay.IsTooLarge)
        {
            rest = RestOf(code, a, b, overlay, context.DateSystem);
            if (rest == ArrayRest.Differs)
            {
                a = a.Counted();
                b = b.Counted();
                overlay = ArrayOverlay.Of(a, b);
            }
        }

        if (overlay.IsTooLarge)
            return FormulaValue.Error(ExcelError.Value);

        int rows = overlay.Rows;
        int columns = overlay.Columns;
        var values = new CellValue[rows * columns];
        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                values[(row * columns) + column] =
                    Scalar(code, a.Broadcast(row, column), b.Broadcast(row, column), context, isLast);
            }
        }

        return FormulaValue.Array(new ArrayValue(rows, columns, values)
        {
            FullRows = overlay.FullRows,
            FullColumns = overlay.FullColumns,
            CountsOn = rest == ArrayRest.CountsOn,
        });
    }

    /// <summary>
    /// What an operator makes of the rows below the last one read when <c>ROW</c> counts on there.
    /// Most formulas set them to nothing, as <c>(A:A&lt;&gt;"")*ROW(A:A)</c> does, and are spared a
    /// million of them.
    /// </summary>
    private static ArrayRest RestOf(
        OpCode code, ArrayValue left, ArrayValue right, in ArrayOverlay overlay, ExcelDateSystem dateSystem)
    {
        if (!overlay.IsCut)
            return ArrayRest.IsAlike;
        if (left.CountsOn && right.CountsOn)
            return ArrayRest.Differs;

        ArrayValue counting = left.CountsOn ? left : right;
        ArrayValue other = left.CountsOn ? right : left;
        ArrayRest rest = ArrayRest.IsAlike;
        for (int lane = 0; lane < overlay.Lanes; lane++)
        {
            (int row, int column) = overlay.LastHeld(lane);
            (int endRow, int endColumn) = overlay.LastOfAll(lane);
            ArrayRest next = RestOf(
                code, counting.Broadcast(row, column), counting.Broadcast(endRow, endColumn), other.Broadcast(row, column),
                left.CountsOn, dateSystem);
            if (lane > 0 && next != rest)
                return ArrayRest.Differs;
            rest = next;
        }

        return rest == ArrayRest.CountsOn && !overlay.FitsInFull ? ArrayRest.Differs : rest;
    }

    private static ArrayRest RestOf(
        OpCode code, in CellValue first, in CellValue last, in CellValue other, bool countsLeft, ExcelDateSystem dateSystem)
    {
        if (first.IsError || other.IsError)
            return ArrayRest.IsAlike;

        // A number that all of them are above or below compares alike with every one.
        if (code >= OpCode.Equal && code <= OpCode.GreaterOrEqual)
        {
            int order = Math.Sign(Coercion.Compare(first, other, dateSystem));
            return order != 0 && order == Math.Sign(Coercion.Compare(last, other, dateSystem))
                ? ArrayRest.IsAlike
                : ArrayRest.Differs;
        }

        if (code == OpCode.Concat)
            return ArrayRest.Differs;

        CellValue converted = Coercion.ToNumber(other, dateSystem);
        if (converted.IsError)
            return ArrayRest.IsAlike;

        double number = converted.GetNumber();
        bool isWhole = double.IsInteger(number) && Math.Abs(number) < 1e15;
        return code switch
        {
            OpCode.Add when isWhole => ArrayRest.CountsOn,
            OpCode.Subtract when isWhole && countsLeft => ArrayRest.CountsOn,
            OpCode.Multiply when number == 1 => ArrayRest.CountsOn,
            OpCode.Divide or OpCode.Power when number == 1 && countsLeft => ArrayRest.CountsOn,
            OpCode.Multiply or OpCode.Divide or OpCode.Power when number == 0 => ArrayRest.IsAlike,
            _ => ArrayRest.Differs,
        };
    }

    private static FormulaValue BroadcastUnary(OpCode code, in FormulaValue operand, EvalContext context)
    {
        if (!TryGetElements(operand, context, out ArrayValue source))
            return FormulaValue.Scalar(source.Values[0]);
        if (ArrayOverlay.Of(source).IsTooLarge)
            return FormulaValue.Error(ExcelError.Value);

        // A plus turns a range into its values and does nothing to them, not even to the ranges
        // that OFFSET returns.
        CellValue[] values = source.Values;
        if (code != OpCode.Plus)
        {
            values = new CellValue[source.Count];
            for (int i = 0; i < values.Length; i++)
                values[i] = Unary(code, FormulaValue.Scalar(source.Values[i]), context).AsScalar;
        }

        return FormulaValue.Array(new ArrayValue(
            source.Rows, source.Columns, values, code == OpCode.Plus ? source.Referents : null)
        {
            FullRows = source.FullRows,
            FullColumns = source.FullColumns,
        });
    }

    /// <summary>
    /// Materializes a value to go through its elements. The last row of whole columns stands for
    /// all the rest, which is for the caller to consider. Of what cannot be read, such as several
    /// areas at once, <paramref name="array"/> holds the error.
    /// </summary>
    /// <param name="value">What to read.</param>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="array">The elements.</param>
    /// <param name="mayCountOn">Whether the caller also considers <see cref="ArrayValue.CountsOn"/>.</param>
    public static bool TryGetElements(
        in FormulaValue value, EvalContext context, out ArrayValue array, bool mayCountOn = false)
    {
        switch (value.Kind)
        {
            case FormulaValueKind.Array:
                array = mayCountOn ? value.AsArray : value.AsArray.Counted();
                return true;

            case FormulaValueKind.Reference:
                CachedRange? source = RangeReader.Materialize(value.AsReference, context);
                array = source?.Array.CutFrom(value.AsReference) ??
                    ArrayValue.Single(CellValue.Error(value.AsReference.ErrorAsValue));
                return source is not null;

            case FormulaValueKind.Lambda:
                array = ArrayValue.Single(value.AsLambda);
                return true;

            default:
                array = ArrayValue.Single(Dereference(value, context));
                return true;
        }
    }

    /// <summary>
    /// Materializes a value for a function that takes the array as it finds it. What was computed
    /// from whole columns comes with every row written out. Of whole columns themselves nothing
    /// but empty cells is left out, which such functions pass over anyway.
    /// </summary>
    public static bool TryGetArray(in FormulaValue value, EvalContext context, out ArrayValue array)
    {
        if (!TryGetElements(value, context, out array))
            return false;
        if (!value.IsArray || array.IsRange)
            return true;

        ArrayValue? expanded = array.Expanded();
        array = expanded ?? ArrayValue.Single(CellValue.Error(ExcelError.Value));
        return expanded is not null;
    }

    /// <summary>
    /// As <see cref="TryGetArray"/> for two arrays that are gone through side by side. Whole
    /// columns of two sheets are equally long, however far each of them is in use. A row and a
    /// column of the same length go together in reading order.
    /// </summary>
    public static bool TryGetArrays(
        in FormulaValue left, in FormulaValue right, EvalContext context, out ArrayValue first, out ArrayValue second)
    {
        second = first = ArrayValue.Single(CellValue.Error(ExcelError.Value));
        if (!TryGetArray(left, context, out first) || !TryGetArray(right, context, out second))
            return false;

        if (first.FullRows == second.FullRows && first.FullColumns == second.FullColumns)
        {
            int rows = Math.Max(first.Rows, second.Rows);
            int columns = Math.Max(first.Columns, second.Columns);
            first = first.PaddedTo(rows, columns);
            second = second.PaddedTo(rows, columns);
        }
        else if (first.FullCount == second.FullCount)
        {
            if (first.Expanded() is not { } left1 || second.Expanded() is not { } right1)
                return false;
            (first, second) = (left1, right1);
        }

        return true;
    }
}
