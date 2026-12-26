using System.Globalization;
using System.Text;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>ARRAYTOTEXT</c> and <c>VALUETOTEXT</c>: a value, or a whole array, written out as text.
/// </summary>
/// <remarks>
/// Two spellings each. The concise one reads like a list — <c>1, 2, 3</c>. The strict one is
/// what could be pasted back into the formula bar: text in quotes, the array in braces with
/// commas between columns and semicolons between rows. Excel takes those separators from the
/// machine's locale; here they are the invariant ones, like everything else a formula prints.
/// Checked against Excel on 84 cases.
/// </remarks>
internal static class ValueTextFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("ARRAYTOTEXT", 1, 2, ArrayToText, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("VALUETOTEXT", 1, 2, ValueToText, wantsRawReferences: true, acceptsErrors: true);
    }

    private static FormulaValue ArrayToText(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryGetStyle(context, args, out bool strict, out CellValue failure))
            return FormulaValue.Scalar(failure);

        FormulaValue source = args[0];
        bool single = source.Kind == FormulaValueKind.Scalar ||
            (source.Kind == FormulaValueKind.Reference && source.AsReference.IsSingleCell);
        if (single)
        {
            // One value on its own is not an array to describe: an error stays an error, and
            // an empty cell has nothing to say. Inside an array both are just elements.
            CellValue value = Operators.Dereference(source, context);
            if (value.IsError)
                return FormulaValue.Scalar(value);
            if (value.IsBlank)
                return FormulaValue.Error(ExcelError.Value);
        }

        if (!Operators.TryGetArray(source, context, out ArrayValue array))
            return FormulaValue.Error(ExcelError.Value);

        // Empty cells are written out as well, so that whole columns need more separators than
        // there is room for.
        if (array.FullCount - 1 > SheetLimits.MaxCellTextLength || array.Expanded() is not { } whole)
            return FormulaValue.Error(ExcelError.Calc);

        array = whole;
        var text = new StringBuilder();
        if (strict)
            text.Append('{');
        for (int row = 0; row < array.Rows; row++)
        {
            for (int column = 0; column < array.Columns; column++)
            {
                if (row > 0 || column > 0)
                    text.Append(strict ? (column == 0 ? ";" : ",") : ", ");
                LambdaValue? lambda = array.LambdaAt(row, column);
                Append(text, lambda is null ? array[row, column] : CellValue.Text(lambda.ToString()), strict, context);
            }

            if (text.Length > SheetLimits.MaxCellTextLength)
                return FormulaValue.Error(ExcelError.Calc);
        }

        if (strict)
            text.Append('}');
        return text.Length > SheetLimits.MaxCellTextLength
            ? FormulaValue.Error(ExcelError.Calc)
            : FormulaValue.Text(text.ToString());
    }

    private static FormulaValue ValueToText(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryGetStyle(context, args, out bool strict, out CellValue failure))
            return FormulaValue.Scalar(failure);

        FormulaValue source = args[0];
        bool whole = source.Kind == FormulaValueKind.Array ||
            (source.Kind == FormulaValueKind.Reference && !source.AsReference.IsSingleCell);
        if (source.IsLambda)
            return Describe(CellValue.Text(source.AsLambda.ToString()), strict, context);
        if (!whole)
            return Describe(Operators.Dereference(source, context), strict, context);

        // Over a range or an array the function answers element by element.
        if (!Operators.TryGetArray(source, context, out ArrayValue array))
            return FormulaValue.Error(ExcelError.Value);

        var values = new CellValue[array.Count];
        for (int i = 0; i < values.Length; i++)
        {
            CellValue value = array.Referents?[i] is LambdaValue lambda ? CellValue.Text(lambda.ToString()) : array.Values[i];
            values[i] = Describe(value, strict, context).AsScalar;
        }

        return FormulaValue.Array(new ArrayValue(array.Rows, array.Columns, values));
    }

    private static FormulaValue Describe(in CellValue value, bool strict, EvalContext context)
    {
        var text = new StringBuilder();
        Append(text, value, strict, context);
        return text.Length > SheetLimits.MaxCellTextLength
            ? FormulaValue.Error(ExcelError.Value)
            : FormulaValue.Text(text.ToString());
    }

    /// <summary>
    /// Reads the optional second argument: 0 for the concise spelling, 1 for the strict one.
    /// It is truncated like any number, and anything else is <c>#VALUE!</c>.
    /// </summary>
    private static bool TryGetStyle(
        EvalContext context, ReadOnlySpan<FormulaValue> args, out bool strict, out CellValue failure)
    {
        strict = false;
        failure = CellValue.Blank;
        if (args.Length < 2 || args[1].IsOmitted)
            return true;

        if (!Args.TryNumber(context, args[1], out double style, out failure))
            return false;

        style = Math.Truncate(style);
        if (style is not (0 or 1))
        {
            failure = CellValue.Error(ExcelError.Value);
            return false;
        }

        strict = style == 1;
        return true;
    }

    /// <summary>
    /// Writes one element. Between the two spellings text changes: strict puts it in quotes and
    /// doubles the quotes inside. So do the errors that came with dynamic arrays, which nothing
    /// can be typed for in a formula: strict writes <c>#N/A</c> but <c>"#CALC!"</c>. A number is
    /// written in full — fifteen digits, no exponent until twenty digits would not hold it.
    /// </summary>
    private static void Append(StringBuilder text, in CellValue value, bool strict, EvalContext context)
    {
        switch (value.Kind)
        {
            case CellValueKind.Blank:
                break;

            case CellValueKind.Text when strict:
                text.Append('"').Append(value.GetText().Replace("\"", "\"\"", StringComparison.Ordinal)).Append('"');
                break;

            case CellValueKind.Error when strict && value.GetError() > ExcelError.NotAvailable:
                text.Append('"').Append(Coercion.ToText(value, context.DateSystem)).Append('"');
                break;

            case CellValueKind.Number or CellValueKind.DateTime or CellValueKind.TimeSpan:
                text.Append(Number(value.ToSerialNumber(context.DateSystem)));
                break;

            default:
                text.Append(Coercion.ToText(value, context.DateSystem));
                break;
        }
    }

    private static string Number(double value)
    {
        if (value == 0)
            return "0";

        // Fifteen significant digits, as everywhere in Excel; past twenty places the plain
        // form gives way to an exponent, and so does a fraction too small to write out.
        string digits = FifteenDigits.Of(value).ToString("0.##############E+0", CultureInfo.InvariantCulture);
        int exponent = int.Parse(digits.AsSpan(digits.IndexOf('E', StringComparison.Ordinal) + 1), CultureInfo.InvariantCulture);
        if (exponent is >= 20 or < -20)
            return digits;

        decimal rounded = decimal.Parse(digits, NumberStyles.Float, CultureInfo.InvariantCulture);
        return rounded.ToString("0.#############################", CultureInfo.InvariantCulture);
    }
}
