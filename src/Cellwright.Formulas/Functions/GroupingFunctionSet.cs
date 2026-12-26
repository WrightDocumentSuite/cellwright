using System.Diagnostics.CodeAnalysis;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions <c>GROUPBY</c> and <c>PIVOTBY</c> aggregate with. Beside each other, as in
/// <c>HSTACK(SUM,COUNT)</c>, they make columns, and one below the other they make rows. The next
/// row or column can have a heading for each.
/// </summary>
internal sealed class GroupingFunctionSet
{
    /// <summary>What a <c>LAMBDA</c> is called. Of several each has a number after it.</summary>
    private const string NameOfLambda = "CUSTOM";

    private GroupingFunctionSet(LambdaValue[] functions, CellValue[]? labels, bool isVertical)
    {
        Functions = functions;
        Labels = labels ?? (functions.Length > 1 ? NamesOf(functions) : null);
        IsVertical = isVertical;
    }

    public LambdaValue[] Functions { get; }

    /// <summary>What each is called in the table, unless there is one only and no heading for it.</summary>
    public CellValue[]? Labels { get; }

    /// <summary>Whether each has a row of its own.</summary>
    public bool IsVertical { get; }

    /// <summary>
    /// Whether a function is handed what it is relative to as well. It is if it cannot do with
    /// less than two arguments, like <c>PERCENTOF</c>.
    /// </summary>
    public static bool NeedsWhole(LambdaValue function) => !function.Takes(1);

    /// <summary>Reads the argument; there is no set if a part of it is no function that can be used.</summary>
    public static bool TryRead(in FormulaValue value, [NotNullWhen(true)] out GroupingFunctionSet? set)
    {
        set = null;
        if (value.IsLambda)
            set = new GroupingFunctionSet([value.AsLambda], null, isVertical: false);
        else if (value.IsArray)
            set = Read(value.AsArray);

        if (set is null || !Array.TrueForAll(set.Functions, static function => function.Takes(1) || function.Takes(2)))
            set = null;
        return set is not null;
    }

    private static GroupingFunctionSet? Read(ArrayValue array)
    {
        if (array.IsCut || array.LambdaAt(0, 0) is not { } first)
            return null;
        if (array.Count == 1)
            return new GroupingFunctionSet([first], null, isVertical: false);

        bool goesOn = array.Columns > 1 && array.LambdaAt(0, 1) is not null;
        bool goesDown = array.Rows > 1 && array.LambdaAt(1, 0) is not null;

        // A single function has its heading below or beside it, but it cannot have both.
        if (goesOn == goesDown && (goesOn || (array.Rows > 1 && array.Columns > 1)))
            return null;

        bool isVertical = goesDown || (!goesOn && array.Rows == 1);
        var functions = new LambdaValue[goesOn ? array.Columns : goesDown ? array.Rows : 1];
        CellValue[]? labels = (isVertical ? array.Columns : array.Rows) > 1 ? new CellValue[functions.Length] : null;
        for (int i = 0; i < functions.Length; i++)
        {
            (int row, int column) = isVertical ? (i, 0) : (0, i);
            if (array.LambdaAt(row, column) is not { } function)
                return null;

            functions[i] = function;
            if (labels is null)
                continue;
            (row, column) = isVertical ? (i, 1) : (1, i);
            labels[i] = array.LambdaAt(row, column) is null ? array[row, column] : CellValue.Error(ExcelError.Calc);
        }

        return new GroupingFunctionSet(functions, labels, isVertical);
    }

    private static CellValue[] NamesOf(LambdaValue[] functions)
    {
        int lambdas = functions.Count(static function => function.Function is null);
        int number = 0;
        return Array.ConvertAll(functions, function => CellValue.Text(
            function.Function?.Name ?? (lambdas == 1 ? NameOfLambda : FormattableString.Invariant($"{NameOfLambda}{++number}"))));
    }
}
