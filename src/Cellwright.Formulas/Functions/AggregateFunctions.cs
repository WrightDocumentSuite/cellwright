namespace Cellwright.Formulas.Functions;

/// <summary>
/// The dispatching aggregates (<c>SUBTOTAL</c>, <c>AGGREGATE</c>), the "A" variants that count
/// text and logicals, and the functions that inspect a cell's formula rather than its value.
/// Real workbooks lean on these heavily, which the corpus oracle made obvious.
/// </summary>
internal static class AggregateFunctions
{
    /// <summary>
    /// Function numbers shared by SUBTOTAL and AGGREGATE. SUBTOTAL stops at 11; the rest are
    /// AGGREGATE's own, and the last six take a second argument after the data.
    /// </summary>
    private static readonly string[] Dispatch =
    [
        "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT",
        "STDEV", "STDEVP", "SUM", "VAR", "VARP",
        "MEDIAN", "MODE", "LARGE", "SMALL", "PERCENTILE.INC", "QUARTILE.INC",
        "PERCENTILE.EXC", "QUARTILE.EXC",
    ];

    /// <summary>Highest function number SUBTOTAL accepts; AGGREGATE goes further.</summary>
    private const int SubtotalMaxCode = 11;

    /// <summary>
    /// The first function number with which AGGREGATE takes an array and a position in it. The
    /// ones before it take any number of ranges, and nothing but ranges.
    /// </summary>
    private const int FirstArrayCode = 14;

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add(
            "SUBTOTAL", 2, FunctionDefinition.Unlimited, Subtotal,
            wantsRawReferences: true, acceptsErrors: true, dependsOnVisibility: true);
        builder.Add(
            "AGGREGATE", 3, FunctionDefinition.Unlimited, Aggregate,
            wantsRawReferences: true, acceptsErrors: true, dependsOnVisibility: true);
        builder.Add("AVERAGEA", 1, FunctionDefinition.Unlimited, AverageOfAnything, wantsRawReferences: true);
        builder.Add("MAXA", 1, FunctionDefinition.Unlimited, (c, a) => ExtremeOfAnything(c, a, min: false), wantsRawReferences: true);
        builder.Add("MINA", 1, FunctionDefinition.Unlimited, (c, a) => ExtremeOfAnything(c, a, min: true), wantsRawReferences: true);
        builder.Add("FLOOR.MATH", 1, 3, (c, a) => MathStep(c, a, ceiling: false));
        builder.Add("CEILING.MATH", 1, 3, (c, a) => MathStep(c, a, ceiling: true));
        builder.Add("FLOOR.PRECISE", 1, 2, (c, a) => MathStep(c, a, ceiling: false));
        builder.Add("CEILING.PRECISE", 1, 2, (c, a) => MathStep(c, a, ceiling: true));
        builder.Add("ISO.CEILING", 1, 2, (c, a) => MathStep(c, a, ceiling: true));
        builder.Add("FORMULATEXT", 1, 1, FormulaText, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("ISFORMULA", 1, 1, IsFormula, wantsRawReferences: true, acceptsErrors: true);
    }

    /// <summary>
    /// <c>SUBTOTAL(code, …)</c> forwards to another aggregate. Codes above 100 skip rows
    /// hidden by hand; rows a filter hid are skipped by both code ranges, which is what makes
    /// SUBTOTAL(9, …) the total of what the user can see.
    /// </summary>
    private static FormulaValue Subtotal(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryInteger(context, args[0], out int code, out CellValue error))
            return FormulaValue.Scalar(error);

        bool skipHidden = code > 100;
        code = skipHidden ? code - 100 : code;
        if (code is < 1 or > SubtotalMaxCode)
            return FormulaValue.Error(ExcelError.Value);

        return OverRanges(context, code, args[1..], new Filter(false, skipHidden, true, SkipFiltered: true));
    }

    /// <summary>
    /// <c>AGGREGATE(code, options, …)</c> adds an options flag saying what to leave out:
    /// hidden rows, error values, nested aggregates, or nothing at all.
    /// </summary>
    private static FormulaValue Aggregate(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryInteger(context, args[0], out int code, out CellValue error) ||
            !Args.TryInteger(context, args[1], out int options, out error))
        {
            return FormulaValue.Scalar(error);
        }

        if (code < 1 || code > Dispatch.Length || options is < 0 or > 7)
            return FormulaValue.Error(ExcelError.Value);

        bool skipHidden = options is 1 or 3 or 5 or 7;
        var filter = new Filter(
            IgnoreErrors: options is 2 or 3 or 6 or 7,
            SkipHidden: skipHidden,
            IgnoreNested: options is >= 0 and <= 3,
            SkipFiltered: skipHidden);
        if (code < FirstArrayCode)
            return OverRanges(context, code, args[2..], filter);

        // An error handed in whole is the answer even when errors are to be left out, and a range
        // of ranges is no array.
        if (args.Length != 4 || args[2] is { IsArray: true, AsArray.References: not null })
            return FormulaValue.Error(ExcelError.Value);
        if (args[2].IsError)
            return args[2];
        if (args[3].IsError)
            return args[3];

        // The position comes from the cell of a range that lines up with the formula. Where that
        // cell holds an error, or there is none, Excel has the same answer.
        FormulaValue position = args[3];
        if (position.IsReference)
        {
            position = RangeReader.Intersect(position.AsReference, context);
            if (position.IsError)
                return FormulaValue.Error(ExcelError.Value);
        }

        return Forward(context, code, [Prepare(context, args[2], filter), position]);
    }

    /// <summary>
    /// What a dispatching aggregate leaves out of its arguments. Hiding a row by hand and
    /// hiding it with a filter are separate reasons: SUBTOTAL always drops the second kind,
    /// while the first kind only goes with the 101-111 codes.
    /// </summary>
    private readonly record struct Filter(bool IgnoreErrors, bool SkipHidden, bool IgnoreNested, bool SkipFiltered);

    /// <summary>
    /// Runs an aggregate that takes nothing but ranges, any number of them. A computed value or
    /// array has no rows that could be hidden, and Excel refuses it.
    /// </summary>
    private static FormulaValue OverRanges(EvalContext context, int code, ReadOnlySpan<FormulaValue> args, Filter filter)
    {
        var filtered = new FormulaValue[args.Length];
        for (int i = 0; i < args.Length; i++)
        {
            if (!args[i].IsReference && args[i] is not { IsArray: true, AsArray.IsRange: true })
                return args[i].IsError ? args[i] : FormulaValue.Error(ExcelError.Value);
            filtered[i] = Prepare(context, args[i], filter);
        }

        return Forward(context, code, filtered);
    }

    private static FormulaValue Forward(EvalContext context, int code, ReadOnlySpan<FormulaValue> args) =>
        FunctionRegistry.Resolve(Dispatch[code - 1])!.Handler(context, args);

    /// <summary>
    /// Materializes an argument for a dispatching aggregate. Cells that hold their own
    /// SUBTOTAL or AGGREGATE are dropped, which is how Excel keeps a grand total from counting
    /// the subtotals stacked above it; hidden rows and errors go the same way when asked for.
    /// </summary>
    private static FormulaValue Prepare(EvalContext context, in FormulaValue value, Filter filter)
    {
        if (value.Kind != FormulaValueKind.Reference)
            return value.IsArray && filter.IgnoreErrors ? WithoutErrors(context, value) : value;

        ReferenceValue reference = value.AsReference;
        var kept = new List<CellValue>();
        for (ReferenceValue? area = reference; area is not null; area = area.Next)
        {
            for (int row = area.FirstRow; row <= area.LastRow; row++)
            {
                if (IsSkippedRow(area.Sheet, row, filter))
                    continue;

                for (int column = area.FirstColumn; column <= area.LastColumn; column++)
                {
                    if (filter.IgnoreNested && IsNestedAggregate(area.Sheet, row, column))
                        continue;

                    CellValue cell = context.ReadCell(area.Sheet, row, column);
                    if (filter.IgnoreErrors && cell.IsError)
                        continue;
                    kept.Add(cell);
                }
            }
        }

        return FormulaValue.Array(new ArrayValue(1, kept.Count, [.. kept]) { IsRange = true });
    }

    /// <summary>
    /// Whether the row is left out. A hidden row inside the range of an active filter is
    /// treated as filtered away, because that is the only trace the file keeps of it.
    /// </summary>
    private static bool IsSkippedRow(Worksheet sheet, int row, Filter filter)
    {
        if (!filter.SkipHidden && !filter.SkipFiltered)
            return false;
        if (!sheet.Row(row).Hidden)
            return false;
        return filter.SkipHidden || sheet.IsFilteredAway(row);
    }

    private static bool IsNestedAggregate(Worksheet sheet, int row, int column) =>
        sheet.Formulas.Get(row, column) is { } formula && CallsAggregate(formula);

    /// <summary>
    /// Whether a formula calls <c>SUBTOTAL</c> or <c>AGGREGATE</c> anywhere, be it as a part of a
    /// larger expression or in a branch that is not taken: that is all Excel looks at.
    /// </summary>
    private static bool CallsAggregate(ReadOnlySpan<char> formula)
    {
        if (!formula.Contains("SUBTOTAL(", StringComparison.OrdinalIgnoreCase) &&
            !formula.Contains("AGGREGATE(", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        for (int i = 0; i < formula.Length; i++)
        {
            if (formula[i] is '"' or '\'')
            {
                // Text and the names of sheets. A doubled quote inside one reads as two of them.
                int length = formula[(i + 1)..].IndexOf(formula[i]);
                if (length < 0)
                    return false;
                i += length + 1;
                continue;
            }

            int end = i;
            while (end < formula.Length && (char.IsLetterOrDigit(formula[end]) || formula[end] is '_' or '.'))
                end++;
            if (end == i)
                continue;

            if (end < formula.Length && formula[end] == '(' &&
                formula[i..end] is var name &&
                (name.Equals("SUBTOTAL", StringComparison.OrdinalIgnoreCase) ||
                 name.Equals("AGGREGATE", StringComparison.OrdinalIgnoreCase) ||
                 name.Equals("_xlfn.AGGREGATE", StringComparison.OrdinalIgnoreCase)))
            {
                return true;
            }

            i = end - 1;
        }

        return false;
    }

    private static FormulaValue WithoutErrors(EvalContext context, in FormulaValue value)
    {
        var kept = new List<CellValue>();
        var items = new ArgumentValues(value, context);
        while (items.MoveNext())
        {
            if (items.Current.IsError)
                continue;
            if (items.Weight > ArrayValue.MaxCells - kept.Count)
                return FormulaValue.Error(ExcelError.Number);
            kept.AddRange(Enumerable.Repeat(items.Current, items.Weight));
        }

        return FormulaValue.Array(new ArrayValue(1, kept.Count, [.. kept]));
    }

    private static FormulaValue AverageOfAnything(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        Aggregates.Accumulator stats = Aggregates.CollectAnything(context, args, countsTextOfArrays: true);
        if (stats.Failed)
            return FormulaValue.Scalar(stats.Error);
        return stats.Count == 0
            ? FormulaValue.Error(ExcelError.DivisionByZero)
            : FormulaValue.Number(stats.Sum / stats.Count);
    }

    private static FormulaValue ExtremeOfAnything(EvalContext context, ReadOnlySpan<FormulaValue> args, bool min)
    {
        Aggregates.Accumulator stats = Aggregates.CollectAnything(context, args, countsTextOfArrays: false);
        if (stats.Failed)
            return FormulaValue.Scalar(stats.Error);
        return FormulaValue.Number(stats.Count == 0 ? 0 : min ? stats.Min : stats.Max);
    }

    /// <summary>
    /// <c>FLOOR.MATH</c> and <c>CEILING.MATH</c> default the step to one and, unlike the older
    /// pair, accept negative numbers by rounding toward or away from zero as asked.
    /// </summary>
    private static FormulaValue MathStep(EvalContext context, ReadOnlySpan<FormulaValue> args, bool ceiling)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error))
            return FormulaValue.Scalar(error);

        double significance = 1;
        if (Args.IsGiven(args, 1) && !Args.TryNumber(context, args[1], out significance, out error))
            return FormulaValue.Scalar(error);

        double mode = 0;
        if (Args.IsGiven(args, 2) && !Args.TryNumber(context, args[2], out mode, out error))
            return FormulaValue.Scalar(error);

        if (significance == 0 || number == 0)
            return FormulaValue.Number(0);

        significance = Math.Abs(significance);
        bool towardZero = number < 0 && mode != 0;
        double ratio = Args.NormalizeStepCount(number / significance);
        double rounded = ceiling
            ? towardZero ? Math.Floor(ratio) : Math.Ceiling(ratio)
            : towardZero ? Math.Ceiling(ratio) : Math.Floor(ratio);

        return FormulaValue.Number(rounded * significance);
    }

    private static FormulaValue FormulaText(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        PerCell(args[0], static formula => formula is null
            ? CellValue.Error(ExcelError.NotAvailable)
            : CellValue.Text(formula));

    private static FormulaValue IsFormula(EvalContext context, ReadOnlySpan<FormulaValue> args) =>
        PerCell(args[0], static formula => CellValue.Boolean(formula is not null));

    /// <summary>
    /// The formula of a cell as the formula bar shows it, or nothing where there is none. One that
    /// was entered with Ctrl+Shift+Enter is in braces, and is that of every cell it fills; the
    /// cells a formula of today spills into have none.
    /// </summary>
    private static string? FormulaIn(Worksheet sheet, int row, int column)
    {
        if (sheet.ArrayFormulas.Count > 0 && sheet.ArrayFormulas.FirstCellOver(new CellRef(row, column)) is { } first)
            return $"{{={sheet.Formulas.Get(first.Row, first.Column)}}}";

        return sheet.Formulas.Get(row, column) is { } formula ? "=" + formula : null;
    }

    /// <summary>What there is to say about the formula of every cell of a range, the first one of several.</summary>
    private static FormulaValue PerCell(in FormulaValue value, Func<string?, CellValue> answer)
    {
        if (!value.IsReference)
            return value.IsError ? value : FormulaValue.Error(ExcelError.Value);

        ReferenceValue range = value.AsReference.Alone;
        if (range.IsSingleCell)
            return FormulaValue.Scalar(answer(FormulaIn(range.Sheet, range.FirstRow, range.FirstColumn)));
        if ((long)range.RowCount * range.ColumnCount > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Value);

        var values = new CellValue[range.RowCount * range.ColumnCount];
        for (int row = range.FirstRow, at = 0; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                values[at++] = answer(FormulaIn(range.Sheet, row, column));
        }

        return FormulaValue.Array(new ArrayValue(range.RowCount, range.ColumnCount, values).CutFrom(range));
    }
}
