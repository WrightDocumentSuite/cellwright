using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions that search a row or a column: <c>VLOOKUP</c>, <c>MATCH</c>, <c>XLOOKUP</c> and
/// the elder <c>LOOKUP</c>. How they search is in <see cref="LookupSearch"/>; here is what each of
/// them accepts and what it answers with.
/// </summary>
internal static class LookupFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("VLOOKUP", 3, 4, (c, a) => TableLookup(c, a, vertical: true), wantsRawReferences: true);
        builder.Add("HLOOKUP", 3, 4, (c, a) => TableLookup(c, a, vertical: false), wantsRawReferences: true);
        builder.Add("LOOKUP", 2, 3, Lookup, wantsRawReferences: true);
        builder.Add("MATCH", 2, 3, Match, wantsRawReferences: true);
        builder.Add("XLOOKUP", 3, 6, XLookup, wantsRawReferences: true, acceptsErrors: true);
        builder.Add("XMATCH", 2, 4, XMatch, wantsRawReferences: true);
    }

    /// <summary>
    /// <c>VLOOKUP(key, table, position, [approximate])</c>. The position is the one argument the
    /// function goes through by itself: <c>VLOOKUP("x",A1:C9,{2,3},0)</c> searches once and
    /// answers with two cells of the line it found.
    /// </summary>
    private static FormulaValue TableLookup(EvalContext context, ReadOnlySpan<FormulaValue> args, bool vertical)
    {
        if (!TryGetKey(context, args[0], out CellValue key))
            return FormulaValue.Scalar(key);

        // A position written into the formula has to be a number whether or not there is a line
        // to take it from. One read from a cell or an array is only looked at afterwards.
        CellValue error = CellValue.Blank;
        double position = 0;
        if (args[2].IsScalar && !Args.TryNumber(context, args[2], out position, out error))
            return FormulaValue.Scalar(error);

        bool approximate = true;
        if (args.Length > 3 && !Args.TryBoolean(context, args[3], out approximate, out error))
            return FormulaValue.Scalar(error);

        var table = new LookupArea(args[1]);
        if (args[1].IsScalar)
            return FormulaValue.Error(ExcelError.NotAvailable);

        LookupAxis axis = vertical ? LookupAxis.FirstColumn : LookupAxis.FirstRow;
        int found = approximate
            ? LookupSearch.NotAbove(table.Line(axis, context, out _), key, context.DateSystem)
            : FindEqual(context, table, axis, key, wildcards: true, asWords: false, backwards: false);
        if (found < 0)
            return FormulaValue.Error(ExcelError.NotAvailable);

        if (args[2].IsScalar)
        {
            CellAcross(context, table, vertical, found, position, out CellValue single);
            return FormulaValue.Scalar(single);
        }

        if (!Operators.TryGetElements(args[2], context, out ArrayValue positions))
            return FormulaValue.Scalar(positions.Values[0]);

        // One position that leads nowhere spoils the rest, and so does one that is not a number.
        // A formula entered with Ctrl+Shift+Enter keeps what the other positions lead to.
        bool spoilsAll = context.Reading != FormulaReading.ArrayEntered;
        var values = new CellValue[positions.Count];
        for (int i = 0; i < values.Length; i++)
        {
            CellValue at = positions.Referents?[i] is ReferenceValue cell
                ? context.ReadCell(cell.Sheet, cell.FirstRow, cell.FirstColumn)
                : positions.Values[i];
            CellValue number = Coercion.ToNumber(at, context.DateSystem);
            if (!CellAcross(context, table, vertical, found,
                    number.IsError ? double.PositiveInfinity : number.GetNumber(), out values[i]) && spoilsAll)
            {
                return FormulaValue.Scalar(values[i]);
            }
        }

        return args[2] is { IsReference: true, AsReference.IsSingleCell: true }
            ? FormulaValue.Scalar(values[0])
            : FormulaValue.Array(new ArrayValue(positions.Rows, positions.Columns, values));
    }

    /// <summary>The cell of the found line at a position counted from one, or why there is none.</summary>
    private static bool CellAcross(
        EvalContext context, in LookupArea table, bool vertical, int found, double position, out CellValue value)
    {
        position = Args.ToPosition(position);
        if (position < 1 || position > (vertical ? table.Columns : table.Rows))
        {
            value = CellValue.Error(position is < 1 and >= int.MinValue ? ExcelError.Value : ExcelError.Reference);
            return false;
        }

        int across = (int)position - 1;
        value = vertical ? table.At(found, across, context) : table.At(across, found, context);
        return true;
    }

    /// <summary><c>MATCH(key, line, [type])</c>, whose type counts by its sign alone.</summary>
    private static FormulaValue Match(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryGetKey(context, args[0], out CellValue key))
            return FormulaValue.Scalar(key);

        // A cell without a number for the type, or a range without a cell in line with the
        // formula, is #REF! whatever is wrong with it.
        double type = 1;
        if (args.Length > 2 && !Args.TryNumber(context, args[2], out type, out CellValue error))
            return args[2].IsReference ? FormulaValue.Error(ExcelError.Reference) : FormulaValue.Scalar(error);

        var area = new LookupArea(args[1]);
        if (args[1].IsScalar || !area.IsLine)
            return FormulaValue.Error(ExcelError.NotAvailable);

        return PositionOf(type switch
        {
            0 => FindEqual(context, area, area.Axis, key, wildcards: true, asWords: false, backwards: false),
            > 0 => LookupSearch.NotAbove(area.Line(area.Axis, context, out _), key, context.DateSystem),
            _ => LookupSearch.NotBelow(area.Line(area.Axis, context, out _), key, context.DateSystem),
        });
    }

    /// <summary>
    /// <c>LOOKUP(key, line, [results])</c> searches one row or column and answers from another;
    /// <c>LOOKUP(key, table)</c> answers from the last one of the table. What it searches is the
    /// first row when there are more columns than rows, and the first column otherwise.
    /// </summary>
    private static FormulaValue Lookup(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryGetKey(context, args[0], out CellValue key))
            return FormulaValue.Scalar(key);
        if (args.Length > 2 && args[2].IsOmitted)
            return FormulaValue.Error(ExcelError.Value);

        var table = new LookupArea(args[1]);
        bool wide = table.Columns > table.Rows;
        LookupLine line = table.Line(wide ? LookupAxis.FirstRow : LookupAxis.FirstColumn, context, out _);
        int found = LookupSearch.NotAbove(line, key, context.DateSystem);
        if (found < 0)
            return FormulaValue.Error(ExcelError.NotAvailable);
        if (args.Length > 2)
            return ResultAt(context, args[2], found);

        return FormulaValue.Scalar(wide
            ? table.At(table.Rows - 1, found, context)
            : table.At(found, table.Columns - 1, context));
    }

    /// <summary>
    /// The value of the results at a position. A range that is too short is read past its end:
    /// to the right when it is a row or a single cell, down when it is a column.
    /// </summary>
    private static FormulaValue ResultAt(EvalContext context, in FormulaValue argument, int found)
    {
        var results = new LookupArea(argument);
        if (!results.IsLine)
            return FormulaValue.Error(ExcelError.NotAvailable);

        bool row = results.Rows == 1;
        if (!argument.IsReference)
        {
            return found < (row ? results.Columns : results.Rows)
                ? FormulaValue.Scalar(row ? results.At(0, found, context) : results.At(found, 0, context))
                : FormulaValue.Error(ExcelError.NotAvailable);
        }

        ReferenceValue range = argument.AsReference;
        return SheetLimits.IsValidRow(range.FirstRow + (row ? 0 : found)) &&
            SheetLimits.IsValidColumn(range.FirstColumn + (row ? found : 0))
                ? FormulaValue.Scalar(row ? results.At(0, found, context) : results.At(found, 0, context))
                : FormulaValue.Blank;
    }

    /// <summary>
    /// <c>XLOOKUP(key, line, results, [otherwise], [match], [search])</c>. It answers with the
    /// whole row or column of the results, and with a reference to it when they are a range:
    /// <c>SUM(XLOOKUP(…):XLOOKUP(…))</c> adds up what lies between two finds.
    /// </summary>
    private static FormulaValue XLookup(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        bool isFunction = args[0].IsLambda;
        if (!TryGetKey(context, args[0], out CellValue key, findsBlanks: true) && !isFunction)
            return FormulaValue.Scalar(key);

        // An error to answer with is only an answer once nothing was found.
        for (int i = 1; i < args.Length; i++)
        {
            if (i != 3 && args[i].IsError)
                return args[i];
        }

        if (!TryGetModes(context, args.Length > 4 ? args[4..] : [], out int match, out int search, out CellValue error))
            return FormulaValue.Scalar(error);

        var line = new LookupArea(args[1]);
        var results = new LookupArea(args[2]);
        bool vertical = line.Columns == 1 && results.Rows == line.Rows;
        if (!vertical && (line.Rows != 1 || results.Columns != line.Columns))
            return FormulaValue.Error(ExcelError.Value);

        // A function is not equal to anything there is to search.
        int found = -1;
        if (!isFunction && !TryFind(context, line, key, match, search, out found))
            return FormulaValue.Error(ExcelError.Value);
        if (found >= 0)
            return results.LineAt(found, row: vertical);
        return args.Length > 3 && !args[3].IsOmitted ? args[3] : FormulaValue.Error(ExcelError.NotAvailable);
    }

    /// <summary><c>XMATCH(key, line, [match], [search])</c>.</summary>
    private static FormulaValue XMatch(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryGetKey(context, args[0], out CellValue key, findsBlanks: true))
            return FormulaValue.Scalar(key);
        if (!TryGetModes(context, args[2..], out int match, out int search, out CellValue error))
            return FormulaValue.Scalar(error);

        var line = new LookupArea(args[1]);
        return line.IsLine && TryFind(context, line, key, match, search, out int found)
            ? PositionOf(found)
            : FormulaValue.Error(ExcelError.Value);
    }

    /// <summary>
    /// Reads what to match and in which order to search. Both are rounded down, and an empty
    /// cell for the second is a zero, which is not an order there is.
    /// </summary>
    private static bool TryGetModes(
        EvalContext context, ReadOnlySpan<FormulaValue> args, out int match, out int search, out CellValue error)
    {
        double matching = 0;
        double searching = 1;
        match = search = 0;
        error = CellValue.Blank;
        if ((args.Length > 0 && !Args.TryNumber(context, args[0], out matching, out error)) ||
            (args.Length > 1 && !args[1].IsOmitted && !Args.TryNumber(context, args[1], out searching, out error)))
        {
            return false;
        }

        matching = Math.Floor(matching);
        searching = Math.Floor(searching);
        bool halves = searching is 2 or -2;
        if (matching is < -1 or > 3 || !(halves || searching is 1 or -1) || (halves && matching >= 2))
        {
            error = CellValue.Error(ExcelError.Value);
            return false;
        }

        match = (int)matching;
        search = (int)searching;
        return true;
    }

    /// <summary>
    /// Searches as the modes say. Only the search for a regular expression can fail: the key may be
    /// none, or its search in a text may take too long.
    /// </summary>
    private static bool TryFind(
        EvalContext context, in LookupArea line, in CellValue key, int match, int search, out int found)
    {
        if (match != 3)
        {
            found = Find(context, line, key, match, search);
            return true;
        }

        found = -1;
        return context.Patterns.Find(Coercion.ToText(key, context.DateSystem), ignoreCase: false) is { } pattern &&
            LookupSearch.TryMatch(
                line.Line(line.Axis, context, out _), pattern, backwards: search < 0, context.DateSystem,
                context.CancellationToken, out found);
    }

    private static int Find(EvalContext context, in LookupArea line, in CellValue key, int match, int search)
    {
        bool backwards = search < 0;
        if (search is 2 or -2)
        {
            return LookupSearch.Halving(
                line.Line(line.Axis, context, out _), key, match, descending: backwards, context.DateSystem);
        }

        return match is 0 or 2
            ? FindEqual(context, line, line.Axis, key, wildcards: match == 2, asWords: match == 0, backwards)
            : LookupSearch.Nearest(line.Line(line.Axis, context, out _), key, match, backwards, context.DateSystem);
    }

    /// <summary>
    /// Exact match: answered from the range's hash index when there is one, otherwise by going
    /// through the line. The index holds only what it can find faithfully, so both always agree.
    /// </summary>
    private static int FindEqual(
        EvalContext context, in LookupArea area, LookupAxis axis, in CellValue key, bool wildcards, bool asWords, bool backwards)
    {
        LookupLine line = area.Line(axis, context, out CachedRange? source);
        if (!backwards && source is { IsRetained: true } && LookupIndex.CanSearch(key) &&
            !(wildcards && key.IsText && Wildcard.IsPattern(key.GetText())) &&
            source.GetIndex(axis, context.DateSystem) is { } index)
        {
            return index.TryFind(key, asWords, context.DateSystem, out int position) ? position : -1;
        }

        return LookupSearch.Equal(line, key, wildcards, asWords, backwards, context.DateSystem);
    }

    /// <summary>
    /// Reads the value to look for. These functions take their arguments as references, so an
    /// error in the referenced cell is not stopped by the evaluator the way a literal one is.
    /// Excel answers with the error itself: <c>XLOOKUP</c> of a <c>#SPILL!</c> cell is <c>#SPILL!</c>.
    /// </summary>
    /// <param name="context">Where the formula runs.</param>
    /// <param name="argument">The argument holding the value.</param>
    /// <param name="key">The value to look for, or the error to answer with.</param>
    /// <param name="findsBlanks">
    /// Whether an empty key finds an empty cell. To the functions before <c>XLOOKUP</c> it is a zero.
    /// </param>
    private static bool TryGetKey(
        EvalContext context, in FormulaValue argument, out CellValue key, bool findsBlanks = false)
    {
        key = Operators.Dereference(argument, context);
        if (key.IsBlank && !findsBlanks)
            key = CellValue.Number(0);
        return !key.IsError;
    }

    private static FormulaValue PositionOf(int found) =>
        found < 0 ? FormulaValue.Error(ExcelError.NotAvailable) : FormulaValue.Number(found + 1);
}
