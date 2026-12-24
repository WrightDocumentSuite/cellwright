namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions that take a text apart where a delimiter is: <c>TEXTBEFORE</c>,
/// <c>TEXTAFTER</c> and <c>TEXTSPLIT</c>.
/// </summary>
/// <remarks>
/// Several delimiters are written as an array and belong together, so the first of them to be
/// found counts. An error among them comes after those of all the other arguments, but before
/// whatever is wrong with a number that says how to search.
/// </remarks>
internal static class TextSplitFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("TEXTBEFORE", 2, 6, (c, a) => Extract(c, a, before: true), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("TEXTAFTER", 2, 6, (c, a) => Extract(c, a, before: false), wantsRawReferences: true, acceptsErrors: true);
        builder.Add("TEXTSPLIT", 2, 6, Split, wantsRawReferences: true, acceptsErrors: true);
    }

    /// <summary>
    /// <c>TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])</c>
    /// and its counterpart. A negative instance is counted from the end of the text.
    /// </summary>
    private static FormulaValue Extract(EvalContext context, ReadOnlySpan<FormulaValue> args, bool before)
    {
        double instance = 1;
        double mode = 0;
        double end = 0;
        if (!TryText(context, args[0], out string text, out CellValue error) ||
            !TrySingle(args[1], out error) ||
            !TryOption(context, args, 2, ref instance, out error) ||
            !TryOption(context, args, 3, ref mode, out error) ||
            !TryOption(context, args, 4, ref end, out error) ||
            !TryDelimiters(context, args[1], out List<string> delimiters, out error))
        {
            return FormulaValue.Scalar(error);
        }

        instance = Math.Floor(instance);
        mode = Math.Truncate(mode);
        end = Math.Truncate(end);
        if (instance == 0 || mode is not (0 or 1) || end is not (0 or 1))
            return FormulaValue.Error(ExcelError.Value);

        // An empty delimiter is found at once, at the end the search begins from.
        bool fromEnd = instance < 0;
        int shortest = delimiters.Min(static delimiter => delimiter.Length);
        if (shortest == 0)
            return FormulaValue.Text(before == fromEnd ? text : "");

        // Asking for an instance of what the text has no room for is a mistake. Not asking for one
        // only finds nothing.
        bool isGiven = Args.IsGiven(args, 2);
        if (isGiven && Math.Abs(instance) > text.Length)
            return FormulaValue.Error(ExcelError.Value);
        if (shortest > text.Length)
            return isGiven ? FormulaValue.Error(ExcelError.Value) : NotFound(context, args);

        List<Match> matches = MatchesOf(text, delimiters, ComparisonFor(mode), fromEnd);
        int place = (int)Math.Abs(instance);
        if (place <= matches.Count)
        {
            Match match = matches[place - 1];
            return FormulaValue.Text(before ? text[..match.Start] : text[match.End..]);
        }

        // With match_end the end of the text is one more delimiter.
        return end == 1 && place == matches.Count + 1
            ? FormulaValue.Text(before == fromEnd ? "" : text)
            : NotFound(context, args);
    }

    /// <summary>What the last argument has to say about nothing being found, which comes out as text.</summary>
    private static FormulaValue NotFound(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.IsGiven(args, 5))
            return FormulaValue.Error(ExcelError.NotAvailable);
        return TryText(context, args[5], out string text, out CellValue error)
            ? FormulaValue.Text(text)
            : FormulaValue.Scalar(error);
    }

    /// <summary>
    /// <c>TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])</c>.
    /// Where a delimiter for columns and one for rows are found at the same place, it is the one
    /// for columns.
    /// </summary>
    private static FormulaValue Split(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        bool ignoresEmpty = false;
        double mode = 0;
        List<string> columnDelimiters = [];
        List<string> rowDelimiters = [];
        if (!TryText(context, args[0], out string text, out CellValue error) ||
            !TrySingle(args[1], out error) ||
            (args.Length > 2 && !TrySingle(args[2], out error)) ||
            (Args.IsGiven(args, 3) && !Args.TryBoolean(context, args[3], out ignoresEmpty, out error)) ||
            !TryOption(context, args, 4, ref mode, out error) ||
            (Args.IsGiven(args, 1) && !TryDelimiters(context, args[1], out columnDelimiters, out error)) ||
            (Args.IsGiven(args, 2) && !TryDelimiters(context, args[2], out rowDelimiters, out error)))
        {
            return FormulaValue.Scalar(error);
        }

        CellValue pad = CellValue.Error(ExcelError.NotAvailable);
        if (Args.IsGiven(args, 5))
        {
            if (args[5].IsArray || (args[5].IsReference && !args[5].AsReference.IsSingleCell))
                return FormulaValue.Error(ExcelError.Value);
            pad = Operators.Dereference(args[5], context);
        }

        mode = Math.Truncate(mode);
        if (text.Length == 0 || columnDelimiters.Count + rowDelimiters.Count == 0 ||
            columnDelimiters.Contains("") || rowDelimiters.Contains("") || mode is not (0 or 1))
        {
            return FormulaValue.Error(ExcelError.Value);
        }

        List<List<string>> rows = PartsOf(text, columnDelimiters, rowDelimiters, ComparisonFor(mode), ignoresEmpty);
        if (rows.Count == 0)
            return FormulaValue.Error(ExcelError.Calc);

        int columns = rows.Max(static row => row.Count);
        if ((long)rows.Count * columns > ArrayValue.MaxCells)
            return FormulaValue.Error(ExcelError.Value);

        var values = new CellValue[rows.Count * columns];
        for (int i = 0; i < values.Length; i++)
        {
            List<string> row = rows[i / columns];
            values[i] = i % columns < row.Count ? CellValue.Text(row[i % columns]) : pad;
        }

        return FormulaValue.Array(new ArrayValue(rows.Count, columns, values));
    }

    private static List<List<string>> PartsOf(
        string text, List<string> columnDelimiters, List<string> rowDelimiters, StringComparison comparison, bool ignoresEmpty)
    {
        var rows = new List<List<string>>();
        var row = new List<string>();
        int start = 0;
        int at = 0;
        while (at < text.Length)
        {
            int length = LengthAt(text, at, columnDelimiters, comparison);
            bool endsRow = length == 0;
            if (endsRow)
                length = LengthAt(text, at, rowDelimiters, comparison);
            if (length == 0)
            {
                at++;
                continue;
            }

            EndPart(endsRow);
            at += length;
            start = at;
        }

        EndPart(endsRow: true);
        return rows;

        void EndPart(bool endsRow)
        {
            if (at > start || !ignoresEmpty)
                row.Add(text[start..at]);
            if (!endsRow)
                return;

            if (row.Count > 0)
                rows.Add(row);
            row = [];
        }
    }

    /// <summary>
    /// The places where one of the delimiters is, from the left or from the right. None of them
    /// begins inside the one before, and of several that begin at the same place it is the longest.
    /// </summary>
    private static List<Match> MatchesOf(string text, List<string> delimiters, StringComparison comparison, bool fromEnd)
    {
        var matches = new List<Match>();
        int step = fromEnd ? -1 : 1;
        for (int at = fromEnd ? text.Length - 1 : 0; at >= 0 && at < text.Length;)
        {
            int length = LengthAt(text, at, delimiters, comparison);
            if (length > 0)
                matches.Add(new Match(at, at + length));
            at += step * Math.Max(length, 1);
        }

        return matches;
    }

    /// <summary>The length of the longest delimiter that is at a place of the text, zero without one.</summary>
    private static int LengthAt(string text, int at, List<string> delimiters, StringComparison comparison)
    {
        int length = 0;
        foreach (string delimiter in delimiters)
        {
            if (delimiter.Length > length && text.AsSpan(at).StartsWith(delimiter, comparison))
                length = delimiter.Length;
        }

        return length;
    }

    private static StringComparison ComparisonFor(double mode) =>
        mode == 1 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

    private static bool TryText(EvalContext context, in FormulaValue argument, out string text, out CellValue error)
    {
        error = Operators.Dereference(argument, context);
        text = error.IsError ? "" : Coercion.ToText(error, context.DateSystem);
        return !error.IsError;
    }

    /// <summary>Reads a number that may be left out, which keeps what it is without one.</summary>
    private static bool TryOption(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int index, ref double option, out CellValue error)
    {
        error = CellValue.Blank;
        if (!Args.IsGiven(args, index))
            return true;

        bool isNumber = Args.TryNumber(context, args[index], out double number, out error);
        option = number;
        return isNumber;
    }

    /// <summary>Whether an argument is no error itself, as opposed to one that has an error in it.</summary>
    private static bool TrySingle(in FormulaValue argument, out CellValue error)
    {
        error = argument.IsError ? argument.AsScalar : CellValue.Blank;
        return !argument.IsError;
    }

    private static bool TryDelimiters(
        EvalContext context, in FormulaValue argument, out List<string> delimiters, out CellValue error)
    {
        delimiters = [];
        error = CellValue.Blank;
        foreach (CellValue value in new ArgumentValues(argument, context))
        {
            if (value.IsError)
            {
                error = value;
                return false;
            }

            delimiters.Add(Coercion.ToText(value, context.DateSystem));
        }

        return true;
    }

    /// <summary>Where a delimiter was found.</summary>
    private readonly record struct Match(int Start, int End);
}
