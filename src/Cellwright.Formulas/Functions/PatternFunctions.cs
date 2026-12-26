using System.Diagnostics.CodeAnalysis;
using Cellwright.Formulas.Patterns;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions that take a regular expression: <c>REGEXTEST</c>, <c>REGEXEXTRACT</c> and
/// <c>REGEXREPLACE</c>. What a pattern means is told in <see cref="Pattern"/>.
/// </summary>
internal static class PatternFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("REGEXTEST", 2, 3, Test);
        builder.Add("REGEXEXTRACT", 2, 4, Extract);
        builder.Add("REGEXREPLACE", 3, 5, Replace);
    }

    /// <summary><c>REGEXTEST(text, pattern, [case_sensitivity])</c>.</summary>
    private static FormulaValue Test(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!TryPattern(context, args, caseIndex: 2, out Pattern? pattern, out CellValue error))
            return FormulaValue.Scalar(error);

        return pattern.Search(Args.Text(context, args[0]), context.CancellationToken).FindNext() switch
        {
            MatchOutcome.Found => FormulaValue.Boolean(true),
            MatchOutcome.NotFound => FormulaValue.Boolean(false),
            _ => FormulaValue.Error(ExcelError.Value),
        };
    }

    /// <summary>
    /// <c>REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity])</c>: the first match, all of
    /// them, or what the groups of the first one have taken.
    /// </summary>
    private static FormulaValue Extract(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double mode = 0;
        if (Args.IsGiven(args, 2) && !Args.TryNumber(context, args[2], out mode, out CellValue error))
            return FormulaValue.Scalar(error);
        if (!TryPattern(context, args, caseIndex: 3, out Pattern? pattern, out error))
            return FormulaValue.Scalar(error);

        mode = Math.Truncate(mode);
        bool isOfGroups = mode == 2;
        if (mode is not (0 or 1 or 2) || (isOfGroups && pattern.GroupCount == 0))
            return FormulaValue.Error(ExcelError.Value);

        string text = Args.Text(context, args[0]);
        PatternSearch search = pattern.Search(text, context.CancellationToken);
        PatternMatcher match = search.Match;
        List<CellValue> found = [];
        MatchOutcome outcome;
        while ((outcome = search.FindNext()) == MatchOutcome.Found)
        {
            if (isOfGroups)
                break;
            if (match.End < match.Start)
                return FormulaValue.Error(ExcelError.Value);
            found.Add(CellValue.Text(text[match.Start..match.End]));
            if (mode == 0)
                break;
        }

        if (outcome == MatchOutcome.GivenUp)
            return FormulaValue.Error(ExcelError.Value);
        for (int group = 1; group <= pattern.GroupCount && isOfGroups && outcome == MatchOutcome.Found; group++)
        {
            found.Add(match.TryGetGroup(group, out int start, out int end)
                ? CellValue.Text(text[start..end])
                : CellValue.Error(ExcelError.NotAvailable));
        }

        return found.Count switch
        {
            0 => FormulaValue.Error(ExcelError.NotAvailable),
            1 when mode == 0 => FormulaValue.Scalar(found[0]),
            _ => FormulaValue.Array(new ArrayValue(1, found.Count, [.. found])),
        };
    }

    /// <summary>
    /// <c>REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity])</c>. The replacement
    /// can speak of groups, and an occurrence is counted from the end if it is negative.
    /// </summary>
    /// <remarks>
    /// Excel lets a result through that is up to twice as long as a text can be, and breaks down when
    /// the formula goes on with it. Here it is the error that <c>CONCAT</c> has for one.
    /// </remarks>
    private static FormulaValue Replace(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        double occurrence = 0;
        if (Args.IsGiven(args, 3) && !Args.TryNumber(context, args[3], out occurrence, out CellValue error))
            return FormulaValue.Scalar(error);
        if (!TryPattern(context, args, caseIndex: 4, out Pattern? pattern, out error))
            return FormulaValue.Scalar(error);

        ReplaceOutcome outcome = pattern.Replace(
            Args.Text(context, args[0]), Args.Text(context, args[2]), Math.Truncate(occurrence),
            SheetLimits.MaxCellTextLength, context.CancellationToken, out string result);
        return outcome switch
        {
            ReplaceOutcome.TooLong => FormulaValue.Error(ExcelError.Calc),
            ReplaceOutcome.Done when !result.Contains('\0') => FormulaValue.Text(result),
            _ => FormulaValue.Error(ExcelError.Value),
        };
    }

    /// <summary>Reads the pattern, and the argument that is 1 where case does not matter.</summary>
    private static bool TryPattern(
        EvalContext context, ReadOnlySpan<FormulaValue> args, int caseIndex,
        [NotNullWhen(true)] out Pattern? pattern, out CellValue error)
    {
        pattern = null;
        double sensitivity = 0;
        if (Args.IsGiven(args, caseIndex) && !Args.TryNumber(context, args[caseIndex], out sensitivity, out error))
            return false;

        error = CellValue.Error(ExcelError.Value);
        sensitivity = Math.Truncate(sensitivity);
        if (sensitivity is not (0 or 1))
            return false;
        pattern = context.Patterns.Find(Args.Text(context, args[1]), ignoreCase: sensitivity == 1);
        return pattern is not null;
    }
}
