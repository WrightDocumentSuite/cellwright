using Cellwright.Model;
using Cellwright.Xls.Formulas;

namespace Cellwright.Xls.Reading;

/// <summary>
/// Turns the workbook's Lbl records into defined names. Some of them are not names a person
/// wrote. <c>_FilterDatabase</c> is how the format states a setting that the model keeps
/// elsewhere, and a function the format has no number for is called by a name that stands for
/// nothing.
/// </summary>
internal static class DefinedNameLoader
{
    /// <summary>Applies every name to the workbook.</summary>
    public static void Apply(Workbook workbook, XlsGlobals globals, PtgDecoder decoder, Action<WorkbookWarning> warn)
    {
        // The name's sheet index counts the sheets the file declares, including the chart and
        // macro ones the loader skipped, so the two orders have to be reconciled.
        int[] sheetMap = BuildSheetMap(workbook, globals);
        decoder.Books = globals.SupBooks;

        foreach (XlsDefinedName name in globals.Names)
        {
            if (IsPlaceholder(name))
                continue;

            string? refersTo = decoder.Decode(name.Tokens, name.Constants, new CellRef(1, 1), FormulaHome.Name);
            if (refersTo is null)
            {
                warn(new WorkbookWarning(
                    "UndecodedName",
                    $"Defined name '{name.Name}' refers to something this library cannot render and was dropped."));
                continue;
            }

            Worksheet? scope = ResolveScope(workbook, sheetMap, name.SheetIndex);
            if (name.SheetIndex > 0 && scope is null)
                continue;

            if (name is { IsBuiltIn: true, Name: "_xlnm._FilterDatabase" } && scope is not null)
            {
                SetFilter(scope, refersTo);
                continue;
            }

            try
            {
                DefinedName defined = workbook.Names.Add(name.Name, refersTo, scope);
                defined.IsHidden = name.IsHidden;
            }
            catch (ArgumentException)
            {
                warn(new WorkbookWarning(
                    "BadDefinedName",
                    $"Defined name '{name.Name}' is not one this library can represent and was dropped."));
            }
        }
    }

    /// <summary>
    /// Whether a name stands for nothing but itself, so that formulas can say what the format has
    /// no number for: a function of a macro, a later one such as <c>_xlfn.IFERROR</c>, a variable
    /// of LET. Excel gives those of the last two kinds the formula <c>#NAME?</c> and hides them.
    /// </summary>
    public static bool IsPlaceholder(in XlsDefinedName name) =>
        name.Tokens.Length == 0 ||
        name is { IsHidden: true, Tokens: [0x1C, 0x1D] } ||
        name.Name.StartsWith(FutureFunctions.Prefix, StringComparison.OrdinalIgnoreCase) ||
        name.Name.StartsWith(FormulaLocals.FunctionPrefix, StringComparison.OrdinalIgnoreCase) ||
        name.Name.StartsWith(FormulaLocals.Prefix, StringComparison.OrdinalIgnoreCase);

    /// <summary>Takes over the range an auto filter covers.</summary>
    private static void SetFilter(Worksheet sheet, string reference)
    {
        if (!RangeRef.TryParse(reference.AsSpan(reference.LastIndexOf('!') + 1), null, out RangeRef range))
            return;

        sheet.AutoFilterRange = range;
        sheet.AutoFilterIsActive = true;
    }

    private static Worksheet? ResolveScope(Workbook workbook, int[] sheetMap, int oneBasedSheetIndex)
    {
        if (oneBasedSheetIndex <= 0)
            return null;

        int declared = oneBasedSheetIndex - 1;
        if ((uint)declared >= (uint)sheetMap.Length)
            return null;

        int loaded = sheetMap[declared];
        return (uint)loaded < (uint)workbook.Sheets.Count ? workbook.Sheets[loaded] : null;
    }

    /// <summary>Maps each declared sheet position onto its position in the loaded workbook.</summary>
    private static int[] BuildSheetMap(Workbook workbook, XlsGlobals globals)
    {
        var map = new int[globals.Sheets.Count];
        int loaded = 0;
        for (int i = 0; i < globals.Sheets.Count; i++)
            map[i] = globals.Sheets[i].Kind == XlsSheetKind.Worksheet ? loaded++ : -1;

        _ = workbook;
        return map;
    }
}
