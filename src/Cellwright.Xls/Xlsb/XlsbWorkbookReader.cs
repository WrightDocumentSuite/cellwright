using Cellwright.IO;
using Cellwright.Model;
using Cellwright.Streaming;
using Cellwright.Styles;
using Cellwright.Xls.Formulas;
using Cellwright.Xls.Reading;

namespace Cellwright.Xls.Xlsb;

/// <summary>
/// Reads a binary workbook end to end: finds the parts through the package's relationships,
/// reads the tables they hold, then each sheet, and hands back the same <see cref="Workbook"/>
/// the xlsx reader would have produced.
/// </summary>
internal static class XlsbWorkbookReader
{
    public static async Task<Workbook> ReadAsync(
        OpcPackage package, string workbookPart, XlsLoadOptions options, CancellationToken cancellationToken)
    {
        Workbook workbook = Workbook.Create();
        var diagnostics = new LoadDiagnostics();
        void Warn(WorkbookWarning warning)
        {
            diagnostics.Add(warning);
            options.OnWarning?.Invoke(warning);
        }

        var globals = new XlsGlobals { Version = BiffVersion.Biff12 };
        DocumentLoadBudgetState? loadBudget = package.LoadBudget;
        List<string?> sheetRelationships = XlsbWorkbookPart.Read(
            await package.ReadPartBytesAsync(workbookPart, cancellationToken).ConfigureAwait(false),
            globals);

        workbook.SetDateSystem(globals.DateSystem);
        workbook.Iteration.Load(globals.IterationEnabled, globals.IterationCount, globals.IterationDelta);
        workbook.Theme = await ThemeLoader.LoadAsync(package, workbookPart, cancellationToken).ConfigureAwait(false);

        IReadOnlyList<OpcRelationship> relationships =
            await package.GetRelationshipsAsync(workbookPart, cancellationToken).ConfigureAwait(false);
        await ReadLinkedBooksAsync(package, globals, relationships, workbookPart, cancellationToken).ConfigureAwait(false);
        if (Find(relationships, XlsxSchema.RelSheetMetadata, workbookPart) is { } metadata && package.PartExists(metadata))
        {
            globals.DynamicArrays = XlsbMetadataPart.ReadDynamicArrays(
                await package.ReadPartBytesAsync(metadata, cancellationToken).ConfigureAwait(false));
        }

        // The parts are found through the relationships rather than by their usual names: the
        // format does not fix where they live, and a package written by another tool is free to
        // put them elsewhere.
        IReadOnlyList<DifferentialStyle> differentialStyles = [];
        if (Find(relationships, XlsxSchema.RelStyles, workbookPart) is { } styles && package.PartExists(styles))
        {
            differentialStyles = XlsbStyles.Read(
                await package.ReadPartBytesAsync(styles, cancellationToken).ConfigureAwait(false),
                globals,
                workbook.StylePool,
                out IReadOnlyDictionary<string, TableStyle> tableStyles);
            workbook.LoadedTableStyles = tableStyles;
        }
        workbook.LoadedDifferentialStyles = differentialStyles;

        // Shared strings are read after styles so any rich-text runs in the SST can resolve
        // their font indexes against globals.Fonts immediately.
        if (Find(relationships, XlsxSchema.RelSharedStrings, workbookPart) is { } strings && package.PartExists(strings))
            XlsbStringTable.Read(
                await package.ReadPartBytesAsync(strings, cancellationToken).ConfigureAwait(false),
                globals,
                loadBudget,
                cancellationToken);

        var sheetNames = new List<string>(globals.Sheets.Count);
        foreach (XlsSheetEntry entry in globals.Sheets)
            sheetNames.Add(entry.Name);

        var decoder = new PtgDecoder(globals, sheetNames);
        await ReadSheetsAsync(
                workbook, package, globals, sheetRelationships, relationships, workbookPart,
                decoder, differentialStyles, Warn, cancellationToken)
            .ConfigureAwait(false);

        DefinedNameLoader.Apply(workbook, globals, decoder, Warn);
        workbook.AttachDiagnostics(diagnostics);
        return workbook;
    }

    /// <summary>Puts what the parts of the linked workbooks say in the place of their relationships.</summary>
    private static async Task ReadLinkedBooksAsync(
        OpcPackage package, XlsGlobals globals, IReadOnlyList<OpcRelationship> relationships, string workbookPart,
        CancellationToken cancellationToken)
    {
        for (int i = 0; i < globals.SupBooks.Count; i++)
        {
            string? part = Resolve(relationships, globals.SupBooks[i].Path, workbookPart);
            if (part is null || !package.PartExists(part))
                continue;

            globals.SupBooks[i] = XlsbExternalPart.Read(
                await package.ReadPartBytesAsync(part, cancellationToken).ConfigureAwait(false),
                await package.GetRelationshipsAsync(part, cancellationToken).ConfigureAwait(false));
        }
    }

    /// <summary>
    /// Reads the sheets, all of them for their tables first: a formula refers to a table by its
    /// number, whichever sheet the table is on.
    /// </summary>
    private static async Task ReadSheetsAsync(
        Workbook workbook, OpcPackage package, XlsGlobals globals,
        List<string?> sheetRelationships, IReadOnlyList<OpcRelationship> relationships, string workbookPart,
        PtgDecoder decoder, IReadOnlyList<DifferentialStyle> differentialStyles,
        Action<WorkbookWarning> warn, CancellationToken cancellationToken)
    {
        var sheets = new List<(Worksheet Sheet, string Part, IReadOnlyList<OpcRelationship> Links)>(globals.Sheets.Count);
        for (int index = 0; index < globals.Sheets.Count; index++)
        {
            XlsSheetEntry entry = globals.Sheets[index];
            string? part = index < sheetRelationships.Count
                ? Resolve(relationships, sheetRelationships[index], workbookPart)
                : null;

            if (part is null || !package.PartExists(part))
            {
                warn(new WorkbookWarning(
                    "SkippedSheet",
                    $"'{entry.Name}' is a chart, macro or dialog sheet, which this library does not model; " +
                    "it is not in the workbook that was loaded."));
                continue;
            }

            Worksheet sheet = WorkbookLoader.AddSheetSafe(workbook, entry.Name, warn);
            sheet.Visibility = entry.Visibility;
            sheet.FormulaOriginOverrides = [];

            IReadOnlyList<OpcRelationship> links =
                await package.GetRelationshipsAsync(part, cancellationToken).ConfigureAwait(false);
            foreach (string table in BinaryParts(package, links, part, XlsxSchema.RelTable))
            {
                XlsbTablePart.Read(
                    await package.ReadPartBytesAsync(table, cancellationToken).ConfigureAwait(false),
                    sheet,
                    decoder.Tables);
            }

            sheets.Add((sheet, part, links));
        }

        foreach ((Worksheet sheet, string part, IReadOnlyList<OpcRelationship> links) in sheets)
        {
            var sink = new WorksheetContentSink(
                sheet,
                styleMap: [],
                relationships: links,
                preserveMarkup: false,
                warn,
                package.LoadBudget);
            new XlsbSheetParser(globals, decoder, warn, package.LoadBudget, cancellationToken)
                .Parse(await package.ReadPartBytesAsync(part, cancellationToken).ConfigureAwait(false), sink);
            AttachConditionalStyles(sheet, differentialStyles);

            // The drawing is no binary part: this format keeps its drawings in the same DrawingML
            // the modern one uses.
            await DrawingLoader.LoadAsync(package, sheet, part, links, warn, cancellationToken).ConfigureAwait(false);
            foreach (string comments in BinaryParts(package, links, part, XlsxSchema.RelComments))
            {
                XlsbCommentsPart.Read(
                    await package.ReadPartBytesAsync(comments, cancellationToken).ConfigureAwait(false), sheet, warn);
            }
        }
    }

    /// <summary>Shows each binary conditional rule the differential format its dxfId names.</summary>
    internal static void AttachConditionalStyles(
        Worksheet sheet, IReadOnlyList<DifferentialStyle> differentialStyles)
    {
        foreach (ConditionalFormatRule rule in sheet.ConditionalFormats)
        {
            if (!rule.IsOpaque && rule.Style is null &&
                rule.SourceStyleId is int index && (uint)index < (uint)differentialStyles.Count)
                rule.AttachSourceStyle(differentialStyles[index]);
        }
    }

    /// <summary>
    /// The binary parts of one kind that hang off a sheet rather than living inside it, such as
    /// its notes and tables. They are found through the sheet's own relationships.
    /// </summary>
    private static IEnumerable<string> BinaryParts(
        OpcPackage package, IReadOnlyList<OpcRelationship> links, string sheetPart, string type)
    {
        foreach (OpcRelationship link in links)
        {
            if (link.IsExternal || link.Type != type)
                continue;

            string target = OpcPath.Resolve(sheetPart, link.Target);
            if (package.PartExists(target) && target.EndsWith(".bin", StringComparison.OrdinalIgnoreCase))
                yield return target;
        }
    }

    private static string? Find(IReadOnlyList<OpcRelationship> relationships, string type, string workbookPart)
    {
        foreach (OpcRelationship relationship in relationships)
        {
            if (relationship.Type == type && !relationship.IsExternal)
                return OpcPath.Resolve(workbookPart, relationship.Target);
        }

        return null;
    }

    private static string? Resolve(IReadOnlyList<OpcRelationship> relationships, string? id, string workbookPart)
    {
        if (id is null)
            return null;

        foreach (OpcRelationship relationship in relationships)
        {
            if (relationship.Id == id && !relationship.IsExternal)
                return OpcPath.Resolve(workbookPart, relationship.Target);
        }

        return null;
    }
}
