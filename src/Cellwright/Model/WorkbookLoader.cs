using Cellwright.IO;
using Cellwright.Streaming;
using Cellwright.Styles;

namespace Cellwright.Model;

/// <summary>
/// Fills a <see cref="Workbook"/> from a package using the streaming reader. Loading is
/// recovery-oriented: problems downgrade to <see cref="WorkbookWarning"/>s wherever the
/// data allows it, and everything lands in <see cref="Workbook.LoadDiagnostics"/>.
/// </summary>
internal static class WorkbookLoader
{
    public static async ValueTask LoadAsync(
        Workbook workbook, Stream stream, LoadOptions options, CancellationToken cancellationToken)
    {
        var diagnostics = new LoadDiagnostics();
        void Warn(WorkbookWarning warning)
        {
            diagnostics.Add(warning);
            options.OnWarning?.Invoke(warning);
        }

        var readerOptions = new XlsxReaderOptions
        {
            LeaveOpen = options.LeaveOpen,
            OnWarning = Warn,
            Budget = options.EffectiveBudget,
        };
        XlsxReader reader = await XlsxReader.OpenAsync(stream, readerOptions, cancellationToken).ConfigureAwait(false);
        await PopulateAsync(workbook, reader, options, Warn, cancellationToken).ConfigureAwait(false);
        workbook.AttachDiagnostics(diagnostics);
    }

    /// <summary>Loads from a package already admitted under an outer container's budget.</summary>
    internal static async ValueTask LoadAsync(
        Workbook workbook,
        OpcPackage package,
        LoadOptions options,
        CancellationToken cancellationToken)
    {
        var diagnostics = new LoadDiagnostics();
        void Warn(WorkbookWarning warning)
        {
            diagnostics.Add(warning);
            options.OnWarning?.Invoke(warning);
        }

        var readerOptions = new XlsxReaderOptions
        {
            LeaveOpen = false,
            OnWarning = Warn,
            Budget = package.LoadBudget?.Budget ?? options.EffectiveBudget,
        };
        XlsxReader reader = await XlsxReader.OpenAsync(package, readerOptions, cancellationToken).ConfigureAwait(false);
        await PopulateAsync(workbook, reader, options, Warn, cancellationToken).ConfigureAwait(false);
        workbook.AttachDiagnostics(diagnostics);
    }

    private static async ValueTask PopulateAsync(
        Workbook workbook,
        XlsxReader reader,
        LoadOptions options,
        Action<WorkbookWarning> Warn,
        CancellationToken cancellationToken)
    {
        await using (reader.ConfigureAwait(false))
        {
            workbook.SetDateSystem(reader.DateSystem);
            workbook.Protection.LockStructure = reader.Protection.LockStructure;
            workbook.Protection.LockWindows = reader.Protection.LockWindows;
            workbook.Protection.Password = reader.Protection.Password;
            workbook.Iteration.CopyFrom(reader.Iteration);
            workbook.Properties.CopyFrom(reader.Properties);

            // Everything this library writes is transitional, and a package cannot be half of
            // each conformance class: a preserved Strict chart next to a transitional workbook
            // is a file no consumer can make sense of. Reading is unaffected.
            bool preserve = options.PreserveUnknownParts && !reader.IsStrict;
            if (options.PreserveUnknownParts && reader.IsStrict)
            {
                Warn(new WorkbookWarning(
                    "StrictConformance",
                    "The workbook belongs to the Strict conformance class of ISO/IEC 29500. Its content reads " +
                    "normally, but saving produces a transitional package, so the parts this library does not " +
                    "model — charts, themes, drawings — are left behind rather than mixed in."));
            }

            workbook.Theme = await ThemeLoader.LoadAsync(
                reader.Package, reader.WorkbookPartPath, cancellationToken).ConfigureAwait(false);

            StylesPart styles = await reader.GetStylesAsync(cancellationToken).ConfigureAwait(false);
            if (styles.CellFormats.Count > 0)
                workbook.StylePool.StartFrom(styles.CellFormats[0]);
            var styleMap = new int[styles.CellFormats.Count];
            for (int i = 0; i < styleMap.Length; i++)
                styleMap[i] = workbook.StylePool.Intern(styles.CellFormats[i]);
            workbook.LoadedDifferentialStyles = styles.DifferentialStyles;
            workbook.LoadedTableStyles = styles.TableStyles;
            workbook.LoadedStyleFormats = styles.Markup.StyleFormats ?? [];

            var placeholders = new List<PlaceholderCandidate>();
            foreach (SheetInfo info in reader.Sheets)
            {
                Worksheet sheet = AddSheetSafe(workbook, info.Name, Warn);
                sheet.Visibility = info.Visibility;
                sheet.SourceSheetId = info.SheetId;
                sheet.FormulaOriginOverrides = [];
                IReadOnlyList<OpcRelationship> relationships =
                    await reader.GetSheetRelationshipsAsync(info.Index, cancellationToken).ConfigureAwait(false);
                var sink = new WorksheetContentSink(sheet, styleMap, relationships, preserve, Warn);
                await reader.ReadSheetContentAsync(info.Index, sink, cancellationToken).ConfigureAwait(false);
                AttachConditionalStyles(sheet, styles.DifferentialStyles);
                await LoadThreadedCommentsAsync(sheet, reader, info.Index, relationships, Warn, cancellationToken).ConfigureAwait(false);
                await LoadCommentsAsync(
                    sheet, reader, info.Index, relationships, placeholders, Warn, cancellationToken).ConfigureAwait(false);
                await LoadTablesAsync(sheet, reader, info.Index, relationships, cancellationToken).ConfigureAwait(false);
                if (sheet.AutoFilterIsActive || sheet.Tables.Any(static t => t.FilterIsActive))
                {
                    foreach ((int row, RowProperties properties) in sheet.RowTable)
                    {
                        if (properties.Hidden)
                            (sheet.ImportedHiddenRows ??= []).Add(row);
                    }
                }
                await DrawingLoader.LoadAsync(
                    reader.Package, sheet, reader.SheetPartPath(info.Index), relationships, Warn, cancellationToken)
                    .ConfigureAwait(false);
                if (preserve)
                    PreserveSheetLayout(sheet, reader, info.Index, relationships);
                else
                {
                    // There is no package to replay. Take ownership of the loaded objects
                    // even if the caller makes no edits before saving the model.
                    if (sheet.Tables.Count > 0)
                        sheet.Tables.MarkModified();
                    if (sheet.Comments.Count > 0)
                        sheet.Comments.MarkModified();
                    if (sheet.ThreadedComments.Count > 0)
                        sheet.ThreadedComments.MarkModified();
                    // Charts retain their source XML. Never mix Strict charts with a
                    // transitional workbook when rebuilding the drawing.
                    if (!reader.IsStrict || sheet.Charts.Count == 0)
                    {
                        if (sheet.Pictures.Count > 0)
                            sheet.Pictures.MarkModified();
                        if (sheet.Charts.Count > 0)
                            sheet.Charts.MarkModified();
                    }
                }
            }

            await LoadPeopleAsync(workbook, reader, Warn, cancellationToken).ConfigureAwait(false);
            ReconcileThreadedComments(workbook, placeholders, Warn);
            await LoadCellMetadataAsync(workbook, reader, Warn, cancellationToken).ConfigureAwait(false);
            LoadDefinedNames(workbook, reader.DefinedNames, Warn);
            KeepFunctionsApartFromTables(workbook);
            workbook.ExternalBooks = await ExternalBookLoader.LoadAsync(reader, Warn, cancellationToken).ConfigureAwait(false);

            if (preserve)
                workbook.Preserved = await reader.CreatePreservationAsync(cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>
    /// Shows each conditional rule the differential format it points at. The raw <c>dxfs</c>
    /// markup is still what gets written back; this parsed view is what lets code read — and
    /// edit — the paint of a rule that arrived from a file.
    /// </summary>
    private static void AttachConditionalStyles(Worksheet sheet, IReadOnlyList<DifferentialStyle> formats)
    {
        foreach (ConditionalFormatRule rule in sheet.ConditionalFormats)
        {
            if (!rule.IsOpaque && rule.Style is null &&
                rule.SourceStyleId is int index && (uint)index < (uint)formats.Count)
                rule.AttachSourceStyle(formats[index]);
        }
    }

    /// <summary>Reads the sheet's threaded comments, when it has a part for them.</summary>
    private static async ValueTask LoadThreadedCommentsAsync(
        Worksheet sheet,
        XlsxReader reader,
        int sheetIndex,
        IReadOnlyList<OpcRelationship> relationships,
        Action<WorkbookWarning> warn,
        CancellationToken cancellationToken)
    {
        string? part = null;
        foreach (OpcRelationship relationship in relationships)
        {
            if (relationship.Type == XlsxSchema.RelThreadedComments && !relationship.IsExternal)
                part = OpcPath.Resolve(reader.SheetPartPath(sheetIndex), relationship.Target);
        }

        if (part is null || !reader.PartExists(part))
            return;

        try
        {
            byte[] content = await reader.ReadPartBytesAsync(part, cancellationToken).ConfigureAwait(false);
            using var stream = new MemoryStream(content, writable: false);
            ThreadedCommentsPart.Read(stream, sheet.ThreadedComments);
            sheet.ThreadedComments.ReportTopologyWarnings(sheet.Name, warn);
        }
        catch (System.Xml.XmlException exception)
        {
            warn(new WorkbookWarning(
                "BadThreadedComments",
                $"The threaded comments of sheet '{sheet.Name}' could not be read: {exception.Message}"));
        }
    }

    /// <summary>
    /// Reads the cell metadata part and applies what cells point into it for: telling dynamic
    /// arrays from legacy CSE formulas, and finding the rich value behind a cell.
    /// </summary>
    /// <remarks>
    /// Both kinds of array formula are spelled <c>t="array"</c> with a <c>ref</c>; what
    /// separates them is the anchor's <c>cm</c> index pointing at an <c>XLDAPR</c> record. A
    /// recognized anchor moves from the CSE groups to the sheet's spill table, cached rectangle
    /// included — which is what lets the first recalculation write over the spilled values the
    /// file already carries instead of mistaking them for somebody's cells.
    /// </remarks>
    private static async ValueTask LoadCellMetadataAsync(
        Workbook workbook, XlsxReader reader, Action<WorkbookWarning> warn, CancellationToken cancellationToken)
    {
        IReadOnlyList<OpcRelationship> relationships =
            await reader.GetWorkbookRelationshipsAsync(cancellationToken).ConfigureAwait(false);
        if (await ReadPartAsync(XlsxSchema.RelSheetMetadata).ConfigureAwait(false) is not { } metadataBytes)
            return;

        CellMetadata metadata;
        try
        {
            using var stream = new MemoryStream(metadataBytes, writable: false);
            metadata = CellMetadata.Read(stream);
        }
        catch (System.Xml.XmlException)
        {
            // A metadata part that will not parse leaves every array formula a CSE one, which
            // is also what a reader with no metadata support sees.
            return;
        }

        workbook.CellMetadata = metadata;
        RecognizeDynamicArrays(workbook, metadata);

        if (!workbook.Sheets.Any(static sheet => sheet.CellMarkupTable.Values.Any(HasValueIndex)))
            return;

        byte[]? structures = await ReadPartAsync(RichValueParts.RelStructures).ConfigureAwait(false);
        byte[]? values = await ReadPartAsync(RichValueParts.RelValues).ConfigureAwait(false);
        if (structures is null || values is null)
            return;

        var store = new RichValueStore();
        try
        {
            using (var stream = new MemoryStream(structures, writable: false))
                RichValueParts.ReadStructures(stream, store);
            using (var stream = new MemoryStream(values, writable: false))
                RichValueParts.ReadValues(stream, store);
            if (await ReadPartAsync(RichValueParts.RelArrays).ConfigureAwait(false) is { } arrays)
            {
                using var stream = new MemoryStream(arrays, writable: false);
                RichValueParts.ReadArrays(stream, store);
            }
        }
        catch (System.Xml.XmlException exception)
        {
            // The parts still travel with the file; the cells just show their fallback values.
            warn(new WorkbookWarning(
                "BadRichData", $"The rich values of the workbook could not be read: {exception.Message}"));
            return;
        }

        workbook.RichValues = store;
        foreach (Worksheet sheet in workbook.Sheets)
            ResolveRichValues(sheet, metadata, store);

        async ValueTask<byte[]?> ReadPartAsync(string type)
        {
            foreach (OpcRelationship relationship in relationships)
            {
                if (relationship.Type != type || relationship.IsExternal)
                    continue;

                string part = OpcPath.Resolve(reader.WorkbookPartPath, relationship.Target);
                if (reader.PartExists(part))
                    return await reader.ReadPartBytesAsync(part, cancellationToken).ConfigureAwait(false);
            }

            return null;
        }

        static bool HasValueIndex(List<KeyValuePair<string, string>> attributes)
        {
            foreach ((string name, _) in attributes)
            {
                if (name == "vm")
                    return true;
            }

            return false;
        }
    }

    private static void RecognizeDynamicArrays(Workbook workbook, CellMetadata metadata)
    {
        foreach (Worksheet sheet in workbook.Sheets)
        {
            foreach ((CellRef anchor, _) in sheet.ArrayFormulas.ToArray())
            {
                if (IsDynamic(sheet, anchor, metadata))
                    sheet.TakeAsDynamic(anchor);
            }
        }

        static bool IsDynamic(Worksheet sheet, CellRef master, CellMetadata metadata)
        {
            if (!sheet.CellMarkupTable.TryGetValue(master, out List<KeyValuePair<string, string>>? attributes))
                return false;

            foreach ((string name, string value) in attributes)
            {
                if (name == "cm" &&
                    int.TryParse(value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int index))
                    return metadata.IsDynamicArray(index);
            }

            return false;
        }
    }

    /// <summary>
    /// Follows each cell's <c>vm</c> index to its rich value. The cell remembers which one it
    /// holds, and a cell whose rich value is an error shows that error: what the file spells
    /// in the cell itself is only the <c>#VALUE!</c> meant for readers that predate it.
    /// </summary>
    private static void ResolveRichValues(Worksheet sheet, CellMetadata metadata, RichValueStore store)
    {
        if (sheet.CellMarkupTable.Count == 0)
            return;

        foreach ((CellRef cell, List<KeyValuePair<string, string>> attributes) in sheet.CellMarkupTable.ToArray())
        {
            int position = attributes.FindIndex(static attribute => attribute.Key == "vm");
            if (position < 0 ||
                !int.TryParse(attributes[position].Value, System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out int valueIndex))
            {
                continue;
            }

            // An index that leads nowhere stays as it was read and is written back as it was.
            int richValue = metadata.RichValueOf(valueIndex);
            if (richValue < 0 || store.StructureOf(richValue) is null)
                continue;

            CellValue value = sheet.Values.Get(cell.Row, cell.Column);
            if (store.TryGetError(richValue, out ExcelError error))
            {
                value = CellValue.Error(error);
                sheet.Values.Set(cell.Row, cell.Column, value);
            }

            sheet.RichValueTable[cell] = new RichCell(richValue, value);

            // The model owns the link from here on; saving works the index out again.
            if (attributes.Count == 1)
                sheet.CellMarkupTable.Remove(cell);
            else
                sheet.CellMarkupTable[cell] = [.. attributes.Where(static attribute => attribute.Key != "vm")];
        }
    }

    /// <summary>Reads the people who wrote the workbook's threaded comments.</summary>
    private static async ValueTask LoadPeopleAsync(
        Workbook workbook, XlsxReader reader, Action<WorkbookWarning> warn, CancellationToken cancellationToken)
    {
        string? part = null;
        foreach (OpcRelationship relationship in await reader.GetWorkbookRelationshipsAsync(cancellationToken).ConfigureAwait(false))
        {
            if (relationship.Type == XlsxSchema.RelPersons && !relationship.IsExternal)
                part = OpcPath.Resolve(reader.WorkbookPartPath, relationship.Target);
        }

        if (part is null || !reader.PartExists(part))
            return;

        try
        {
            byte[] content = await reader.ReadPartBytesAsync(part, cancellationToken).ConfigureAwait(false);
            using var stream = new MemoryStream(content, writable: false);
            ThreadedCommentsPart.ReadPeople(stream, workbook.People);
        }
        catch (System.Xml.XmlException exception)
        {
            warn(new WorkbookWarning(
                "BadThreadedComments",
                $"The list of comment authors could not be read: {exception.Message}"));
        }
    }

    /// <summary>Reads the sheet's notes from the comments part its relationships point at.</summary>
    private static async ValueTask LoadCommentsAsync(
        Worksheet sheet,
        XlsxReader reader,
        int sheetIndex,
        IReadOnlyList<OpcRelationship> relationships,
        List<PlaceholderCandidate> placeholders,
        Action<WorkbookWarning> warn,
        CancellationToken cancellationToken)
    {
        string? commentsPart = null;
        foreach (OpcRelationship relationship in relationships)
        {
            if (relationship.Type == XlsxSchema.RelComments && !relationship.IsExternal)
                commentsPart = OpcPath.Resolve(reader.SheetPartPath(sheetIndex), relationship.Target);
        }

        if (commentsPart is null || !reader.PartExists(commentsPart))
            return;

        try
        {
            byte[] content = await reader.ReadPartBytesAsync(commentsPart, cancellationToken).ConfigureAwait(false);
            using var stream = new MemoryStream(content, writable: false);
            // Reconciliation is workbook-wide: a placeholder can move a thread across sheets,
            // and additional placeholders copy the whole conversation. Keep candidates aside
            // until every sheet and thread part has been loaded.
            List<CellComment> notes = CommentsPart.Read(stream);
            foreach (CellComment comment in notes)
            {
                if (ThreadedCommentsPart.TryGetPlaceholderId(comment, out string id))
                    placeholders.Add(new PlaceholderCandidate(sheet, comment, id));
                else
                    sheet.Comments.AddFromFile(comment);
            }
        }
        catch (System.Xml.XmlException exception)
        {
            warn(new WorkbookWarning("BadComments", $"The notes of sheet '{sheet.Name}' could not be read: {exception.Message}"));
        }
    }

    /// <summary>
    /// Applies MS-XLSX 2.3.7.3.1 after every sheet has been loaded. The mandatory author token
    /// identifies a root workbook-wide; the placeholder cell is authoritative, and extra
    /// placeholders receive independent copies of the whole conversation.
    /// </summary>
    private static void ReconcileThreadedComments(
        Workbook workbook,
        List<PlaceholderCandidate> placeholders,
        Action<WorkbookWarning> warn)
    {
        var rootsById = new Dictionary<string, Conversation>(StringComparer.OrdinalIgnoreCase);
        var conversations = new List<Conversation>();
        var occupiedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (Worksheet sheet in workbook.Sheets)
        {
            foreach (ThreadedComment comment in sheet.ThreadedComments)
                occupiedIds.Add(comment.Id);

            foreach (ThreadedComment root in sheet.ThreadedComments.Threads)
            {
                Conversation conversation = BuildConversation(sheet, root);
                conversations.Add(conversation);
                if (!rootsById.TryAdd(root.Id, conversation))
                {
                    warn(new WorkbookWarning(
                        "DuplicateThreadedCommentId",
                        $"Thread root '{root.Id}' on sheet '{sheet.Name}' duplicates an earlier workbook-wide " +
                        "identifier. Placeholder reconciliation uses the first root in workbook order.",
                        root.Cell));
                }
            }
        }

        var matches = new Dictionary<Conversation, List<PlaceholderCandidate>>();
        foreach (PlaceholderCandidate placeholder in placeholders)
        {
            if (rootsById.TryGetValue(placeholder.RootId, out Conversation? conversation))
            {
                if (!matches.TryGetValue(conversation, out List<PlaceholderCandidate>? found))
                    matches.Add(conversation, found = []);
                found.Add(placeholder);
                continue;
            }

            // The candidate was intentionally not put in Comments. Marking the part modified
            // ensures an orphan is really removed rather than copied through as raw OOXML.
            placeholder.Sheet.Comments.MarkModified();
            warn(new WorkbookWarning(
                "OrphanThreadedCommentPlaceholderRemoved",
                $"A legacy placeholder on sheet '{placeholder.Sheet.Name}' names no live thread root and was removed.",
                placeholder.Note.Cell));
        }

        foreach (Conversation conversation in conversations)
        {
            if (!matches.TryGetValue(conversation, out List<PlaceholderCandidate>? found))
            {
                conversation.Sheet.ThreadedComments.RemoveReconciled(conversation.Messages);
                warn(new WorkbookWarning(
                    "ThreadedCommentWithoutPlaceholderRemoved",
                    $"Thread '{conversation.Root.Id}' on sheet '{conversation.Sheet.Name}' has no legacy placeholder " +
                    "and was removed during reconciliation.",
                    conversation.Root.Cell));
                continue;
            }

            PlaceholderCandidate primary = found[0];
            ValidatePlaceholderUid(primary, conversation.Root, warn);
            MoveConversation(conversation, primary, warn);

            for (int i = 1; i < found.Count; i++)
            {
                PlaceholderCandidate additional = found[i];
                ValidatePlaceholderUid(additional, conversation.Root, warn);
                CloneConversation(conversation, additional, occupiedIds);
                warn(new WorkbookWarning(
                    "ThreadedCommentCopiedForPlaceholder",
                    $"An additional placeholder copied thread '{conversation.Root.Id}' to " +
                    $"'{additional.Sheet.Name}'!{additional.Note.Cell} with fresh message identifiers.",
                    additional.Note.Cell));
            }
        }
    }

    private static Conversation BuildConversation(Worksheet sheet, ThreadedComment root)
    {
        var members = new HashSet<ThreadedComment>();
        var parents = new Dictionary<ThreadedComment, ThreadedComment?>();
        var stack = new Stack<(ThreadedComment Message, ThreadedComment? Parent)>();
        stack.Push((root, null));
        while (stack.Count > 0)
        {
            (ThreadedComment message, ThreadedComment? parent) = stack.Pop();
            if (!members.Add(message))
                continue;

            parents.Add(message, parent);
            for (int i = message.Replies.Count - 1; i >= 0; i--)
                stack.Push((message.Replies[i], message));
        }

        var messages = new List<ThreadedComment>(members.Count);
        foreach (ThreadedComment message in sheet.ThreadedComments)
        {
            if (members.Contains(message))
                messages.Add(message);
        }

        return new Conversation(sheet, root, messages, parents);
    }

    private static void ValidatePlaceholderUid(
        PlaceholderCandidate placeholder, ThreadedComment root, Action<WorkbookWarning> warn)
    {
        if (placeholder.Note.RevisionUid is not { Length: > 0 } uid ||
            string.Equals(uid, root.Id, StringComparison.OrdinalIgnoreCase))
            return;

        // uid is a SHOULD rather than the correspondence key, but a contradictory value should
        // not survive the next save: regeneration writes the root id.
        placeholder.Sheet.Comments.MarkModified();
        warn(new WorkbookWarning(
            "ThreadedCommentPlaceholderUidMismatch",
            $"The legacy placeholder for thread '{root.Id}' on sheet '{placeholder.Sheet.Name}' carried revision " +
            $"uid '{uid}'. The mandatory tc= author token was used and the uid will be repaired on save.",
            placeholder.Note.Cell));
    }

    private static void MoveConversation(
        Conversation conversation, PlaceholderCandidate placeholder, Action<WorkbookWarning> warn)
    {
        bool changesSheet = !ReferenceEquals(conversation.Sheet, placeholder.Sheet);
        bool changesCell = conversation.Messages.Any(message => message.Cell != placeholder.Note.Cell);
        if (!changesSheet && !changesCell)
            return;

        CellRef sourceCell = conversation.Root.Cell;

        if (changesSheet)
        {
            TransferCollectionMetadata(conversation, placeholder.Sheet, warn);
            conversation.Sheet.ThreadedComments.RemoveReconciled(conversation.Messages);
            foreach (ThreadedComment message in conversation.Messages)
                message.Cell = placeholder.Note.Cell;
            placeholder.Sheet.ThreadedComments.AddReconciled(conversation.Messages);
        }
        else
        {
            foreach (ThreadedComment message in conversation.Messages)
                message.Cell = placeholder.Note.Cell;
        }

        warn(new WorkbookWarning(
            "ThreadedCommentMovedToPlaceholder",
            $"The legacy placeholder moved thread '{conversation.Root.Id}' from " +
            $"'{conversation.Sheet.Name}'!{sourceCell} to " +
            $"'{placeholder.Sheet.Name}'!{placeholder.Note.Cell}.",
            placeholder.Note.Cell));
    }

    private static void TransferCollectionMetadata(
        Conversation conversation, Worksheet target, Action<WorkbookWarning> warn)
    {
        ThreadedCommentCollection sourceComments = conversation.Sheet.ThreadedComments;
        if (sourceComments.Count != conversation.Messages.Count ||
            sourceComments.ExtensionListXml is not { Length: > 0 } sourceExtensions)
            return;

        if (target.ThreadedComments.ExtensionListXml is not { Length: > 0 } targetExtensions ||
            string.Equals(sourceExtensions, targetExtensions, StringComparison.Ordinal))
        {
            target.ThreadedComments.ExtensionListXml = sourceExtensions;
            sourceComments.ExtensionListXml = null;
            return;
        }

        // There is no schema slot in which two list-level extLst blocks can be merged. Retain
        // each one on its own collection; the now-empty source part is still written for this
        // purpose, and the diagnostic makes that deliberate boundary visible.
        warn(new WorkbookWarning(
            "ThreadedCommentCollectionMetadataConflict",
            $"Moving the last thread from '{conversation.Sheet.Name}' to '{target.Name}' encountered different " +
            "collection-level extension lists. Each list was retained on its own sheet because they cannot be " +
            "merged safely.",
            conversation.Root.Cell));
    }

    private static void CloneConversation(
        Conversation conversation,
        PlaceholderCandidate placeholder,
        HashSet<string> occupiedIds)
    {
        var ids = new Dictionary<ThreadedComment, string>();
        foreach (ThreadedComment message in conversation.Messages)
        {
            string id;
            do
            {
                id = Person.NewId();
            }
            while (!occupiedIds.Add(id));
            ids.Add(message, id);
        }

        var copies = new List<ThreadedComment>(conversation.Messages.Count);
        foreach (ThreadedComment message in conversation.Messages)
        {
            copies.Add(new ThreadedComment
            {
                Cell = placeholder.Note.Cell,
                Text = message.Text,
                PersonId = message.PersonId,
                Id = ids[message],
                ParentId = conversation.Parents[message] is { } parent ? ids[parent] : null,
                Created = message.Created,
                Resolved = message.Resolved,
                MentionsXml = message.MentionsXml,
                ExtensionListXml = message.ExtensionListXml,
            });
        }

        placeholder.Sheet.ThreadedComments.AddReconciled(copies);
    }

    private readonly record struct PlaceholderCandidate(
        Worksheet Sheet, CellComment Note, string RootId);

    private sealed record Conversation(
        Worksheet Sheet,
        ThreadedComment Root,
        List<ThreadedComment> Messages,
        Dictionary<ThreadedComment, ThreadedComment?> Parents);

    /// <summary>Reads the tables the sheet's relationships point at.</summary>
    private static async ValueTask LoadTablesAsync(
        Worksheet sheet,
        XlsxReader reader,
        int sheetIndex,
        IReadOnlyList<OpcRelationship> relationships,
        CancellationToken cancellationToken)
    {
        foreach (OpcRelationship relationship in relationships)
        {
            if (relationship.Type != XlsxSchema.RelTable || relationship.IsExternal)
                continue;

            string partPath = OpcPath.Resolve(reader.SheetPartPath(sheetIndex), relationship.Target);
            if (!reader.PartExists(partPath))
                continue;

            byte[] content = await reader.ReadPartBytesAsync(partPath, cancellationToken).ConfigureAwait(false);
            using var stream = new MemoryStream(content, writable: false);
            try
            {
                if (TablePart.Read(stream, out TotalsKind[] totals) is { } table)
                {
                    if (table.HasTotalsRow)
                        table.LoadedTotals = new TableTotals(totals, table.Range, sheet);
                    sheet.Tables.AddFromFile(table);
                    if (table.FilterIsActive)
                        sheet.MarkFilteredArea(table.Range);
                }
            }
            catch (System.Xml.XmlException)
            {
                // A malformed table part still travels with the file; it just is not modelled.
            }
        }
    }

    /// <summary>
    /// Remembers where a sheet's part lived and what it pointed at, for a lossless save.
    /// Hyperlink relationships are left out: the model owns those and regenerates them.
    /// </summary>
    private static void PreserveSheetLayout(
        Worksheet sheet, XlsxReader reader, int sheetIndex, IReadOnlyList<OpcRelationship> relationships)
    {
        sheet.SourcePartPath = reader.SheetPartPath(sheetIndex);
        sheet.SourceRelationshipId = reader.SheetRelationshipId(sheetIndex);
        foreach (OpcRelationship relationship in relationships)
        {
            if (relationship.Type != XlsxSchema.RelHyperlink)
                sheet.SourceRelationships.Add(relationship);
        }
    }

    private static void LoadDefinedNames(
        Workbook workbook, IReadOnlyList<DefinedNameInfo> names, Action<WorkbookWarning> warn)
    {
        foreach (DefinedNameInfo info in names)
        {
            Worksheet? scope = null;
            if (info.LocalSheetIndex is { } index)
            {
                if ((uint)index >= (uint)workbook.Sheets.Count)
                {
                    warn(new WorkbookWarning("BadNameScope", $"Defined name '{info.Name}' targets sheet index {index}, which does not exist."));
                    continue;
                }

                scope = workbook.Sheets[index];
            }

            // Built-in names (print areas, filter ranges) are kept too: they belong to the
            // file's settings, and dropping them silently changes how the sheet prints.
            DefinedName defined = workbook.Names.Add(info.Name, info.RefersTo, scope);
            defined.IsHidden = info.IsHidden;
            defined.Markup = info.Attributes;
        }
    }

    /// <summary>
    /// Puts the prefix back on functions that share their name with a table. The tables of a file
    /// are known only after its formulas, and by then <c>BYROW(A1:C9,Count)</c> would read as the
    /// table <c>Count</c>.
    /// </summary>
    private static void KeepFunctionsApartFromTables(Workbook workbook)
    {
        if (!workbook.Sheets.Any(static sheet => sheet.Tables.Any(static table => FormulaLocals.IsFunction(table.DisplayName ?? table.Name))))
            return;

        Func<string?, string?> respell = formula =>
            formula is null ? null : FormulaLocals.QualifyFunctions(formula, word => workbook.LocateTable(word) is not null);
        foreach (Worksheet sheet in workbook.Sheets)
            sheet.RewriteFormulas(respell);
        foreach (DefinedName name in workbook.Names)
            name.RefersTo = respell(name.RefersTo)!;
    }

    /// <summary>Adds a sheet, repairing invalid or duplicate names instead of failing the load.</summary>
    internal static Worksheet AddSheetSafe(Workbook workbook, string name, Action<WorkbookWarning> warn)
    {
        try
        {
            return workbook.Sheets.Add(name);
        }
        catch (ArgumentException)
        {
            string fallback = $"Sheet{workbook.Sheets.Count + 1}";
            for (int suffix = 2; workbook.Sheets.Find(fallback) is not null; suffix++)
                fallback = $"Sheet{workbook.Sheets.Count + suffix}";
            warn(new WorkbookWarning("SheetRenamed", $"Sheet name '{name}' is invalid or duplicated; renamed to '{fallback}'."));
            return workbook.Sheets.Add(fallback);
        }
    }
}
