using Cellwright.Formulas.Parsing;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Formulas;

namespace Cellwright.Xls.Writing;

/// <summary>
/// Writes the input rules of a sheet: one header record saying how many there are, then one
/// record per rule with its bounds, its messages and the cells it covers.
/// </summary>
internal static class DataValidationWriter
{
    /// <summary>The bytes one range takes.</summary>
    private const int RangeSize = 8;

    /// <summary>Writes the whole block, or nothing when the sheet has no rules.</summary>
    public static void Write(BiffWriter writer, Worksheet sheet, PtgEncoder encoder, Action<WorkbookWarning> warn)
    {
        if (sheet.Validations.Count == 0)
            return;

        // The header comes before all the rules and says how many there are, so the records are
        // made first.
        var records = new List<byte[]>(sheet.Validations.Count);
        foreach (DataValidation rule in sheet.Validations)
        {
            List<RangeRef> ranges = [.. rule.Ranges.Select(XlsGrid.Clip).OfType<RangeRef>()];
            if (ranges.Count == 0)
                continue;

            byte[]? first = EncodeFormula(rule, rule.Formula1, encoder, sheet);
            byte[]? second = EncodeFormula(rule, rule.Formula2, encoder, sheet);
            using BiffWriter head = StartRule(rule, first, second);
            int room = (BiffReader.MaxRecordSize - head.Length - 2) / RangeSize;
            if ((first is null && !string.IsNullOrEmpty(rule.Formula1)) ||
                (second is null && !string.IsNullOrEmpty(rule.Formula2)) || room <= 0)
            {
                warn(new WorkbookWarning(
                    "UnwritableFormula",
                    $"A validation rule on '{sheet.Name}' uses a formula with no encoding in the .xls format; " +
                    "the rule was left out."));
                continue;
            }

            // A rule over more ranges than one record holds is stated again for the others.
            foreach (RangeRef[] part in ranges.Chunk(room))
                records.Add(FinishRule(head, part));
        }

        if (records.Count == 0)
            return;

        WriteHeader(writer, records.Count);
        foreach (byte[] record in records)
            writer.WriteRecord(BiffRecordType.Dv, record);
    }

    /// <summary>Writes the DVal record: where the dropdown object is, and how many rules follow.</summary>
    private static void WriteHeader(BiffWriter writer, int count)
    {
        int start = writer.BeginRecord(BiffRecordType.DVal);
        writer.AppendUInt16(0);                 // No prompt box is being shown.
        writer.AppendUInt32(0);                 // Where that box would sit, in pixels.
        writer.AppendUInt32(0);
        writer.AppendUInt32(0xFFFFFFFF);        // Object id of the dropdown: none of ours.
        writer.AppendUInt32((uint)count);
        writer.EndRecord(start);
    }

    /// <summary>Everything the record of a rule says before the ranges.</summary>
    private static BiffWriter StartRule(DataValidation rule, byte[]? first, byte[]? second)
    {
        uint flags = (uint)MapType(rule.Type);
        flags |= (uint)MapErrorStyle(rule.ErrorStyle) << 4;
        flags |= (uint)MapOperator(rule.Operator) << 20;

        // A list whose source is quoted text is a literal list rather than a reference, and
        // the format wants to be told so.
        if (rule.Type == DataValidationType.List && IsLiteralList(rule.Formula1))
            flags |= 0x00000080;
        if (rule.AllowBlank)
            flags |= 0x00000100;
        if (rule.Type == DataValidationType.List && !rule.ShowDropDown)
            flags |= 0x00000200;
        if (rule.ShowInputMessage)
            flags |= 0x00040000;
        if (rule.ShowErrorMessage)
            flags |= 0x00080000;

        var writer = new BiffWriter(256);
        writer.AppendUInt32(flags);
        WriteMessage(writer, rule.PromptTitle);
        WriteMessage(writer, rule.ErrorTitle);
        WriteMessage(writer, rule.Prompt);
        WriteMessage(writer, rule.Error);
        WriteFormula(writer, first);
        WriteFormula(writer, second);
        return writer;
    }

    private static byte[] FinishRule(BiffWriter head, RangeRef[] ranges)
    {
        using var record = new BiffWriter(head.Length + 2 + (ranges.Length * RangeSize));
        record.Append(head.Written.Span);
        record.AppendUInt16(ranges.Length);
        foreach (RangeRef range in ranges)
        {
            record.AppendUInt16(range.Start.Row - 1);
            record.AppendUInt16(range.End.Row - 1);
            record.AppendUInt16(range.Start.Column - 1);
            record.AppendUInt16(range.End.Column - 1);
        }

        return record.ToArray();
    }

    /// <summary>
    /// Encodes one of a rule's formulas. A literal list — <c>"Yes,No"</c> — is not a formula at
    /// all in this format: it is a single string with the choices separated by NUL.
    /// </summary>
    private static byte[]? EncodeFormula(DataValidation rule, string? text, PtgEncoder encoder, Worksheet sheet)
    {
        if (string.IsNullOrEmpty(text))
            return null;

        bool isList = rule.Type == DataValidationType.List;
        if (isList && IsLiteralList(text))
            return EncodeLiteralList(text);

        // The source of a list may be a range; any other formula comes to one value, computed as
        // an array formula is. The record has no room for the values of an array constant.
        var place = new FormulaPlace(
            sheet, RangeRef.Around(rule.Ranges).Start, isList ? FormulaUse.Name : FormulaUse.Array, FormulaHome.Validation);
        return encoder.Encode(text, place) is { Constants.Length: 0 } encoded ? encoded.Tokens : null;
    }

    /// <summary>Whether a list source is a quoted set of choices rather than a reference.</summary>
    private static bool IsLiteralList(string? formula) =>
        formula is { Length: >= 2 } text && text[0] == '"' && text[^1] == '"';

    /// <summary>
    /// Packs the choices of a literal list into the one string token the format uses, which holds
    /// 255 characters.
    /// </summary>
    private static byte[]? EncodeLiteralList(string quoted)
    {
        string choices = quoted[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal).Replace(',', '\0');
        if (choices.Length > 255)
            return null;

        using var tokens = new BiffWriter(64);
        tokens.AppendByte(0x17);                // PtgStr.
        tokens.AppendShortUnicodeString(choices);
        return tokens.ToArray();
    }

    /// <summary>Writes a formula and its length; an absent one is a length of zero.</summary>
    private static void WriteFormula(BiffWriter writer, byte[]? encoded)
    {
        writer.AppendUInt16(encoded?.Length ?? 0);
        writer.AppendUInt16(0);                 // Reserved.
        if (encoded is not null)
            writer.Append(encoded);
    }

    /// <summary>Writes one message string. A single NUL is how the format spells "none".</summary>
    private static void WriteMessage(BiffWriter writer, string? text) =>
        writer.AppendUnicodeString(string.IsNullOrEmpty(text) ? "\0" : text);

    private static int MapType(DataValidationType type) => type switch
    {
        DataValidationType.Whole => 1,
        DataValidationType.Decimal => 2,
        DataValidationType.List => 3,
        DataValidationType.Date => 4,
        DataValidationType.Time => 5,
        DataValidationType.TextLength => 6,
        DataValidationType.Custom => 7,
        _ => 0,
    };

    private static int MapOperator(DataValidationOperator op) => op switch
    {
        DataValidationOperator.NotBetween => 1,
        DataValidationOperator.Equal => 2,
        DataValidationOperator.NotEqual => 3,
        DataValidationOperator.GreaterThan => 4,
        DataValidationOperator.LessThan => 5,
        DataValidationOperator.GreaterThanOrEqual => 6,
        DataValidationOperator.LessThanOrEqual => 7,
        _ => 0,
    };

    private static int MapErrorStyle(DataValidationErrorStyle style) => style switch
    {
        DataValidationErrorStyle.Warning => 1,
        DataValidationErrorStyle.Information => 2,
        _ => 0,
    };
}
