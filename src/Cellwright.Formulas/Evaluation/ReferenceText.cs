using System.Globalization;
using Cellwright.Formulas.Functions;
using Cellwright.Formulas.Parsing;

namespace Cellwright.Formulas;

/// <summary>
/// Reads the text <c>INDIRECT</c> is given. Excel takes much less there than in a formula: one
/// cell or range, a defined name, or a table with or without its columns. Brackets, operators,
/// functions and a space in front make it <c>#REF!</c>, and so does a name that stands for more than
/// a reference as it is written.
/// </summary>
internal static class ReferenceText
{
    /// <summary>The cells a text names, or none when it is no reference.</summary>
    /// <param name="context">The formula that asks.</param>
    /// <param name="text">The text.</param>
    /// <param name="isA1">Whether cells are written as <c>B3</c>, and not as <c>R3C2</c>. Names and tables are the same in both.</param>
    public static ReferenceValue? Read(EvalContext context, string text, bool isA1)
    {
        ReadOnlySpan<char> body = text.AsSpan().TrimEnd(" \n");
        if (body.IsEmpty || char.IsWhiteSpace(body[0]) || body[0] == '=')
            return null;

        int start = 0;
        Worksheet? sheet = context.Sheet;
        if (ReferenceScanner.TryScanSheetPrefix(body, ref start, out string name, out string? spanEnd, out int book))
        {
            sheet = spanEnd is null && book == 0 ? context.Workbook.Sheets.Find(name) : null;
            if (sheet is null || (body[0] != '\'' && ReferenceFunctions.NeedsAddressQuotes(name)))
                return null;
        }

        body = body[start..].TrimStart(" \n");
        bool isCells = isA1
            ? TryReadLettersAndNumbers(body, out RefPart first, out RefPart last, out bool isSpilled)
            : TryReadRowsAndColumns(body, context.Cell, out first, out last, out isSpilled);
        if (isCells)
            return context.Resolve(new FormulaRef(sheet.Id, -1, first, last, IsSpilled: isSpilled));

        string rest = body.ToString();
        if (context.Workbook.Names.Resolve(rest, sheet) is { } defined)
            return Read(context, defined);
        if (context.ResolveTable(rest) is { } table)
            return table;

        return body.Contains('[') && context.GetDynamicProgram(rest) is
            { Instructions: [{ Code: OpCode.PushTableReference } only] } program
            ? context.Resolve(program.TableReferences[only.Operand])
            : null;
    }

    /// <summary>
    /// What a name stands for, as far as it is written out: a name for a formula or for another
    /// name is no reference here. Its relative parts count from the first cell of the sheet and not
    /// from the formula, unlike everywhere else.
    /// </summary>
    private static ReferenceValue? Read(EvalContext context, DefinedName defined)
    {
        if (context.GetDynamicProgram(defined.RefersTo) is not { Instructions: [var only], Brackets.Length: 0 } program)
            return null;

        return only.Code switch
        {
            OpCode.PushReference when program.References[only.Operand] is { IsSheetSpan: false, IsExternal: false } reference =>
                context.Resolve(reference),
            OpCode.PushTableReference => context.Resolve(program.TableReferences[only.Operand]),
            OpCode.PushName when program.Strings[only.Operand] is var table &&
                context.Workbook.Names.Resolve(table, defined.Scope) is null => context.ResolveTable(table),
            _ => null,
        };
    }

    /// <summary>Reads cells the usual way: <c>B3</c>, <c>$A$1:C4</c>, <c>A:C</c>, <c>2:5</c>, <c>A1#</c>.</summary>
    private static bool TryReadLettersAndNumbers(
        ReadOnlySpan<char> text, out RefPart first, out RefPart last, out bool isSpilled)
    {
        last = default;
        isSpilled = false;
        int read = 0;
        if (!ReferenceScanner.TryScanPart(text, ref read, out first))
            return false;

        ReadOnlySpan<char> rest = text[read..].TrimStart(" \n");
        if (rest is [':', ..])
        {
            rest = rest[1..].TrimStart(" \n");
            read = 0;
            return ReferenceScanner.TryScanPart(rest, ref read, out last) && read == rest.Length && last.Kind == first.Kind;
        }

        isSpilled = rest is "#";
        return first.Kind == RefPartKind.Cell && (isSpilled || rest.IsEmpty);
    }

    /// <summary>
    /// Reads cells by the numbers of their rows and columns: <c>R3C2</c>, <c>R[-1]C</c>, <c>R2:R5</c>,
    /// <c>C[1]</c>. A number in brackets counts from the formula and goes round the edge of the sheet.
    /// </summary>
    private static bool TryReadRowsAndColumns(
        ReadOnlySpan<char> text, CellRef origin, out RefPart first, out RefPart last, out bool isSpilled)
    {
        last = default;
        isSpilled = text is [.., '#'];
        if (isSpilled)
            text = text[..^1].TrimEnd(" \n");

        int read = 0;
        if (!TryReadPart(text, ref read, origin, out first))
            return false;
        if (read == text.Length)
        {
            // A whole row or column ends in itself.
            last = first.Kind == RefPartKind.Cell ? default : first;
            return !isSpilled || first.Kind == RefPartKind.Cell;
        }

        if (isSpilled)
            return false;

        ReadOnlySpan<char> rest = text[read..].TrimStart(" \n");
        if (rest is [':', ..])
        {
            rest = rest[1..].TrimStart(" \n");
            read = 0;
            if (TryReadPart(rest, ref read, origin, out last) && read == rest.Length && last.Kind == first.Kind)
                return true;
        }

        return TryReadSpans(text, origin, out first, out last);
    }

    /// <summary>One cell, one whole row or one whole column.</summary>
    private static bool TryReadPart(ReadOnlySpan<char> text, ref int read, CellRef origin, out RefPart part)
    {
        bool hasRow = TryReadNumber(text, ref read, 'R', origin.Row, SheetLimits.MaxRow, out int row, out _);
        bool hasColumn = TryReadNumber(text, ref read, 'C', origin.Column, SheetLimits.MaxColumn, out int column, out _);
        RefPartKind kind = !hasRow ? RefPartKind.Column : hasColumn ? RefPartKind.Cell : RefPartKind.Row;
        part = new RefPart(kind, row, column, true, true);
        return hasRow || hasColumn;
    }

    /// <summary>
    /// The other way to write a range, rows first and then columns: <c>R2:R5C1:C3</c>. Either of
    /// them may be a single one, but two take plain numbers, and no space anywhere.
    /// </summary>
    private static bool TryReadSpans(ReadOnlySpan<char> text, CellRef origin, out RefPart first, out RefPart last)
    {
        int read = 0;
        first = last = default;
        if (!TryReadSpan(text, ref read, 'R', origin.Row, SheetLimits.MaxRow, out int row, out int lastRow) ||
            !TryReadSpan(text, ref read, 'C', origin.Column, SheetLimits.MaxColumn, out int column, out int lastColumn) ||
            read != text.Length)
        {
            return false;
        }

        first = new RefPart(RefPartKind.Cell, row, column, true, true);
        last = new RefPart(RefPartKind.Cell, lastRow, lastColumn, true, true);
        return true;
    }

    private static bool TryReadSpan(
        ReadOnlySpan<char> text, ref int read, char letter, int origin, int limit, out int first, out int last)
    {
        bool isRead = TryReadNumber(text, ref read, letter, origin, limit, out first, out bool isPlain);
        last = first;
        if (!isRead || read == text.Length || text[read] != ':')
            return isRead;

        read++;
        return TryReadNumber(text, ref read, letter, origin, limit, out last, out bool isLastPlain) && isPlain && isLastPlain;
    }

    /// <summary>
    /// The number of a row or a column behind its letter. Without one it is the row or the column
    /// of the formula, and so it is with brackets that have nothing or only a sign in them.
    /// </summary>
    private static bool TryReadNumber(
        ReadOnlySpan<char> text, ref int read, char letter, int origin, int limit, out int number, out bool isPlain)
    {
        number = origin;
        isPlain = false;
        if (read == text.Length || char.ToUpperInvariant(text[read]) != letter)
            return false;

        int start = read + 1;
        if (start < text.Length && text[start] == '[')
        {
            int length = text[start..].IndexOf(']') - 1;
            if (length < 0)
                return false;

            ReadOnlySpan<char> inside = text.Slice(start + 1, length);
            bool isBack = inside is ['-', ..];
            if (inside is ['-' or '+', ..])
                inside = inside[1..];
            int moved = 0;
            if (!inside.IsEmpty && (!int.TryParse(inside, NumberStyles.None, CultureInfo.InvariantCulture, out moved) || moved >= limit))
                return false;

            number += isBack ? -moved : moved;
            number += number < 1 ? limit : number > limit ? -limit : 0;
            read = start + length + 2;
            return true;
        }

        int end = start;
        while (end < text.Length && char.IsAsciiDigit(text[end]))
            end++;
        read = end;
        if (end == start)
            return true;

        // A number past the edge is still one, and there is no such row or column.
        isPlain = true;
        if (!int.TryParse(text[start..end], NumberStyles.None, CultureInfo.InvariantCulture, out number) || number > limit)
            number = 0;
        return true;
    }
}
