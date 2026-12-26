using System.Globalization;
using System.Text;

namespace Cellwright;

/// <summary>
/// Textual surgery on the formulas the model stores as strings: renaming a sheet and moving
/// references when rows or columns are inserted or deleted.
/// </summary>
/// <remarks>
/// The formula engine lives in a separate package, so the core cannot compile a formula to
/// rewrite it. Working on the text instead keeps structural editing available to everyone and
/// keeps a round trip faithful: whatever the walker does not recognize is copied byte for byte,
/// so spacing, casing and exotic syntax survive untouched.
/// </remarks>
internal static class FormulaText
{
    /// <summary>
    /// Rewrites every <c>Sheet!</c> prefix naming <paramref name="oldName"/> so that it names
    /// <paramref name="newName"/>, be it in front of a cell or of a name. Returns the original
    /// instance when nothing matched.
    /// </summary>
    public static string? RenameSheet(string? formula, string oldName, string newName)
    {
        if (string.IsNullOrEmpty(formula) || !formula.Contains('!'))
            return formula;

        var rewriter = new SheetRenamer(oldName, newName);
        return Rewrite(formula, ref rewriter);
    }

    /// <summary>
    /// Rebinds structured references, and tables named as a whole, without interpreting literal
    /// text or column headers.
    /// </summary>
    public static string? RenameTables(string? formula, IReadOnlyDictionary<string, string> names)
    {
        if (names.Count == 0 || string.IsNullOrEmpty(formula))
            return formula;

        formula = RespellTables(formula, word => names.GetValueOrDefault(word));
        if (!formula.Contains('['))
            return formula;

        ReadOnlySpan<char> text = formula;
        StringBuilder? result = null;
        int copied = 0;
        int position = 0;
        while (NextTable(text, ref position, out int start, out int bracket))
        {
            if (start == bracket || !names.TryGetValue(formula[start..bracket], out string? replacement))
                continue;
            result ??= new StringBuilder(formula.Length);
            result.Append(text[copied..start]).Append(replacement);
            copied = bracket;
        }
        return result is null ? formula : result.Append(text[copied..]).ToString();
    }

    /// <summary>Respells the tables that are named as a whole, as in <c>SUM(Sales)</c>.</summary>
    /// <param name="formula">Formula text without the leading <c>=</c>.</param>
    /// <param name="spelling">
    /// What to write in place of a word, or <see langword="null"/> for one that names no table. It
    /// is asked about the words that stand alone: neither called nor local to <c>LET</c> or
    /// <c>LAMBDA</c>, without a sheet in front and without brackets behind.
    /// </param>
    public static string RespellTables(string formula, Func<string, string?> spelling)
    {
        var rewriter = new TableRespeller(spelling);
        return Rewrite(formula, ref rewriter);
    }

    // A bare [@Column] belongs to the table containing the formula. Its explicit counterpart
    // may occur anywhere in the workbook. The caller treats these two sets separately.
    internal static string? RenameColumn(string? formula, ExcelTable? table, string oldName, string newName)
    {
        if (string.IsNullOrEmpty(formula) || !formula.Contains('['))
            return formula;
        ReadOnlySpan<char> text = formula;
        StringBuilder? result = null;
        int copied = 0;
        int position = 0;
        while (NextTable(text, ref position, out int start, out int bracket))
        {
            ReadOnlySpan<char> name = text[start..bracket];
            if (table is null ? !name.IsEmpty :
                name.IsEmpty || (!name.Equals(table.Name, StringComparison.OrdinalIgnoreCase) &&
                                 !name.Equals(table.DisplayName, StringComparison.OrdinalIgnoreCase)))
                continue;

            for (int i = bracket; i < position; i++)
            {
                if (text[i] != '[')
                    continue;
                int begin = i + 1;
                if (begin < position && text[begin] == '@')
                    begin++;
                if (begin >= position || text[begin] is '[' or '#')
                    continue;
                int end = begin;
                while (end < position && text[end] != ']')
                    end += text[end] == '\'' ? 2 : 1;
                if (end >= position)
                    break;
                bool nested = i != bracket;
                i = end;
                if (!text[begin..end].Equals(oldName, StringComparison.OrdinalIgnoreCase))
                    continue;

                result ??= new StringBuilder(formula.Length);
                result.Append(text[copied..begin]);
                bool wrap = !nested && newName.AsSpan().ContainsAny(',', ':');
                if (wrap)
                    result.Append('[');
                result.Append(newName);
                if (wrap)
                    result.Append(']');
                copied = end;
            }
        }
        return result is null ? formula : result.Append(text[copied..]).ToString();
    }

    /// <summary>
    /// Writes the this-row shorthand out in full: <c>Sales[@Qty]</c> becomes
    /// <c>Sales[[#This Row],[Qty]]</c>. Excel takes the short form from a keyboard only. In a
    /// file it reads <c>[@Qty]</c> as <c>#REF!</c> and refuses to open <c>[@[Qty]:[Price]]</c>.
    /// </summary>
    /// <remarks>
    /// The long form needs no table name in front of it either: inside a table Excel supplies
    /// the name itself. Nothing undoes this on reading, because formulas from Excel's own files
    /// have always reached the model in the long form.
    /// </remarks>
    public static string ExpandThisRow(string formula)
    {
        if (!formula.Contains("[@", StringComparison.Ordinal))
            return formula;

        ReadOnlySpan<char> text = formula;
        StringBuilder? result = null;
        int copied = 0;
        int position = 0;
        while (NextTable(text, ref position, out _, out int bracket))
        {
            if (!text[bracket..position].StartsWith("[@") || text[position - 1] != ']')
                continue;

            ReadOnlySpan<char> columns = text[(bracket + 2)..(position - 1)].Trim();
            result ??= new StringBuilder(formula.Length + 16);
            result.Append(text[copied..bracket]);
            if (columns.IsEmpty)
                result.Append("[#This Row]");
            else if (columns[0] == '[')
                result.Append("[[#This Row],").Append(columns).Append(']');
            else
                result.Append("[[#This Row],[").Append(columns).Append("]]");
            copied = position;
        }

        return result is null ? formula : result.Append(text[copied..]).ToString();
    }

    internal static string EscapeColumn(string name)
    {
        var escaped = new StringBuilder(name.Length);
        foreach (char c in name)
        {
            if (c is '[' or ']' or '#' or '@' or '\'')
                escaped.Append('\'');
            escaped.Append(c);
        }
        return escaped.ToString();
    }

    private static bool NextTable(ReadOnlySpan<char> text, ref int position, out int start, out int bracket)
    {
        while (position < text.Length)
        {
            if (text[position] == '"')
            {
                position = SkipStringLiteral(text, position);
                continue;
            }
            if (text[position] is '\'' or '[')
            {
                int probe = position;
                if (ReferenceScanner.TryScanSheetPrefix(text, ref probe, out _, out _, out _))
                {
                    position = probe;
                    continue;
                }
            }
            if (text[position] != '[')
            {
                position++;
                continue;
            }
            start = bracket = position;
            position = SkipBracketedReference(text, bracket);
            while (start > 0 && ReferenceScanner.IsNameChar(text[start - 1], first: false))
                start--;
            if (start == 0 || text[start - 1] is not (']' or '!'))
                return true;
        }
        start = bracket = -1;
        return false;
    }

    /// <summary>
    /// Moves the references of a formula the way inserting or deleting rows or columns moves
    /// them. References into deleted cells become <c>#REF!</c>.
    /// </summary>
    /// <param name="formula">Formula text without the leading <c>=</c>.</param>
    /// <param name="shift">What moved, where, and on which sheet.</param>
    /// <param name="ownSheet">
    /// Name of the sheet the formula lives on, so that references written without a prefix are
    /// known to point at it.
    /// </param>
    public static string? Shift(string? formula, in ReferenceShift shift, string ownSheet)
    {
        if (string.IsNullOrEmpty(formula))
            return formula;

        var rewriter = new ReferenceShifter(shift, ownSheet);
        return Rewrite(formula, ref rewriter);
    }

    /// <summary>
    /// Copies a formula from one cell to another, moving only the relative axes of its A1
    /// references. This is the semantics Excel uses for formulas attached to a range, such as
    /// conditional-format conditions written relative to the range's top-left cell.
    /// </summary>
    public static string? Translate(string? formula, CellRef from, CellRef to)
    {
        if (string.IsNullOrEmpty(formula) || from == to)
            return formula;

        var rewriter = new RelativeReferenceTranslator(to.Row - from.Row, to.Column - from.Column);
        return Rewrite(formula, ref rewriter);
    }

    /// <summary>Renders a sheet name as a formula prefix, in apostrophes where it needs them.</summary>
    public static string QuoteSheetName(string name)
    {
        if (!NeedsQuoting(name))
            return name;
        return $"'{name.Replace("'", "''", StringComparison.Ordinal)}'";
    }

    /// <summary>
    /// Renders a full prefix — book index, sheet, optional span end — quoted the way Excel
    /// quotes them: one pair of apostrophes around everything, bracket included.
    /// </summary>
    public static string QuotePrefix(int externalBook, string sheetName, string? spanEnd)
    {
        string book = externalBook > 0 ? $"[{externalBook}]" : "";
        string body = spanEnd is null ? sheetName : $"{sheetName}:{spanEnd}";
        if (!NeedsQuoting(sheetName) && (spanEnd is null || !NeedsQuoting(spanEnd)))
            return book + body;
        return $"'{(book + body).Replace("'", "''", StringComparison.Ordinal)}'";
    }

    /// <summary>
    /// Whether a sheet name has to stand in apostrophes: anything with a character that is no
    /// letter, digit or underscore, and whatever begins like a number, a cell or a logical value.
    /// </summary>
    /// <remarks>
    /// Excel refuses a file over a bare <c>R2D2!A1</c>, <c>TRUE!A1</c> or <c>«Total»!A1</c>, and
    /// reads apostrophes that were not needed without a word.
    /// </remarks>
    private static bool NeedsQuoting(string name)
    {
        foreach (char c in name)
        {
            if (!char.IsAsciiDigit(c) && !char.IsLetter(c) && c != '_')
                return true;
        }

        return name.Length > 0 && (char.IsAsciiDigit(name[0]) || BeginsLikeCell(name) ||
            name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) ||
            name.Equals("FALSE", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Whether a name is a cell, <c>B7</c>, or begins as one in the other notation, <c>R2C3</c>.</summary>
    private static bool BeginsLikeCell(string name)
    {
        int position = 0;
        if (ReferenceScanner.TryScanPart(name, ref position, out RefPart part) && part.Kind == RefPartKind.Cell)
            return true;

        // R and C alone, RC, and either of them with a number behind it.
        int i = name[0] is 'R' or 'r' ? 1 : 0;
        if (i < name.Length && name[i] is 'C' or 'c')
            i++;
        return i > 0 && (i == name.Length || char.IsAsciiDigit(name[i]));
    }

    /// <summary>
    /// Walks the text once, handing every A1 reference to the rewriter and copying everything
    /// else. String literals are skipped whole so that a range written inside one is left
    /// alone, and identifiers are consumed whole so that <c>LOG10</c> is never read as a cell.
    /// </summary>
    private static string Rewrite<TRewriter>(string formula, ref TRewriter rewriter)
        where TRewriter : struct, IReferenceRewriter
    {
        ReadOnlySpan<char> text = formula;
        StringBuilder? builder = null;
        int copied = 0;
        int position = 0;

        // After LET(a,…,b,… the text a:b names two variables. It would read as two columns here.
        List<Range>? locals = FormulaLocals.Find(formula);
        bool hasPrefix = formula.Contains('!');
        int nextLocal = 0;

        while (position < text.Length)
        {
            while (nextLocal < locals?.Count && locals[nextLocal].Start.Value < position)
                nextLocal++;
            if (nextLocal < locals?.Count && locals[nextLocal].Start.Value == position)
            {
                position = locals[nextLocal].End.Value;
                continue;
            }

            char c = text[position];
            switch (c)
            {
                case '"':
                    position = SkipStringLiteral(text, position);
                    continue;

                case '#':
                    position = SkipErrorLiteral(text, position);
                    continue;

                case '[' when !StartsSheetPrefix(text, position):
                    // A structured-reference column may itself look exactly like an A1 cell
                    // (Table1[A1], [@B2]). It is a name, not a coordinate to translate. An
                    // external-book prefix such as [1]Data! is deliberately left to the normal
                    // reference scanner below.
                    position = SkipBracketedReference(text, position);
                    continue;

                default:
                    break;
            }

            if (!CouldStartReference(c))
            {
                position++;
                continue;
            }

            int start = position;
            if (!TryScanReference(text, ref position, out ReferenceToken token) &&
                (!hasPrefix || !TryScanQualifiedName(text, ref position, out token)) &&
                (!TRewriter.TakesNames || !TryScanName(text, ref position, out token)))
            {
                position = SkipIdentifier(text, start);
                continue;
            }

            if (!rewriter.Rewrite(ref token))
                continue;

            builder ??= new StringBuilder(formula.Length + 8);
            builder.Append(text[copied..start]);
            token.AppendTo(builder);
            copied = position;
        }

        if (builder is null)
            return formula;

        builder.Append(text[copied..]);
        return builder.ToString();
    }

    /// <summary>
    /// Reads a complete reference: optional sheet prefix, one part, and for a range the colon
    /// and a matching second part. A bare column or row is only a reference inside a range,
    /// and an identifier in front of <c>(</c> is a function call.
    /// </summary>
    internal static bool TryScanReference(ReadOnlySpan<char> text, ref int position, out ReferenceToken token)
    {
        token = default;
        int i = position;
        int probe = i;
        string? spanEnd = null;
        int externalBook = 0;
        string? sheet =
            ReferenceScanner.TryScanSheetPrefix(text, ref probe, out string parsed, out spanEnd, out externalBook)
                ? parsed
                : null;
        if (sheet is not null)
            i = probe;

        if (!ReferenceScanner.TryScanPart(text, ref i, out RefPart start))
            return false;

        RefPart end = default;
        int afterJoint = i;
        if (ReferenceScanner.TryScanJoint(text, ref afterJoint, out RangeTrim trim) &&
            ReferenceScanner.TryScanPart(text, ref afterJoint, out RefPart second) && second.Kind == start.Kind)
        {
            end = second;
            i = afterJoint;
        }

        if (start.Kind != RefPartKind.Cell && end.Kind == RefPartKind.None)
            return false;
        if (sheet is null && end.Kind == RefPartKind.None && i < text.Length && text[i] == '(')
            return false;

        token = new ReferenceToken
        {
            SheetName = sheet,
            SheetSpanEnd = spanEnd,
            ExternalBook = externalBook,
            Start = start,
            End = end,
            Trim = end.Kind == RefPartKind.None ? RangeTrim.None : trim,
        };
        position = i;
        return true;
    }

    /// <summary>
    /// Reads a name with the sheet it is seen from in front, <c>Sheet1!Rate</c>, unless that is a
    /// sheet of another workbook, <c>[1]Sheet1!Rate</c>.
    /// </summary>
    private static bool TryScanQualifiedName(ReadOnlySpan<char> text, ref int position, out ReferenceToken token)
    {
        token = default;
        int start = position;
        if (!ReferenceScanner.TryScanSheetPrefix(text, ref start, out string sheet, out string? spanEnd, out int externalBook) ||
            spanEnd is not null || externalBook > 0 || (position > 0 && text[position - 1] == ']'))
        {
            return false;
        }

        int end = start;
        while (end < text.Length && ReferenceScanner.IsNameChar(text[end], end == start))
            end++;
        if (end == start || (end < text.Length && text[end] == '('))
            return false;

        token = new ReferenceToken { SheetName = sheet, Name = text[start..end].ToString() };
        position = end;
        return true;
    }

    /// <summary>Reads a name that stands alone: no call, no part of a table, nothing seen from another sheet.</summary>
    private static bool TryScanName(ReadOnlySpan<char> text, ref int position, out ReferenceToken token)
    {
        token = default;
        int end = position;
        while (end < text.Length && ReferenceScanner.IsNameChar(text[end], end == position))
            end++;
        if (end == position || (end < text.Length && text[end] is '(' or '[' or '!') ||
            (position > 0 && text[position - 1] == '!'))
        {
            return false;
        }

        token = new ReferenceToken { Name = text[position..end].ToString() };
        position = end;
        return true;
    }

    /// <summary>Skips a string literal, honouring the doubled quote that escapes one.</summary>
    internal static int SkipStringLiteral(ReadOnlySpan<char> text, int position)
    {
        int i = position + 1;
        while (i < text.Length)
        {
            if (text[i] != '"')
            {
                i++;
                continue;
            }

            if (i + 1 < text.Length && text[i + 1] == '"')
            {
                i += 2;
                continue;
            }

            return i + 1;
        }

        return text.Length;
    }

    private static bool StartsSheetPrefix(ReadOnlySpan<char> text, int position)
    {
        int probe = position;
        return ReferenceScanner.TryScanSheetPrefix(
            text, ref probe, out _, out _, out _);
    }

    /// <summary>Skips square brackets and everything nested in them.</summary>
    internal static int SkipBracketedReference(ReadOnlySpan<char> text, int position)
    {
        int depth = 0;
        for (int i = position; i < text.Length; i++)
        {
            if (text[i] == '\'' && i + 1 < text.Length)
            {
                // Structured-reference column names use an apostrophe to escape the next
                // bracket (and other special characters).
                i++;
                continue;
            }

            if (text[i] == '[')
            {
                depth++;
            }
            else if (text[i] == ']' && --depth == 0)
            {
                return i + 1;
            }
        }

        return text.Length;
    }

    /// <summary>Skips <c>#REF!</c>, <c>#N/A</c> and friends, which would otherwise read as names.</summary>
    internal static int SkipErrorLiteral(ReadOnlySpan<char> text, int position)
    {
        int i = position + 1;
        while (i < text.Length && (char.IsAsciiLetterOrDigit(text[i]) || text[i] is '/' or '!' or '?' or '_'))
            i++;
        return i;
    }

    private static int SkipIdentifier(ReadOnlySpan<char> text, int position)
    {
        int i = position;
        while (i < text.Length && (ReferenceScanner.IsNameChar(text[i], first: false) || text[i] is '$' or '\''))
            i++;
        return Math.Max(i, position + 1);
    }

    private static bool CouldStartReference(char c) =>
        char.IsAsciiLetterOrDigit(c) || c is '$' or '_' or '\\' or '\'' or '[' || c > 127;

    /// <summary>One A1 reference found in formula text, in the form a rewriter can edit.</summary>
    internal struct ReferenceToken
    {
        /// <summary>Sheet the reference names, or <see langword="null"/> when it carries no prefix.</summary>
        public string? SheetName;

        /// <summary>Last sheet of a 3-D span, or <see langword="null"/>.</summary>
        public string? SheetSpanEnd;

        /// <summary>One-based external book index of a <c>[N]Sheet!</c> prefix, or 0.</summary>
        public int ExternalBook;

        /// <summary>The name that stands in place of cells, or <see langword="null"/>.</summary>
        public string? Name;

        /// <summary>Top-left part of the reference.</summary>
        public RefPart Start;

        /// <summary>Bottom-right part, or <see cref="RefPartKind.None"/> for a single cell.</summary>
        public RefPart End;

        /// <summary>Which empty edges of the range are left out.</summary>
        public RangeTrim Trim;

        /// <summary>Set by a rewriter when the reference no longer has a target.</summary>
        public bool IsBroken;

        public readonly void AppendTo(StringBuilder builder)
        {
            if (IsBroken)
            {
                builder.Append(ExcelError.Reference.ToText());
                return;
            }

            if (SheetName is { } sheet)
                builder.Append(QuotePrefix(ExternalBook, sheet, SheetSpanEnd)).Append('!');

            builder.Append(Name);
            AppendPart(builder, Start);
            if (End.Kind != RefPartKind.None)
                AppendPart(builder.Append(Trim.ToOperator()), End);
        }

        private static void AppendPart(StringBuilder builder, RefPart part)
        {
            if (part.Kind is RefPartKind.Cell or RefPartKind.Column)
            {
                if (part.ColumnAbsolute)
                    builder.Append('$');
                builder.Append(ColumnName.Format(part.Column));
            }

            if (part.Kind is RefPartKind.Cell or RefPartKind.Row)
            {
                if (part.RowAbsolute)
                    builder.Append('$');
                builder.Append(part.Row.ToString(CultureInfo.InvariantCulture));
            }
        }
    }

    /// <summary>Edits one reference; returns whether the text has to be replaced.</summary>
    private interface IReferenceRewriter
    {
        /// <summary>Whether names without a sheet in front of them are handed over too.</summary>
        public static virtual bool TakesNames => false;

        public bool Rewrite(ref ReferenceToken token);
    }

    private readonly struct TableRespeller(Func<string, string?> spelling) : IReferenceRewriter
    {
        public static bool TakesNames => true;

        public bool Rewrite(ref ReferenceToken token)
        {
            if (token.SheetName is not null || token.Name is not { } name || spelling(name) is not { } replacement)
                return false;

            token.Name = replacement;
            return true;
        }
    }

    internal static string? RemoveSheet(string? formula, Worksheet removed)
    {
        if (string.IsNullOrEmpty(formula) || !formula.Contains('!'))
            return formula;
        var rewriter = new SheetRemover(removed);
        return Rewrite(formula, ref rewriter);
    }

    private readonly struct SheetRemover(Worksheet removed) : IReferenceRewriter
    {
        public bool Rewrite(ref ReferenceToken token)
        {
            if (token.ExternalBook > 0 || token.SheetName is null)
                return false;
            bool first = string.Equals(token.SheetName, removed.Name, StringComparison.OrdinalIgnoreCase);
            bool last = string.Equals(token.SheetSpanEnd, removed.Name, StringComparison.OrdinalIgnoreCase);
            if (!first && !last)
                return false;

            // While the sheet is still in the list, move a 3-D endpoint one step inwards.
            if (token.SheetSpanEnd is not null && first != last)
            {
                SheetCollection sheets = removed.Workbook.Sheets;
                string other = first ? token.SheetSpanEnd : token.SheetName;
                int index = sheets.IndexOf(removed);
                if (sheets.Find(other) is { } survivor)
                {
                    string next = sheets[index + Math.Sign(sheets.IndexOf(survivor) - index)].Name;
                    if (first)
                        token.SheetName = next;
                    else
                        token.SheetSpanEnd = next;
                    if (string.Equals(token.SheetName, token.SheetSpanEnd, StringComparison.OrdinalIgnoreCase))
                        token.SheetSpanEnd = null;
                    return true;
                }
            }
            token.IsBroken = true;
            return true;
        }
    }

    private readonly struct SheetRenamer(string oldName, string newName) : IReferenceRewriter
    {
        public bool Rewrite(ref ReferenceToken token)
        {
            // A sheet in another book keeps its name whatever this one renames its own to.
            if (token.ExternalBook > 0)
                return false;

            bool renamed = false;
            if (string.Equals(token.SheetName, oldName, StringComparison.OrdinalIgnoreCase))
            {
                token.SheetName = newName;
                renamed = true;
            }

            if (string.Equals(token.SheetSpanEnd, oldName, StringComparison.OrdinalIgnoreCase))
            {
                token.SheetSpanEnd = newName;
                renamed = true;
            }

            return renamed;
        }
    }

    private readonly struct ReferenceShifter(ReferenceShift shift, string ownSheet) : IReferenceRewriter
    {
        public bool Rewrite(ref ReferenceToken token)
        {
            // A 3-D span names one rectangle across many sheets with their own geometries;
            // no single shift is right for all of them, so the text stays as written. A cell
            // of another book is not this book's to move either, and a name does not move.
            if (token.SheetSpanEnd is not null || token.ExternalBook > 0 || token.Name is not null)
                return false;

            string sheet = token.SheetName ?? ownSheet;
            if (!string.Equals(sheet, shift.SheetName, StringComparison.OrdinalIgnoreCase))
                return false;

            return shift.Apply(ref token.Start, ref token.End, out token.IsBroken);
        }
    }

    /// <summary>Moves the unanchored row and column coordinates as a copied formula moves.</summary>
    private readonly struct RelativeReferenceTranslator(int rows, int columns) : IReferenceRewriter
    {
        public bool Rewrite(ref ReferenceToken token)
        {
            RefPart start = token.Start;
            RefPart end = token.End;
            bool changed = Translate(ref start, out bool broken);
            if (!broken && end.Kind != RefPartKind.None)
                changed |= Translate(ref end, out broken);

            if (!changed)
                return false;

            token.Start = start;
            token.End = end;
            token.IsBroken = broken;
            return true;
        }

        private bool Translate(ref RefPart part, out bool broken)
        {
            broken = false;
            int row = part.Row;
            int column = part.Column;

            if ((part.Kind is RefPartKind.Cell or RefPartKind.Row) && !part.RowAbsolute)
                row += rows;
            if ((part.Kind is RefPartKind.Cell or RefPartKind.Column) && !part.ColumnAbsolute)
                column += columns;

            if (((part.Kind is RefPartKind.Cell or RefPartKind.Row) && !SheetLimits.IsValidRow(row)) ||
                ((part.Kind is RefPartKind.Cell or RefPartKind.Column) && !SheetLimits.IsValidColumn(column)))
            {
                broken = true;
                return true;
            }

            if (row == part.Row && column == part.Column)
                return false;

            part = part with { Row = row, Column = column };
            return true;
        }
    }
}
