using System.Globalization;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Reading;

namespace Cellwright.Xls.Formulas;

/// <summary>
/// Turns the encoded form of a formula back into text. The binary formats store a formula as a
/// parse tree in reverse Polish order — a sequence of "parsed thing" tokens — and this walks it,
/// rebuilding the infix expression a person would recognise.
/// </summary>
/// <remarks>
/// The output has to be text the library's own parser accepts, since that is what recalculates
/// it afterwards. Where the two dialects differ the decoder writes the modern spelling. How the
/// tokens read was checked against Excel: its own books in each of the formats next to the text
/// it gives the same formulas in an .xlsx file. See <c>docs/xls.md</c>.
/// </remarks>
internal sealed class PtgDecoder(XlsGlobals globals, IReadOnlyList<string> sheetNames)
{
    /// <summary>Most bytes of tokens a formula has. Excel stops at a quarter of this.</summary>
    private const int MaxLength = 65_536;

    /// <summary>The number of the function that calls whatever its first operand names.</summary>
    private const int NamedFunction = 255;

    private readonly InfixWriter _writer = new();

    /// <summary>Whether the text holds a name in the spelling files have for it, <c>_xlpm.x</c>.</summary>
    private bool _hasFileSpelling;

    /// <summary>
    /// Tables by the number a <c>PtgList</c> names them with, filled as the binary package's
    /// table parts are read. Empty for every other format, which has no such token.
    /// </summary>
    public Dictionary<uint, ExcelTable> Tables { get; } = [];

    /// <summary>
    /// The books that links lead to. Excel 5 lists them for every sheet anew, later formats once
    /// for the workbook.
    /// </summary>
    public IReadOnlyList<XlsSupBook> Books { get; set; } = globals.SupBooks;

    /// <summary>
    /// Decodes an expression to text. Returns <see langword="null"/> when the token stream holds
    /// something the decoder does not understand, so the caller can fall back to the cached value.
    /// </summary>
    /// <param name="tokens">The token stream.</param>
    /// <param name="constants">What follows it, where the array constants keep their values.</param>
    /// <param name="anchor">Cell that relative references are measured from.</param>
    /// <param name="home">What the formula belongs to.</param>
    public string? Decode(
        ReadOnlySpan<byte> tokens,
        ReadOnlySpan<byte> constants,
        CellRef anchor,
        FormulaHome home = FormulaHome.Cell)
    {
        if (tokens.IsEmpty || tokens.Length > MaxLength)
            return null;

        _writer.Clear();
        _hasFileSpelling = false;
        var reader = new PtgReader(tokens, constants, globals, anchor, home);
        try
        {
            while (!reader.IsAtEnd)
            {
                // Tokens below 0x20 are the operators and literals, identified outright. From
                // 0x20 up, the two bits above the low five carry the operand class — value,
                // reference or array — which matters only to an evaluator, so the low five bits
                // say which token this is.
                byte token = reader.ReadByte();
                if (!(token < 0x20 ? ReadPlain(ref reader, token) : ReadClassed(ref reader, token & 0x1F)))
                    return null;
            }
        }
        catch (ArgumentOutOfRangeException)
        {
            // A truncated or malformed token stream is a broken file, not a bug worth crashing
            // the load over; the cell keeps its cached value instead.
            return null;
        }

        string? text = _writer.Finish();
        return text is not null && _hasFileSpelling ? FutureFunctions.UnqualifyAll(text, IsName) : text;
    }

    /// <summary>Handles the tokens below 0x20: operators, literals and the control hints.</summary>
    private bool ReadPlain(ref PtgReader reader, byte token)
    {
        switch (token)
        {
            case 0x03: return _writer.AddBinary("+", Binding.Sum);
            case 0x04: return _writer.AddBinary("-", Binding.Sum);
            case 0x05: return _writer.AddBinary("*", Binding.Product);
            case 0x06: return _writer.AddBinary("/", Binding.Product);
            case 0x07: return _writer.AddBinary("^", Binding.Power);
            case 0x08: return _writer.AddBinary("&", Binding.Concatenation);
            case 0x09: return _writer.AddBinary("<", Binding.Comparison);
            case 0x0A: return _writer.AddBinary("<=", Binding.Comparison);
            case 0x0B: return _writer.AddBinary("=", Binding.Comparison);
            case 0x0C: return _writer.AddBinary(">=", Binding.Comparison);
            case 0x0D: return _writer.AddBinary(">", Binding.Comparison);
            case 0x0E: return _writer.AddBinary("<>", Binding.Comparison);
            case 0x0F: return _writer.AddBinary(" ", Binding.Intersection);
            case 0x10: return _writer.AddBinary(",", Binding.Union);
            case 0x11: return _writer.AddBinary(":", Binding.Range);

            // PtgUplus is 0x12 and PtgUminus 0x13, not the other way round (MS-XLS 2.5.198.93
            // and 2.5.198.95). Swapping them flips the sign of every unary term in the file.
            case 0x12: return _writer.AddPrefix("+");
            case 0x13: return _writer.AddPrefix("-");
            case 0x14: return _writer.AddPostfix("%");

            case 0x15: // PtgParen: the file remembers where a person typed brackets.
                return _writer.AddBrackets();

            case 0x16: // PtgMissArg: an argument left empty, as in IF(A1,,2).
                return Add("");

            case 0x17: // PtgStr.
                return Add(PtgReader.Quoted(reader.ReadText()));

            // The one byte the formats spend differently. The binary package puts PtgList here, a
            // structured reference; before it these are the names by row and column headings that
            // Excel 97 had, which come to nothing without the sheet's headings.
            case 0x18:
                return globals.Version == BiffVersion.Biff12 && Add(ReadTableReference(ref reader));

            case 0x19: // PtgAttr: control and display hints.
                return ReadAttribute(ref reader);

            case 0x1C: // PtgErr.
                return Add(BiffValues.DecodeError(reader.ReadByte()).ToText());

            case 0x1D: // PtgBool.
                return Add(PtgReader.LogicalText(reader.ReadByte()));

            case 0x1E: // PtgInt.
                return Add(reader.ReadUInt16().ToString(CultureInfo.InvariantCulture));

            case 0x1F: // PtgNum.
                return Add(PtgReader.NumberText(reader.ReadDouble()));

            // PtgExp, 0x01, repeats a formula stated elsewhere and is resolved by the caller.
            // PtgTbl, 0x02, is a What-If data table, which has no text form.
            default:
                return false;
        }
    }

    /// <summary>
    /// Handles the tokens from 0x20 up, whose id sits in the low five bits: the references, the
    /// names and the function calls.
    /// </summary>
    private bool ReadClassed(ref PtgReader reader, int id)
    {
        switch (id)
        {
            case 0x00: // PtgArray: the values follow the token stream.
                return Add(reader.ReadArray());

            case 0x01: // PtgFunc: a built-in function with a fixed number of arguments.
                {
                    var index = (ushort)reader.ReadUInt16();
                    int arguments = PtgFunctions.GetArgumentCount(index);
                    return arguments >= 0 && PtgFunctions.GetName(index) is { } name && _writer.AddCall(name, arguments);
                }

            case 0x02: // PtgFuncVar: the argument count is in the record.
                {
                    // Excel 5 took no more than 30 and kept a mark in the top bit.
                    int arguments = reader.ReadByte() & (globals.Version < BiffVersion.Biff8 ? 0x7F : 0xFF);
                    int index = reader.ReadUInt16() & 0x7FFF;
                    if (index == NamedFunction)
                        return _writer.AddCallOfOperand(arguments);

                    return PtgFunctions.GetName((ushort)index) is { } name && _writer.AddCall(name, arguments);
                }

            case 0x03: // PtgName.
                return AddName(NameAt(reader.ReadName()));

            case 0x04: // PtgRef.
                return Add(reader.ReadCell(isOffset: false));

            case 0x05: // PtgArea.
                return Add(reader.ReadArea(isOffset: false));

            // An expression that comes to a reference, which follows; in front of it stands what
            // it comes to, if that was known: rectangles, an error, nothing for lack of memory.
            case 0x06: // PtgMemArea.
                reader.Skip(6);
                reader.SkipRectangles();
                return true;

            case 0x07: // PtgMemErr.
            case 0x08: // PtgMemNoMem.
                reader.Skip(6);
                return true;

            case 0x09: // PtgMemFunc: the reference is worked out each time.
            case 0x0E: // PtgMemAreaN.
            case 0x0F: // PtgMemNoMemN.
                reader.Skip(2);
                return true;

            case 0x0A: // PtgRefErr.
            case 0x0B: // PtgAreaErr.
                reader.SkipReference(isArea: id == 0x0B);
                return Add(ExcelError.Reference.ToText());

            case 0x0C: // PtgRefN: relative to the cell, as inside a shared formula.
                return Add(reader.ReadCell(isOffset: true));

            case 0x0D: // PtgAreaN.
                return Add(reader.ReadArea(isOffset: true));

            case 0x19: // PtgNameX: a name of another sheet, another workbook or an add-in.
                {
                    (int link, int index) = reader.ReadLinkedName();
                    return AddName(LinkedName(link, index));
                }

            case 0x1A: // PtgRef3d.
            case 0x1B: // PtgArea3d.
                {
                    string? sheets = SheetPrefix(reader.ReadSheets());
                    string? reference = id == 0x1A ? reader.ReadCell(isOffset: false) : reader.ReadArea(isOffset: false);
                    return Add(sheets is null || reference is null ? null : OnSheet(sheets, reference));
                }

            case 0x1C: // PtgRefErr3d.
            case 0x1D: // PtgAreaErr3d.
                {
                    string? sheets = SheetPrefix(reader.ReadSheets());
                    reader.SkipReference(isArea: id == 0x1D);
                    return Add(OnSheet(sheets ?? "", ExcelError.Reference.ToText()));
                }

            default:
                return false;
        }
    }

    private bool Add(string? operand)
    {
        if (operand is null)
            return false;

        _writer.AddOperand(operand);
        return true;
    }

    private bool AddName(string? name)
    {
        if (name is null)
            return false;

        _writer.AddName(name);
        return true;
    }

    /// <summary>
    /// Reads a PtgAttr, the token that carries hints rather than content. Only two of them show
    /// up in the text: the shorthand for <c>SUM</c> and the spaces a person typed.
    /// </summary>
    private bool ReadAttribute(ref PtgReader reader)
    {
        byte flags = reader.ReadByte();
        if ((flags & 0x40) != 0) // AttrSpace: what kind of space, and how much of it.
        {
            byte kind = reader.ReadByte();
            _writer.AddSpace(kind, reader.ReadByte());
            return true;
        }

        // A sum of one argument is written without the call, a choice with a table of its jumps,
        // and the rest has one jump or nothing in these two bytes.
        int data = reader.ReadUInt16();
        if ((flags & 0x10) != 0)
            return _writer.AddCall("SUM", 1);
        if ((flags & 0x04) != 0)
            reader.Skip(2 * (data + 1));
        return true;
    }

    /// <summary>
    /// Renders a <c>PtgList</c> (MS-XLSB 2.5.98.52) as the <c>Table[Column]</c> a person wrote,
    /// or <see langword="null"/> when the table it names is not one this file defines.
    /// </summary>
    /// <remarks>
    /// The token carries numbers, not names: the table by its identifier and the columns by
    /// their position within it. Everything that makes the text readable comes from the table
    /// parts, which is why a workbook whose tables were not read can only decline.
    /// </remarks>
    private string? ReadTableReference(ref PtgReader reader)
    {
        // The byte that tells the extended tokens apart, and the supporting link, which names the
        // sheet the table is on.
        reader.Skip(3);
        int flags = reader.ReadUInt16();
        uint id = reader.ReadUInt32();
        int first = reader.ReadUInt16();
        int last = reader.ReadUInt16();

        // The table is gone, or belongs to another workbook. The two bits below these say how the
        // operand is meant, as the class of any other token does.
        if ((flags & 0x3000) != 0 || !Tables.TryGetValue(id, out ExcelTable? table))
            return null;

        // A reference is made of parts: which rows of the table, then which columns. Excel
        // spells a lone part bare and two or more each in brackets of their own, so
        // Sales[Amount] and Sales[[#Headers],[Amount]] are one shape with a different count.
        List<string> parts = [.. Regions((flags >> 2) & 0x1F)];
        if (Span(table, flags & 0x0003, first, last) is { } span)
            parts.Add(span);

        // The table as a whole, spelled as Excel spells it in a file.
        if (parts.Count == 0)
            return $"{table.Name}[]";

        // A pair of columns is already bracketed twice and is never bare, even on its own.
        bool bare = parts.Count == 1 && !parts[0].StartsWith('[');
        string inner = bare
            ? parts[0]
            : string.Join(",", parts.Select(static part => part.StartsWith('[') ? part : $"[{part}]"));

        return $"{table.Name}[{inner}]";
    }

    /// <summary>
    /// The rows a reference covers (<c>PtgRowType</c>, MS-XLSB 2.5.98.73). Two of the values
    /// name two regions at once, which is why this yields a sequence rather than one name.
    /// </summary>
    private static string[] Regions(int rowType) => rowType switch
    {
        0x01 => ["#All"],
        0x02 => ["#Headers"],
        0x06 => ["#Headers", "#Data"],
        0x08 => ["#Totals"],
        0x0C => ["#Data", "#Totals"],
        0x10 => ["#This Row"],
        _ => [],
    };

    /// <summary>The columns a reference covers, or null when it covers all of them.</summary>
    private static string? Span(ExcelTable table, int columns, int first, int last)
    {
        if (columns == 0 || Name(table, first) is not { } start)
            return null;
        if (columns == 1 || Name(table, last) is not { } end || end == start)
            return start;

        return $"[{start}]:[{end}]";
    }

    private static string? Name(ExcelTable table, int index) =>
        (uint)index < (uint)table.Columns.Count ? FormulaText.EscapeColumn(table.Columns[index]) : null;

    /// <summary>Whether a word is a name or a table of the workbook.</summary>
    private bool IsName(string word) =>
        globals.Names.Exists(name =>
            name.Name.Equals(word, StringComparison.OrdinalIgnoreCase) && !DefinedNameLoader.IsPlaceholder(name)) ||
        Tables.Values.Any(table => (table.DisplayName ?? table.Name).Equals(word, StringComparison.OrdinalIgnoreCase));

    private string? NameAt(int oneBasedIndex)
    {
        int index = oneBasedIndex - 1;
        if ((uint)index >= (uint)globals.Names.Count)
            return null;

        string name = globals.Names[index].Name;
        if (!name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase))
            return name;

        _hasFileSpelling = true;
        return FunctionName(name);
    }

    /// <summary>
    /// The usual name of a function the old format has no number for. There Excel puts the prefix
    /// in front of every one of them, also of those a modern file names without it.
    /// </summary>
    private static string FunctionName(string name)
    {
        if (!name.StartsWith(FutureFunctions.Prefix, StringComparison.OrdinalIgnoreCase))
            return name;

        string bare = name[FutureFunctions.Prefix.Length..];
        if (bare.StartsWith(FutureFunctions.WorksheetPrefix, StringComparison.OrdinalIgnoreCase))
            bare = bare[FutureFunctions.WorksheetPrefix.Length..];
        return WorksheetFunctions.Contains(bare) ? bare : name;
    }

    /// <summary>
    /// Resolves a PtgNameX to the name it stands for: the function of an add-in, or a name of
    /// this workbook seen from another sheet, <c>Sheet1!Rate</c>.
    /// </summary>
    private string? LinkedName(int link, int oneBasedIndex)
    {
        int index = oneBasedIndex - 1;
        bool isOwn = globals.Version < BiffVersion.Biff8 && link < 0;
        XlsSupBook? book = isOwn ? null : LinkedBook(link);
        if (book is null && !isOwn)
            return null;

        if (book is { IsAddin: true })
        {
            return (uint)index < (uint)book.Names.Count && book.Names[index].Name is { Length: > 0 } function
                ? AddInFunctions.Translate(function)
                : null;
        }

        // What another program hands over has no spelling a file of today would take.
        if (book is { IsExternal: true })
        {
            return (uint)index < (uint)book.Names.Count && !book.IsExchange
                ? $"{ExternalPrefix(book, book.Names[index].Sheet)}!{book.Names[index].Name}"
                : ExcelError.Reference.ToText();
        }

        if ((uint)index >= (uint)globals.Names.Count)
            return null;

        XlsDefinedName name = globals.Names[index];
        return name.SheetIndex > 0 && name.SheetIndex <= sheetNames.Count
            ? OnSheet(FormulaText.QuoteSheetName(sheetNames[name.SheetIndex - 1]), name.Name)
            : $"[0]!{name.Name}";
    }

    /// <summary>What the link of a PtgNameX leads to. Excel 5 counts the links from one.</summary>
    private XlsSupBook? LinkedBook(int link)
    {
        if (globals.Version < BiffVersion.Biff8)
            return BookAt(link - 1);
        return (uint)link < (uint)globals.ExternSheets.Count ? BookAt(globals.ExternSheets[link].SupBook) : null;
    }

    private XlsSupBook? BookAt(int index) => (uint)index < (uint)Books.Count ? Books[index] : null;

    /// <summary>A reference with the sheet it is on, or without one the error that is left of it.</summary>
    private static string OnSheet(string sheets, string reference) =>
        sheets.Length > 0 ? $"{sheets}!{reference}" : ExcelError.Reference.ToText();

    /// <summary>
    /// Builds the <c>Sheet1</c> in front of a 3-D reference. A reference spanning several tabs
    /// prints as a range of names, which is how Excel writes it too, and one into another workbook
    /// carries that workbook ahead of the tab. The text is empty for a sheet that is gone, and
    /// missing when the file does not say which sheet it is.
    /// </summary>
    private string? SheetPrefix((int SupBook, int First, int Last)? sheets)
    {
        if (sheets is not var (number, first, last))
            return null;

        // Sheet indexes of an entry belonging to another workbook count that workbook's tabs.
        // Resolving them against ours would name a real local sheet and read real local data,
        // so the reference has to be built from the other book's list or not at all.
        XlsSupBook? book = BookAt(number);
        IReadOnlyList<string> tabs = book is { IsExternal: true } or { SheetNames.Count: > 0 } ? book.SheetNames : sheetNames;
        if (last > 0 && globals.Version < BiffVersion.Biff8 && book is { IsExternal: true })
        {
            // One link after the other, each for one sheet.
            string? end = BookAt(number + last) is { } other && other.Path == book.Path ? other.SheetNames.FirstOrDefault() : null;
            return tabs.Count > 0 && end is not null ? ExternalPrefix(book, $"{tabs[0]}:{end}") : "";
        }

        if ((uint)first >= (uint)tabs.Count || (uint)last >= (uint)tabs.Count)
            return "";

        if (book is { IsExternal: true })
            return ExternalPrefix(book, first == last ? tabs[first] : $"{tabs[first]}:{tabs[last]}");
        return FormulaText.QuotePrefix(0, tabs[first], first == last ? null : tabs[last]);
    }

    /// <summary>
    /// What stands in front of something in another workbook: <c>'C:\Books\[Rates.xls]Sheet1'</c>,
    /// or without a sheet <c>'C:\Books\Rates.xls'</c>. The brackets hold the name of the file
    /// alone. Around the whole path Excel takes them for damage and refuses the file.
    /// </summary>
    private static string ExternalPrefix(XlsSupBook book, string? sheets)
    {
        string text = book.Path!;
        if (sheets is not null)
        {
            int file = text.AsSpan().LastIndexOfAny('\\', '/') + 1;
            text = $"{text[..file]}[{text[file..]}]{sheets}";
        }

        return $"'{text.Replace("'", "''", StringComparison.Ordinal)}'";
    }
}
