using Cellwright.Formulas;
using Cellwright.Formulas.Parsing;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Formulas;

namespace Cellwright.Xls.Writing;

/// <summary>
/// The names of the file: those of the workbook and, behind them, one for every function that
/// came after the format and can only be called by its name. A formula points at a name by its
/// position here, so the workbook's names have to be settled before the first cell is written.
/// </summary>
internal sealed class NameTable(XlsWriteContext context)
{
    /// <summary>The names Excel keeps for itself, by the number the format stores instead of their text.</summary>
    private static readonly string[] BuiltIn =
    [
        "_xlnm.Consolidate_Area", "_xlnm.Auto_Open", "_xlnm.Auto_Close", "_xlnm.Extract", "_xlnm.Database",
        "_xlnm.Criteria", "_xlnm.Print_Area", "_xlnm.Print_Titles", "_xlnm.Recorder", "_xlnm.Data_Form",
        "_xlnm.Auto_Activate", "_xlnm.Auto_Deactivate", "_xlnm.Sheet_Title", "_xlnm._FilterDatabase",
    ];

    /// <summary>Excel's longest name.</summary>
    private const int MaxNameLength = 255;

    private readonly Dictionary<DefinedName, int> _positions = [];
    private readonly Dictionary<DefinedName, Extent> _extents = [];
    private readonly Dictionary<string, int> _functionPositions = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<string> _functions = [];
    private List<(DefinedName Name, EncodedFormula Formula)> _names = [];

    /// <summary>
    /// Encodes the names of the workbook and leaves out those the format cannot carry. A name may
    /// use another by its position, so once one is left out the rest are encoded again.
    /// </summary>
    public void Build()
    {
        var encoder = new PtgEncoder(context);

        // Excel notes the later functions a workbook calls as names without a meaning. They come
        // back below as the formulas need them.
        List<DefinedName> names = [.. context.Workbook.Names.Where(static name =>
            !name.Name.StartsWith(FutureFunctions.Prefix, StringComparison.OrdinalIgnoreCase) &&
            !name.Name.StartsWith(FormulaLocals.FunctionPrefix, StringComparison.OrdinalIgnoreCase))];
        int before;
        do
        {
            before = names.Count;
            _names = new List<(DefinedName, EncodedFormula)>(before);
            _positions.Clear();
            _functions.Clear();
            _functionPositions.Clear();
            for (int i = 0; i < names.Count; i++)
                _positions[names[i]] = i + 1;

            names.RemoveAll(name =>
            {
                if (encoder.Encode(name.RefersTo, new FormulaPlace(name.Scope, new CellRef(1, 1), FormulaUse.Name, FormulaHome.Name)) is { } formula &&
                    Fits(name.Name, formula))
                {
                    _names.Add((name, formula));
                    return false;
                }

                context.Warn(new WorkbookWarning(
                    "UnwritableName",
                    $"Defined name '{name.Name}' refers to something the .xls format has no encoding for and was left out."));
                return true;
            });
        }
        while (names.Count < before);
    }

    /// <summary>
    /// Whether a name fits one record. Excel lets the constants of a longer one go on in the next
    /// and then refuses to open the file it has made.
    /// </summary>
    private static bool Fits(string name, EncodedFormula formula)
    {
        int head = 15 + (Math.Min(name.Length, MaxNameLength) * (BiffWriter.IsCompressible(name) ? 1 : 2));
        return head + formula.Tokens.Length + formula.Constants.Length <= BiffReader.MaxRecordSize;
    }

    /// <summary>The position of a name, counted from one, or nothing for one that is left out.</summary>
    public int? IndexOf(DefinedName name) => _positions.TryGetValue(name, out int index) ? index : null;

    /// <summary>
    /// Whether a name stands for one cell or value or for many, which decides whether a formula
    /// that computes with it is an array formula.
    /// </summary>
    /// <param name="name">The name as a formula has it.</param>
    /// <param name="sheet">The sheet of the formula, whose own names come first.</param>
    public Extent ExtentOf(string name, Worksheet? sheet)
    {
        if (IsFunction(name, sheet))
            return Extent.One;

        // What else is no name is a table, and that stands for its data.
        if (context.Workbook.Names.Resolve(name, sheet) is not { } defined)
            return Extent.Range;
        if (_extents.TryGetValue(defined, out Extent extent))
            return extent;

        // A name that leads back to itself comes to nothing.
        _extents[defined] = Extent.One;
        try
        {
            extent = FormulaReadings.ExtentOf(
                FormulaParser.Parse(defined.RefersTo, context.Workbook), inner => ExtentOf(inner, defined.Scope));
        }
        catch (FormulaParseException)
        {
            extent = Extent.One;
        }

        return _extents[defined] = extent;
    }

    /// <summary>Whether a word is neither a name nor a table where it can also be a function.</summary>
    /// <param name="word">The word as a formula has it.</param>
    /// <param name="sheet">The sheet of the formula, whose own names come first.</param>
    public bool IsFunction(string word, Worksheet? sheet) =>
        word.StartsWith(FormulaLocals.FunctionPrefix, StringComparison.OrdinalIgnoreCase) ||
        (context.Workbook.Names.Resolve(word, sheet) is null && context.Workbook.LocateTable(word) is null);

    /// <summary>The position of the name a later function is called by, added on first use.</summary>
    /// <param name="spelling">The name as a file has it, prefix included.</param>
    public int IndexOfFunction(string spelling)
    {
        if (!_functionPositions.TryGetValue(spelling, out int index))
        {
            _functions.Add(spelling);
            _functionPositions[spelling] = index = _positions.Count + _functions.Count;
        }

        return index;
    }

    /// <summary>Writes a record for every name.</summary>
    public void Write(BiffWriter writer)
    {
        foreach ((DefinedName name, EncodedFormula formula) in _names)
        {
            int number = Array.FindIndex(BuiltIn, text => text.Equals(name.Name, StringComparison.OrdinalIgnoreCase));
            int flags = (name.IsHidden ? 0x0001 : 0) | (number >= 0 ? 0x0020 : 0);
            WriteName(writer, flags, number >= 0 ? ((char)number).ToString() : name.Name, SheetScopeOf(name), formula);
        }

        // Hidden, a function, of a macro: how Excel marks the name of a function it calls. What
        // it refers to is not looked at and says #NAME?.
        var nothing = new EncodedFormula([0x1C, 0x1D]);
        foreach (string function in _functions)
            WriteName(writer, 0x000B, function, 0, nothing);
    }

    private static void WriteName(BiffWriter writer, int flags, string name, int sheet, EncodedFormula formula)
    {
        using var body = new BiffWriter(64);
        string text = name.Length > MaxNameLength ? name[..MaxNameLength] : name;
        body.AppendUInt16(flags);
        body.AppendByte(0);                                   // No keyboard shortcut.
        body.AppendByte((byte)text.Length);
        body.AppendUInt16(formula.Tokens.Length);
        body.AppendUInt16(0);                                 // Reserved.
        body.AppendUInt16(sheet);
        body.AppendZeros(4);                                  // No help or status text.
        body.AppendCharacters(text);
        writer.WriteFormulaRecord(BiffRecordType.Lbl, body, formula);
    }

    /// <summary>Returns the one-based sheet a name is local to, or 0 for a workbook-wide one.</summary>
    private int SheetScopeOf(DefinedName name)
    {
        if (name.Scope is null)
            return 0;

        for (int i = 0; i < context.Workbook.Sheets.Count; i++)
        {
            if (ReferenceEquals(context.Workbook.Sheets[i], name.Scope))
                return i + 1;
        }

        return 0;
    }
}
