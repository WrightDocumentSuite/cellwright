using Cellwright.Formulas;
using Cellwright.Formulas.Parsing;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Writing;

namespace Cellwright.Xls.Formulas;

/// <summary>A formula as the format stores it.</summary>
/// <param name="Tokens">The tokens, whose length a record states.</param>
/// <param name="Constants">The values of its array constants, which follow the tokens uncounted.</param>
/// <param name="Breaks">The offsets into the constants at which a value begins, so that a record may.</param>
/// <param name="IsArray">Whether it has to be stored as an array formula to mean what it says.</param>
internal sealed record EncodedFormula(byte[] Tokens, byte[] Constants, int[] Breaks, bool IsArray = false)
{
    /// <summary>Creates a formula without array constants.</summary>
    public EncodedFormula(byte[] tokens)
        : this(tokens, [], [])
    {
    }
}

/// <summary>Where a formula stands, which its references and names are read from.</summary>
/// <param name="Sheet">The sheet, or <see langword="null"/> for a name that belongs to the whole workbook.</param>
/// <param name="Cell">The cell: its own, the top left one of a format or validation, or A1 for a name.</param>
/// <param name="Use">What becomes of the result.</param>
/// <param name="Home">What holds the formula, and so what its relative references count from.</param>
internal readonly record struct FormulaPlace(
    Worksheet? Sheet, CellRef Cell, FormulaUse Use, FormulaHome Home = FormulaHome.Cell);

/// <summary>
/// Encodes a formula's text into the token stream BIFF stores. The text is compiled by the
/// library's own parser, which already produces reverse-Polish order, the order the format wants,
/// so encoding is a walk over the compiled program.
/// </summary>
/// <remarks>
/// Excel computes a loaded formula by its tokens alone, so everything it derives from the text
/// when a person types it has to be in them: whether each operand is meant as a reference, as one
/// value or as an array, where <c>IF</c> and <c>CHOOSE</c> jump, and that a function which came
/// after the format is called by its name. <c>docs/xls.md</c> says how this was measured.
/// </remarks>
internal sealed class PtgEncoder(XlsWriteContext context)
{
    /// <summary>
    /// Encodes formula text. Returns <see langword="null"/> when it uses something the format has
    /// no token for, so that the caller can fall back to writing the value.
    /// </summary>
    /// <param name="text">Formula text, with or without the leading <c>=</c>.</param>
    /// <param name="place">Where the formula stands.</param>
    public EncodedFormula? Encode(string text, FormulaPlace place)
    {
        FormulaProgram program;
        try
        {
            program = FormulaParser.Parse(text, context.Workbook);
        }
        catch (FormulaParseException)
        {
            return null;
        }

        if (place is { Use: FormulaUse.Cell, Sheet: { } sheet } && NeedsArray(program, sheet, place.Cell))
            place = place with { Use = FormulaUse.Array };

        using var walk = new Walk(context, program, place);
        return walk.Run();
    }

    /// <summary>
    /// Whether a plain formula means the same to an older Excel only when it is stored as an array
    /// formula, which is how Excel itself saves <c>=SUM(IF(A1:A9&gt;0,B1:B9))</c> as it is typed today.
    /// </summary>
    private bool NeedsArray(FormulaProgram program, Worksheet sheet, CellRef cell) =>
        FormulaReadings.ReadingOf(program, sheet.GetFormulaOrigin(cell)) == FormulaReading.Dynamic &&
        FormulaReadings.Of(program, name => context.Names.ExtentOf(name, sheet)).SpillsByDesign;

    /// <summary>One walk over one program.</summary>
    private sealed class Walk : IDisposable
    {
        /// <summary>The bits of a token that say how its operand is meant (MS-XLS 2.5.198.1).</summary>
        private const byte AsReference = 0x20;
        private const byte AsValue = 0x40;
        private const byte AsArray = 0x60;

        /// <summary>The function number that stands for "the one named by the first argument".</summary>
        private const ushort NamedFunction = 0x00FF;

        /// <summary>
        /// Functions up to here are the format's own; the later numbers came with the binary package,
        /// or with a version of Excel that saves them by their names. Among them are those of the
        /// Analysis ToolPak, an add-in when the format was made. Excel saves these by the names the
        /// add-in had in the language of that Excel, and one in another language answers
        /// <c>#NAME?</c> to them. The way of the functions that came later does not depend on the
        /// language.
        /// </summary>
        private const ushort LastNativeFunction = 367;

        /// <summary>Excel keeps no text longer than this in a formula.</summary>
        private const int MaxTextLength = 255;

        /// <summary>
        /// The tokens have to fit the record of the cell, behind the 22 bytes it begins with. Excel
        /// takes a longer formula for <c>#N/A</c> and loses count of the cells that follow. Constants
        /// may go on in further records, but not those of an array formula: Excel refuses the file.
        /// </summary>
        private const int MaxLength = BiffReader.MaxRecordSize - 22;

        private readonly XlsWriteContext _context;
        private readonly FormulaProgram _program;
        private readonly Instruction[] _instructions;
        private readonly FormulaPlace _place;
        private readonly OperandClass[] _classes;
        private readonly BiffWriter _tokens = new(256);
        private readonly BiffWriter _constants = new(64);
        private readonly List<int> _breaks = [];

        /// <summary>For every instruction, the one that takes its result, and as which operand.</summary>
        private readonly int[] _takers;
        private readonly int[] _positions;

        /// <summary>For every instruction, the one that completes its first operand, or -1.</summary>
        private readonly int[] _firstOperands;

        /// <summary>For every instruction, where the tokens of the expression it completes begin.</summary>
        private readonly int[] _starts;

        /// <summary>The distances of the jumps written so far that still wait to be filled in.</summary>
        private readonly Stack<int> _jumps = [];

        public Walk(XlsWriteContext context, FormulaProgram program, FormulaPlace place)
        {
            _context = context;
            _program = program;
            _instructions = program.Instructions;
            _place = place;
            _classes = FormulaReadings.ClassesOf(program, place.Use);
            _takers = new int[_instructions.Length];
            _positions = new int[_instructions.Length];
            _firstOperands = new int[_instructions.Length];
            _starts = new int[_instructions.Length];
        }

        public void Dispose()
        {
            _tokens.Dispose();
            _constants.Dispose();
        }

        public EncodedFormula? Run()
        {
            if (!Link())
                return null;

            if (Array.Exists(_program.Functions, static function => function is { IsVolatile: true }) ||
                Array.Exists(_program.FunctionNames, static name => name is "FORMULATEXT" or "SHEET" or "SHEETS"))
            {
                _tokens.Append([0x19, 0x01, 0x00, 0x00]);
            }

            int bracket = 0;
            for (int at = 0; at < _instructions.Length; at++)
            {
                _starts[at] = _firstOperands[at] < 0 ? _tokens.Length : _starts[_firstOperands[at]];
                if (!Emit(at))
                    return null;

                if (JoinsReferences(at) && !JoinsReferences(_takers[at]))
                    AnnounceReference(at);

                for (; bracket < _program.Brackets.Length && _program.Brackets[bracket] == at; bracket++)
                    _tokens.AppendByte(0x15);

                EmitJump(at);
            }

            bool isArray = _place.Use == FormulaUse.Array;
            return _tokens.Length + (isArray ? _constants.Length : 0) <= MaxLength
                ? new EncodedFormula(_tokens.ToArray(), _constants.ToArray(), [.. _breaks], isArray)
                : null;
        }

        /// <summary>
        /// Finds out which instruction takes the result of which. Returns false for a formula with
        /// something the format knows no token for: <c>LET</c>, <c>LAMBDA</c> and what they name.
        /// </summary>
        private bool Link()
        {
            var open = new Stack<int>();
            for (int at = 0; at < _instructions.Length; at++)
            {
                Instruction instruction = _instructions[at];
                int operands;
                switch (instruction.Code)
                {
                    case OpCode.PushLocal or OpCode.StoreLocal or OpCode.Let or OpCode.PushLambda or OpCode.EndLambda or OpCode.Invoke:
                        return false;
                    case < OpCode.PushLocal:
                        operands = 0;
                        break;
                    case OpCode.Call:
                        operands = instruction.ArgCount;
                        break;
                    case OpCode.Negate or OpCode.Plus or OpCode.Percent:
                        operands = 1;
                        break;
                    default:
                        operands = 2;
                        break;
                }

                _takers[at] = _firstOperands[at] = -1;
                for (int i = operands - 1; i >= 0; i--)
                {
                    int operand = open.Pop();
                    _takers[operand] = at;
                    _positions[operand] = i;
                    _firstOperands[at] = operand;
                }

                open.Push(at);
            }

            // A plain formula takes one value of a range where a value is wanted. There an @ is
            // nothing but the class of what stands behind it, which can be another @.
            for (int at = _instructions.Length - 1; at > 0; at--)
            {
                if (TakesOneAnyway(at))
                    _classes[at - 1] = OperandClass.Value;
            }

            return true;
        }

        private bool TakesOneAnyway(int at) =>
            _place.Use == FormulaUse.Cell && _classes[at] == OperandClass.Value && IsCallOf(at, "SINGLE");

        private bool IsCallOf(int at, string name) =>
            at >= 0 && _instructions[at].Code == OpCode.Call && _program.FunctionNames[_instructions[at].Operand] == name;

        private bool JoinsReferences(int at) =>
            at >= 0 && _instructions[at].Code is OpCode.Range or OpCode.Union or OpCode.Intersect;

        /// <summary>The class bits of the token an instruction becomes.</summary>
        private byte ClassOf(int at) => _classes[at] switch
        {
            OperandClass.Reference => AsReference,
            OperandClass.Array => AsArray,
            _ => AsValue,
        };

        private bool Emit(int at)
        {
            Instruction instruction = _instructions[at];
            switch (instruction.Code)
            {
                case OpCode.PushNumber:
                    double number = _program.Numbers[instruction.Operand];
                    EmitNumber(IsNegated(at) ? -number : number);
                    return true;

                case OpCode.PushString:
                    return EmitText(_program.Strings[instruction.Operand]);

                case OpCode.PushBoolean:
                    _tokens.AppendByte(0x1D);
                    _tokens.AppendByte((byte)(instruction.Operand != 0 ? 1 : 0));
                    return true;

                case OpCode.PushError:
                    EmitError((ExcelError)instruction.Operand, ClassOf(at));
                    return true;

                case OpCode.PushBlank:
                    _tokens.AppendByte(0x16);
                    return true;

                case OpCode.PushReference:
                    return EmitReference(_program.References[instruction.Operand], ClassOf(at));

                case OpCode.PushTableReference:
                    return EmitTable(_program.TableReferences[instruction.Operand], ClassOf(at));

                case OpCode.PushName:
                    return EmitName(_program.Strings[instruction.Operand], instruction.ArgCount > 0, ClassOf(at));

                case OpCode.PushArray:
                    return EmitArray(_program.Arrays[instruction.Operand], ClassOf(at));

                case OpCode.Call:
                    return EmitCall(at, instruction);

                // The literal in front has taken the sign.
                case OpCode.Negate when IsNegated(at - 1):
                    return true;

                default:
                    _tokens.AppendByte(TokenOf(instruction.Code));
                    return true;
            }
        }

        private static byte TokenOf(OpCode code) => code switch
        {
            OpCode.Add => 0x03,
            OpCode.Subtract => 0x04,
            OpCode.Multiply => 0x05,
            OpCode.Divide => 0x06,
            OpCode.Power => 0x07,
            OpCode.Concat => 0x08,
            OpCode.Less => 0x09,
            OpCode.LessOrEqual => 0x0A,
            OpCode.Equal => 0x0B,
            OpCode.GreaterOrEqual => 0x0C,
            OpCode.Greater => 0x0D,
            OpCode.NotEqual => 0x0E,
            OpCode.Intersect => 0x0F,
            OpCode.Union => 0x10,
            OpCode.Range => 0x11,

            // PtgUplus is 0x12, PtgUminus 0x13 (MS-XLS 2.5.198.93 and 2.5.198.95).
            OpCode.Plus => 0x12,
            OpCode.Negate => 0x13,
            OpCode.Percent => 0x14,
            _ => throw new InvalidOperationException($"{code} is not an operator."),
        };

        /// <summary>Whether a number is written with a sign, <c>-5</c>, which Excel stores as one token.</summary>
        private bool IsNegated(int at) =>
            _instructions[at].Code == OpCode.PushNumber && _takers[at] == at + 1 &&
            _instructions[at + 1].Code == OpCode.Negate && _program.Numbers[_instructions[at].Operand] > 0 &&
            Array.BinarySearch(_program.Brackets, at) < 0;

        private void EmitNumber(double value)
        {
            // A small whole number gets the two-byte integer token, which is what Excel writes and
            // what keeps a simple formula short.
            if (value is >= 0 and <= 65535 && value == Math.Floor(value))
            {
                _tokens.AppendByte(0x1E);
                _tokens.AppendUInt16((int)value);
                return;
            }

            _tokens.AppendByte(0x1F);
            _tokens.AppendDouble(value);
        }

        private bool EmitText(string text)
        {
            if (text.Length > MaxTextLength)
                return false;

            _tokens.AppendByte(0x17);
            _tokens.AppendShortUnicodeString(text);
            return true;
        }

        private void EmitError(ExcelError error, byte operandClass)
        {
            if (error == ExcelError.Reference)
            {
                // A reference that is gone still stands in the place of a reference.
                _tokens.AppendByte((byte)(operandClass | 0x0A));
                _tokens.AppendZeros(4);
                return;
            }

            _tokens.AppendByte(0x1C);
            _tokens.AppendByte(BiffValues.EncodeError(error));
        }

        private bool EmitArray(ArrayLiteral literal, byte operandClass)
        {
            if (literal.Columns > XlsGrid.Columns || literal.Rows > XlsGrid.Rows)
                return false;

            _tokens.AppendByte(operandClass);
            _tokens.AppendZeros(7);

            int start = _constants.Length;
            _constants.AppendByte((byte)(literal.Columns - 1));
            _constants.AppendUInt16(literal.Rows - 1);
            foreach (CellValue value in literal.Values)
            {
                _breaks.Add(start);
                switch (value.Kind)
                {
                    case CellValueKind.Text when value.GetText().Length > MaxTextLength:
                        return false;

                    case CellValueKind.Text:
                        _constants.AppendByte(0x02);
                        _constants.AppendUnicodeString(value.GetText());
                        break;

                    case CellValueKind.Boolean:
                        _constants.AppendByte(0x04);
                        _constants.AppendByte(value.GetBoolean() ? (byte)1 : (byte)0);
                        _constants.AppendZeros(7);
                        break;

                    case CellValueKind.Error:
                        _constants.AppendByte(0x10);
                        _constants.AppendByte(BiffValues.EncodeError(value.GetError()));
                        _constants.AppendZeros(7);
                        break;

                    default:
                        _constants.AppendByte(0x01);
                        _constants.AppendDouble(value.ToSerialNumber());
                        break;
                }

                start = _constants.Length;
            }

            return true;
        }

        private bool EmitName(string name, bool mayBeFunction, byte operandClass)
        {
            // Excel has no way to say this here either and leaves #VALUE! in place of the formula.
            if (mayBeFunction && _context.Names.IsFunction(name, _place.Sheet))
                return false;

            if (_context.Workbook.Names.Resolve(name, _place.Sheet) is not { } defined)
            {
                // The name of a table stands for its data.
                return EmitTable(new TableRef(name, null, null, TableArea.None, name), operandClass);
            }

            if (_context.Names.IndexOf(defined) is not { } index)
                return false;

            // One with a sheet in front is reached through the link table.
            if (!name.Contains('!'))
            {
                AppendName(index, operandClass);
                return true;
            }

            _tokens.AppendByte((byte)(operandClass | 0x19));
            _tokens.AppendUInt16(_context.ExternSheetForNames());
            _tokens.AppendUInt16(index);
            _tokens.AppendUInt16(0);
            return true;
        }

        private void AppendName(int index, byte operandClass)
        {
            _tokens.AppendByte((byte)(operandClass | 0x03));
            _tokens.AppendUInt16(index);
            _tokens.AppendUInt16(0);
        }

        /// <summary>The format has no tables: a reference to one becomes the cells it stands for now.</summary>
        private bool EmitTable(in TableRef reference, byte operandClass)
        {
            Worksheet sheet = _place.Sheet ?? _context.Workbook.Sheets[0];
            if (reference.Locate(_context.Workbook, sheet, _place.Cell) is not var (owner, range))
                return false;

            bool ofThisRow = reference.Area.HasFlag(TableArea.ThisRow);
            var start = new RefPart(RefPartKind.Cell, range.Start.Row, range.Start.Column, !ofThisRow, true);
            var end = new RefPart(RefPartKind.Cell, range.End.Row, range.End.Column, !ofThisRow, true);
            return EmitArea(_context.ExternSheetFor(owner.Name, owner.Name), start, range.IsSingleCell ? null : end, operandClass);
        }

        private bool EmitReference(in FormulaRef reference, byte operandClass)
        {
            if (reference.IsExternal)
                return false;

            int? link = null;
            if (reference.SheetId != FormulaRef.CurrentSheet)
            {
                string first = _program.Strings[reference.SheetNameIndex];
                link = _context.ExternSheetFor(first, reference.IsSheetSpan ? _program.Strings[reference.SpanSheetNameIndex] : first);
                if (link is null)
                    return false;
            }

            if (!reference.IsSpilled)
                return EmitArea(link, reference.Start, reference.IsRange || reference.Start.Kind != RefPartKind.Cell ? reference.End : null, operandClass);

            // A1# is a function in a file, and a later one.
            AppendName(_context.Names.IndexOfFunction("_xlfn.ANCHORARRAY"), AsReference);
            if (!EmitArea(link, reference.Start, null, AsReference))
                return false;
            AppendCall(NamedFunction, 2, operandClass);
            return true;
        }

        /// <summary>
        /// Writes a cell or a rectangle. One that leaves the grid of the format is refused: Excel
        /// makes <c>#REF!</c> of it, and the value the formula has now says more than that.
        /// </summary>
        /// <param name="link">Position in the table of sheets, or <see langword="null"/> for the formula's own.</param>
        /// <param name="start">The first corner.</param>
        /// <param name="end">The last corner, or <see langword="null"/> for a single cell.</param>
        /// <param name="operandClass">The class bits.</param>
        private bool EmitArea(int? link, RefPart start, RefPart? end, byte operandClass)
        {
            RefPart last = end is { Kind: not RefPartKind.None } given ? given : start;
            (int firstRow, int lastRow, bool isFirstRowFixed, bool isLastRowFixed) = start.Kind == RefPartKind.Column
                ? (1, XlsGrid.Rows, true, true)
                : Ordered(start.Row, last.Row, start.RowAbsolute, last.RowAbsolute);
            (int firstColumn, int lastColumn, bool isFirstColumnFixed, bool isLastColumnFixed) = start.Kind == RefPartKind.Row
                ? (1, XlsGrid.Columns, true, true)
                : Ordered(start.Column, last.Column, start.ColumnAbsolute, last.ColumnAbsolute);

            // What covers the whole length or width of the sheet still does on the smaller one. It
            // stays where it is when the formula moves, and offsets with a sign cannot say it.
            bool isSigned = _place.Home is FormulaHome.ConditionalFormat or FormulaHome.Name;
            if (firstRow == 1 && lastRow == SheetLimits.MaxRow)
            {
                lastRow = XlsGrid.Rows;
                isFirstRowFixed |= isSigned;
                isLastRowFixed |= isSigned;
            }

            if (firstColumn == 1 && lastColumn == SheetLimits.MaxColumn)
            {
                lastColumn = XlsGrid.Columns;
                isFirstColumnFixed |= isSigned;
                isLastColumnFixed |= isSigned;
            }

            if (Stored(firstRow, isFirstRowFixed, _place.Cell.Row, XlsGrid.Rows, SheetLimits.MaxRow) is not { } row1 ||
                Stored(lastRow, isLastRowFixed, _place.Cell.Row, XlsGrid.Rows, SheetLimits.MaxRow) is not { } row2 ||
                Stored(firstColumn, isFirstColumnFixed, _place.Cell.Column, XlsGrid.Columns, SheetLimits.MaxColumn) is not { } column1 ||
                Stored(lastColumn, isLastColumnFixed, _place.Cell.Column, XlsGrid.Columns, SheetLimits.MaxColumn) is not { } column2)
            {
                return false;
            }

            // A set bit says that the coordinate moves with the formula.
            column1 |= (isFirstRowFixed ? 0 : 0x8000) | (isFirstColumnFixed ? 0 : 0x4000);
            column2 |= (isLastRowFixed ? 0 : 0x8000) | (isLastColumnFixed ? 0 : 0x4000);

            bool isArea = end is not null;
            bool isOffset = _place.Home is FormulaHome.Validation or FormulaHome.ConditionalFormat &&
                !(isFirstRowFixed && isLastRowFixed && isFirstColumnFixed && isLastColumnFixed);
            if (link is { } index)
            {
                // There are no offsets into another sheet.
                if (isOffset)
                    return false;
                _tokens.AppendByte((byte)(operandClass | (isArea ? 0x1B : 0x1A)));
                _tokens.AppendUInt16(index);
            }
            else
            {
                _tokens.AppendByte((byte)(operandClass | (isArea ? 0x05 : 0x04) | (isOffset ? 0x08 : 0)));
            }

            _tokens.AppendUInt16(row1);
            if (isArea)
                _tokens.AppendUInt16(row2);
            _tokens.AppendUInt16(column1);
            if (isArea)
                _tokens.AppendUInt16(column2);
            return true;
        }

        /// <summary>The corners of a rectangle in rising order; its marks go along.</summary>
        private static (int First, int Last, bool IsFirstFixed, bool IsLastFixed) Ordered(
            int first, int last, bool isFirstFixed, bool isLastFixed) =>
            first <= last ? (first, last, isFirstFixed, isLastFixed) : (last, first, isLastFixed, isFirstFixed);

        /// <summary>
        /// A row or column as a token holds it, or nothing when the token cannot say it: because
        /// it is outside the grid, or because it is so far off that its offset would be read as
        /// one in the other direction.
        /// </summary>
        private int? Stored(int number, bool isFixed, int origin, int size, int modernSize)
        {
            if (isFixed || _place.Home == FormulaHome.Cell)
                return number <= size ? number - 1 : null;

            int offset = number - origin;
            if (_place.Home == FormulaHome.Validation)
                return number <= size ? (offset + size) % size : null;

            if (offset >= modernSize / 2)
                offset -= modernSize;
            else if (offset < -modernSize / 2)
                offset += modernSize;
            return offset >= -size / 2 && offset < size / 2 ? (offset + size) % size : null;
        }

        /// <summary>
        /// Puts the token in front of <c>A1:INDEX(…)</c>, <c>(A1,C1)</c> and the like that tells
        /// Excel to work out a reference from what follows, and how long that is.
        /// </summary>
        private void AnnounceReference(int at)
        {
            int size = _tokens.Length - _starts[at];
            _tokens.Insert(_starts[at], [(byte)(ClassOf(at) | 0x09), (byte)size, (byte)(size >> 8)]);
        }

        /// <summary>
        /// Writes the jump that follows an argument of <c>IF</c> or <c>CHOOSE</c>: behind the
        /// first to the argument it selects, behind the others past the call.
        /// </summary>
        private void EmitJump(int at)
        {
            int taker = _takers[at];
            bool isIf = IsCallOf(taker, "IF");
            if (!isIf && !IsCallOf(taker, "CHOOSE"))
                return;

            _tokens.AppendByte(0x19);
            if (_positions[at] > 0)
            {
                _tokens.AppendByte(0x08);
                _jumps.Push(_tokens.Length);
                _tokens.AppendZeros(2);
                return;
            }

            if (isIf)
            {
                _tokens.AppendByte(0x02);
                _jumps.Push(_tokens.Length);
                _tokens.AppendZeros(2);
                return;
            }

            int choices = _instructions[taker].ArgCount - 1;
            _tokens.AppendByte(0x04);
            _tokens.AppendUInt16(choices);
            _jumps.Push(_tokens.Length);
            _tokens.AppendZeros(2 * (choices + 1));
        }

        /// <summary>Fills in the jumps of a call that is about to be written.</summary>
        private void SettleJumps(int at, int arguments)
        {
            Span<int> jumps = stackalloc int[arguments];
            for (int i = arguments - 1; i >= 0; i--)
                jumps[i] = _jumps.Pop();

            // Past the call, whose token has four bytes, and less one as the format counts it.
            for (int i = 1; i < arguments; i++)
                _tokens.PatchUInt16(jumps[i], _tokens.Length + 4 - (jumps[i] + 2) - 1);

            if (IsCallOf(at, "IF"))
            {
                _tokens.PatchUInt16(jumps[0], jumps[1] - jumps[0]);
                return;
            }

            int size = 2 * arguments;
            _tokens.PatchUInt16(jumps[0], size);
            for (int i = 1; i < arguments; i++)
                _tokens.PatchUInt16(jumps[0] + (2 * i), jumps[i] + 2 - jumps[0]);
        }

        private bool EmitCall(int at, Instruction call)
        {
            string name = _program.FunctionNames[call.Operand];
            int arguments = call.ArgCount;
            byte operandClass = ClassOf(at);
            if (TakesOneAnyway(at))
                return true;

            // A function nobody knows may be anything, a macro of the workbook for one.
            if (_program.Functions[call.Operand] is null && !WorksheetFunctions.Contains(name))
                return false;

            if (IsCallOf(at, "IF") || IsCallOf(at, "CHOOSE"))
                SettleJumps(at, arguments);

            switch (PtgFunctions.GetIndex(name))
            {
                // The sum of one thing has a token of its own.
                case 4 when arguments == 1:
                    _tokens.Append([0x19, 0x10, 0x00, 0x00]);
                    return true;

                case { } index and <= LastNativeFunction:
                    int expected = PtgFunctions.GetArgumentCount(index);
                    if (expected == PtgFunctions.VariableArgumentCount)
                    {
                        AppendCall(index, arguments, operandClass);
                        return true;
                    }

                    _tokens.AppendByte((byte)(operandClass | 0x01));
                    _tokens.AppendUInt16(index);
                    return expected == arguments;

                default:
                    int nameIndex = _context.Names.IndexOfFunction(SpellingOf(name));
                    _tokens.Insert(_starts[at], [AsReference | 0x03, (byte)nameIndex, (byte)(nameIndex >> 8), 0x00, 0x00]);
                    AppendCall(NamedFunction, arguments + 1, operandClass);
                    return true;
            }
        }

        private void AppendCall(ushort index, int arguments, byte operandClass)
        {
            _tokens.AppendByte((byte)(operandClass | 0x02));
            _tokens.AppendByte((byte)arguments);
            _tokens.AppendUInt16(index);
        }

        /// <summary>
        /// The name a file calls a later function by. To this format all of them are later, also
        /// those the workbook format spells without a prefix, such as <c>IFERROR</c>.
        /// </summary>
        private static string SpellingOf(string name)
        {
            string spelling = FutureFunctions.Qualify(name.ToUpperInvariant());
            return spelling.StartsWith(FutureFunctions.Prefix, StringComparison.Ordinal) ? spelling : FutureFunctions.Prefix + spelling;
        }
    }
}
