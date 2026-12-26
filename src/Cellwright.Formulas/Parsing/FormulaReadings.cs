using Cellwright.Formulas.Functions;

namespace Cellwright.Formulas.Parsing;

/// <summary>How the ranges and arrays in a formula are taken, which depends on how it got into its cell.</summary>
internal enum FormulaReading : byte
{
    /// <summary>
    /// As Excel takes what is typed today: functions and operators run once per value, and the
    /// result fills as many cells as it needs.
    /// </summary>
    Dynamic,

    /// <summary>
    /// As a plain formula of a file, which means what it meant before dynamic arrays: in certain
    /// places a range gives the cell in the formula's own row or column and an array gives its
    /// first value.
    /// </summary>
    SingleCell,

    /// <summary>As entered with Ctrl+Shift+Enter: ranges and arrays are computed whole nearly everywhere.</summary>
    ArrayEntered,
}

/// <summary>What an expression may come to, as far as that can be told before it runs.</summary>
[Flags]
internal enum Extent : byte
{
    /// <summary>A single value or a single cell.</summary>
    One = 0,

    /// <summary>A reference to more than one cell.</summary>
    Range = 1,

    /// <summary>An array.</summary>
    Array = 2,

    /// <summary>Whatever a defined name stands for, which only shows when the formula runs.</summary>
    Unknown = 4,

    /// <summary>The array of a function that came with dynamic arrays, or something computed from it.</summary>
    Modern = 8,
}

/// <summary>
/// How an older Excel hands an operand on, which the formats of its time store with every
/// reference, array and call. A range that takes one value for the cell of the formula is
/// nothing but a range of the class <see cref="Value"/>.
/// </summary>
internal enum OperandClass : byte
{
    /// <summary>Operators and single values have none.</summary>
    None,

    /// <summary>As the reference it is.</summary>
    Reference,

    /// <summary>As one value.</summary>
    Value,

    /// <summary>As an array of values.</summary>
    Array,
}

/// <summary>Where a formula stands, which decides what becomes of its result.</summary>
internal enum FormulaUse : byte
{
    /// <summary>A plain formula in a cell.</summary>
    Cell,

    /// <summary>An array formula, or the condition of a format or a validation, which is computed like one.</summary>
    Array,

    /// <summary>A defined name or the source of a list, which may come to a range.</summary>
    Name,
}

/// <summary>
/// The places in a formula where not every way of entering it takes a range or an array as a
/// whole. Excel shows them: a formula from before dynamic arrays opens with an <c>@</c> in each.
/// </summary>
/// <remarks>
/// The functions alone do not tell where these places are. <c>SUM(A1:A3*2)</c> used to take one
/// cell of the range and <c>SUMPRODUCT(A1:A3*2)</c> all three; <c>ABS({1,2})</c> took one number and
/// <c>SUM(ABS({1,2}))</c> both. The rules below come from asking Excel about every argument of
/// every function in fifteen settings. The answers are kept with the tests, which hold this class
/// to them, so a rule that looks arbitrary is Excel's.
/// </remarks>
internal sealed class FormulaReadings
{
    private static readonly FormulaReadings Nowhere = new(default, default, default, Extent.One);

    private readonly InstructionSet _singleCell;
    private readonly InstructionSet _arrayEntered;
    private readonly Extent _taken;

    private FormulaReadings(
        InstructionSet singleCell, InstructionSet arrayEntered, InstructionSet blankKeepers, Extent taken)
    {
        _singleCell = singleCell;
        _arrayEntered = arrayEntered;
        BlankKeepers = blankKeepers;
        _taken = taken;
    }

    /// <summary>
    /// The calls of <c>IF</c> and the like that a formula entered with Ctrl+Shift+Enter into one
    /// cell evaluates for that cell only. An empty cell they hand on is still empty then:
    /// <c>IF({1;1},E1:E2)&amp;"x"</c> is <c>x</c>, where a dynamic array has <c>0x</c> twice.
    /// </summary>
    public InstructionSet BlankKeepers { get; }

    /// <summary>
    /// Whether Excel stores the formula as a dynamic array no matter what it returns today: a
    /// place that takes one value holds something that can be many. An empty <c>FILTER</c> is
    /// still a formula that spills once it has something to show.
    /// </summary>
    public bool SpillsByDesign => (_taken & (Extent.Range | Extent.Array)) != 0;

    /// <summary>
    /// Whether what stands in such a place is the array of a function that came with dynamic
    /// arrays. No formula from before them can contain one, so a plain formula that does was
    /// written by a program that did not say it was dynamic.
    /// </summary>
    public bool ShowsModernArray => (_taken & Extent.Modern) != 0;

    /// <summary>
    /// The instructions whose result a reading cuts down to one value. A dynamic array formula
    /// cuts down nothing; for it these are the places where that makes a difference.
    /// </summary>
    public InstructionSet PlacesOf(FormulaReading reading) =>
        reading == FormulaReading.ArrayEntered ? _arrayEntered : _singleCell;

    /// <summary>
    /// How a formula that is no array formula takes ranges. One of a file keeps the meaning it had
    /// before dynamic arrays, unless it shows the result of a function that did not exist back
    /// then: such files come from programs that write <c>=UNIQUE(A1:A9)</c> and leave out that it
    /// spills.
    /// </summary>
    public static FormulaReading ReadingOf(FormulaProgram program, FormulaOrigin origin) =>
        origin == FormulaOrigin.ImportedScalar && !program.Readings.ShowsModernArray
            ? FormulaReading.SingleCell
            : FormulaReading.Dynamic;

    /// <summary>What the whole of a formula may come to.</summary>
    /// <param name="program">The formula, that of a defined name for one.</param>
    /// <param name="names">What the names in it stand for.</param>
    public static Extent ExtentOf(FormulaProgram program, Func<string, Extent>? names)
    {
        int length = program.Instructions.Length;
        return new Analysis(program, names, new int[length], new Extent[length], new Demand[length]).Measure();
    }

    /// <summary>Works out the places of a formula.</summary>
    /// <param name="program">The formula.</param>
    /// <param name="names">What defined names stand for, when that is known already.</param>
    public static FormulaReadings Of(FormulaProgram program, Func<string, Extent>? names = null)
    {
        if (!HoldsMany(program))
            return Nowhere;

        int length = program.Instructions.Length;
        var analysis = length <= Analysis.StackLimit
            ? new Analysis(program, names, stackalloc int[length], stackalloc Extent[length], stackalloc Demand[length])
            : new Analysis(program, names, new int[length], new Extent[length], new Demand[length]);
        return analysis.Run();
    }

    /// <summary>
    /// The places, in the order of the instructions, where the formula of an older Excel has an
    /// <c>@</c>: those that hold something that can be many.
    /// </summary>
    internal static List<int> MarksOf(FormulaProgram program, Func<string, Extent>? names)
    {
        int length = program.Instructions.Length;
        var marks = new List<int>();
        var analysis = new Analysis(program, names, new int[length], new Extent[length], new Demand[length]) { Marks = marks };
        analysis.Run();
        return marks;
    }

    /// <summary>
    /// The class of every instruction that has one, by the rules an older Excel stores formulas
    /// with. It computes them by what is stored: a cell of the class for references in the place
    /// of a number is <c>#VALUE!</c> there.
    /// </summary>
    public static OperandClass[] ClassesOf(FormulaProgram program, FormulaUse use)
    {
        int length = program.Instructions.Length;
        var analysis = new Analysis(program, null, new int[length], new Extent[length], new Demand[length]) { Use = use };
        return analysis.Classify();
    }

    /// <summary>Most formulas compute with single cells only, and for those there is nothing to work out.</summary>
    private static bool HoldsMany(FormulaProgram program)
    {
        foreach (Instruction instruction in program.Instructions)
        {
            switch (instruction.Code)
            {
                case OpCode.PushReference when IsOneCell(program.References[instruction.Operand]):
                    break;

                case OpCode.PushReference or OpCode.PushTableReference or OpCode.PushArray or OpCode.PushName or
                    OpCode.Range or OpCode.Invoke:
                    return true;

                case OpCode.Call:
                    if (SignatureOf(program, instruction)?.Result is not (ResultKind.Value or ResultKind.Property))
                    {
                        return true;
                    }

                    break;
            }
        }

        return false;
    }

    /// <summary>
    /// How the function of a call takes its arguments, or <see langword="null"/> for a name that
    /// may be a function of an add-in or a named <c>LAMBDA</c>. A function Excel has is known here
    /// also when the library does not compute it: the formula can still be written to a file.
    /// </summary>
    private static FunctionSignature? SignatureOf(FormulaProgram program, Instruction call)
    {
        if (program.Functions[call.Operand] is { } function)
            return function.Signature;

        string name = program.FunctionNames[call.Operand];
        return WorksheetFunctions.Contains(name) ? FunctionSignature.Of(name) : null;
    }

    private static bool IsOneCell(in FormulaRef reference) =>
        !reference.IsRange && !reference.IsSpilled && !reference.IsSheetSpan;

    /// <summary>What the surroundings of an expression make of it.</summary>
    private enum Form : byte
    {
        /// <summary>They compute with one value.</summary>
        Value,

        /// <summary>They compute with one value and refuse a range.</summary>
        Strict,

        /// <summary>They are given a range or an array as it is and look up one value in it.</summary>
        Picked,

        /// <summary>They take a range or an array as it is.</summary>
        Whole,

        /// <summary>They compute with arrays, but a function handing on a reference goes by what surrounds them.</summary>
        Array,
    }

    /// <summary>How far an expression is from being computed with arrays.</summary>
    private enum Level : byte
    {
        /// <summary>It works towards the one value of the cell.</summary>
        Cell,

        /// <summary>It stands inside a function that takes ranges, which let arrays through but not ranges.</summary>
        Nested,

        /// <summary>It stands inside a function such as <c>SUMPRODUCT</c>.</summary>
        Array,
    }

    /// <param name="Form">What the surroundings make of the expression.</param>
    /// <param name="Level">How far it is from being computed with arrays.</param>
    /// <param name="IsLone">Whether one value is all they take even in a formula entered with Ctrl+Shift+Enter.</param>
    private readonly record struct Demand(Form Form, Level Level, bool IsLone = false);

    /// <summary>
    /// Three walks over the program: what every expression may come to, what its surroundings
    /// make of it, and what is left once every place has taken its one value.
    /// </summary>
    private ref struct Analysis(
        FormulaProgram program, Func<string, Extent>? names, Span<int> starts, Span<Extent> extents, Span<Demand> demands)
    {
        /// <summary>Longest program whose working memory fits on the stack.</summary>
        public const int StackLimit = 128;

        private readonly FormulaProgram _program = program;
        private readonly Instruction[] _instructions = program.Instructions;
        private readonly Func<string, Extent>? _names = names;

        /// <summary>Where the expression that an instruction completes begins.</summary>
        private readonly Span<int> _starts = starts;
        private readonly Span<Extent> _extents = extents;
        private readonly Span<Demand> _demands = demands;
        private readonly Extent[] _locals = program.LocalNames.Length == 0 ? [] : new Extent[program.LocalNames.Length];
        private InstructionSet _singleCell;
        private InstructionSet _arrayEntered;
        private InstructionSet _blankKeepers;

        /// <summary>Where a single value is taken without Excel showing it.</summary>
        private List<int>? _unmarked;
        private Extent _taken;

        /// <summary>Collects the places that hold something that can be many.</summary>
        public List<int>? Marks { get; init; }

        /// <summary>Where the formula stands, when it is the classes that are asked for and not the places.</summary>
        public FormulaUse? Use { get; init; }

        public FormulaReadings Run()
        {
            Measure(taking: false);
            FindPlaces();
            Measure(taking: true);

            // What no place cut down reaches the cell itself. Several areas at once are an error there.
            if (_instructions[^1].Code != OpCode.Union)
                _taken |= _extents[^1];
            foreach (int at in _unmarked ?? [])
                _singleCell.Add(at);
            return new FormulaReadings(_singleCell, _arrayEntered, _blankKeepers, _taken);
        }

        public Extent Measure()
        {
            Measure(taking: false);
            return _extents[^1];
        }

        public OperandClass[] Classify()
        {
            Measure(taking: false);
            FindPlaces();
            var classes = new OperandClass[_instructions.Length];
            for (int at = 0; at < classes.Length; at++)
                classes[at] = ClassOf(_instructions[at], _demands[at]);
            return classes;
        }

        private readonly OperandClass ClassOf(Instruction instruction, Demand demand)
        {
            bool isOne = demand.Level == Level.Cell && demand.Form is Form.Value or Form.Strict;
            bool isReference = false;
            bool isArray = instruction.Code == OpCode.PushArray;
            if (instruction.Code == OpCode.Call)
            {
                string name = _program.FunctionNames[instruction.Operand];
                FunctionSignature? signature = SignatureOf(_program, instruction);
                ResultKind result = signature?.Result ?? ResultKind.Array;
                isArray = result == ResultKind.Array;
                isReference = result == ResultKind.Reference || name == "SINGLE" ||
                    (demand.Form != Form.Value && (name == "XLOOKUP" || signature?.MovesReferences == true));
            }
            else if (instruction.Code is OpCode.PushReference or OpCode.PushTableReference or OpCode.PushName or
                OpCode.Range or OpCode.Union or OpCode.Intersect ||
                instruction is { Code: OpCode.PushError, Operand: (int)ExcelError.Reference })
            {
                isReference = true;
            }
            else if (!isArray)
            {
                return OperandClass.None;
            }

            if (isReference && demand.Form != Form.Value)
                return OperandClass.Reference;
            if (isArray && !isReference)
                return isOne ? OperandClass.Value : OperandClass.Array;

            return demand.Level == Level.Array || demand.Form == Form.Array || (Use != FormulaUse.Cell && !isOne)
                ? OperandClass.Array
                : OperandClass.Value;
        }

        private void Measure(bool taking)
        {
            for (int at = 0; at < _instructions.Length; at++)
            {
                Instruction instruction = _instructions[at];
                if (instruction.Code == OpCode.PushLambda)
                {
                    // The body runs when the lambda is called and then takes everything whole.
                    int end = _program.Lambdas[instruction.Operand].BodyEnd - 1;
                    _starts[end] = at;
                    _extents[end] = Extent.One;
                    at = end;
                    continue;
                }

                if (instruction.Code == OpCode.StoreLocal)
                {
                    _locals[instruction.Operand] = _extents[at - 1];
                    continue;
                }

                _starts[at] = StartOf(at, instruction);
                Extent extent = ExtentOf(at, instruction);
                if (taking && extent != Extent.One && _singleCell.Contains(at))
                {
                    _taken |= extent;
                    extent = Extent.One;
                    Marks?.Add(at);
                }

                _extents[at] = extent;
            }
        }

        private readonly int StartOf(int at, Instruction instruction)
        {
            int operands = instruction.Code switch
            {
                OpCode.Call => instruction.ArgCount,
                OpCode.Invoke => instruction.ArgCount + 1,
                <= OpCode.PushLocal => 0,
                OpCode.Negate or OpCode.Plus or OpCode.Percent or OpCode.Let => 1,
                _ => 2,
            };

            int start = at;
            for (int i = 0; i < operands; i++)
                start = _starts[start - 1];

            if (instruction.Code == OpCode.Let)
            {
                // Every binding is its value and the instruction that stores it.
                for (int i = 0; i < instruction.ArgCount; i++)
                    start = _starts[start - 2];
            }

            return start;
        }

        private readonly Extent ExtentOf(int at, Instruction instruction)
        {
            switch (instruction.Code)
            {
                case OpCode.PushReference:
                    return IsOneCell(_program.References[instruction.Operand]) ? Extent.One : Extent.Range;

                case OpCode.PushTableReference:
                    return IsOneCell(_program.TableReferences[instruction.Operand]) ? Extent.One : Extent.Range;

                case OpCode.PushArray:
                    return Extent.Array;

                case OpCode.PushName:
                    return _names?.Invoke(_program.Strings[instruction.Operand]) ?? Extent.Unknown;

                case OpCode.PushLocal:
                    return _locals[instruction.Operand];

                case <= OpCode.PushLocal:
                    return Extent.One;

                case OpCode.Range or OpCode.Union:
                    return Extent.Range;

                case OpCode.Intersect:
                    return _extents[at - 1] != Extent.One && _extents[_starts[at - 1] - 1] != Extent.One
                        ? Extent.Range
                        : Extent.One;

                case OpCode.Let:
                    return _extents[at - 1];

                case OpCode.Negate or OpCode.Plus or OpCode.Percent:
                    return PerValue(_extents[at - 1]);

                case OpCode.Invoke:
                    return Extent.Array;

                case OpCode.Call:
                    return ExtentOfCall(at, instruction);

                default:
                    return PerValue(_extents[at - 1]) | PerValue(_extents[_starts[at - 1] - 1]);
            }
        }

        /// <summary>What comes of running something once per value.</summary>
        private static Extent PerValue(Extent extent) =>
            (extent & Extent.Range) != 0 ? (extent & ~Extent.Range) | Extent.Array : extent;

        private readonly Extent ExtentOfCall(int at, Instruction call)
        {
            if (SignatureOf(_program, call) is not { } signature)
                return Extent.Array;

            string name = _program.FunctionNames[call.Operand];
            Extent perValue = Extent.One;
            Extent handedOn = Extent.One;
            Extent lookedAt = Extent.One;
            int root = at - 1;
            for (int i = call.ArgCount - 1; i >= 0; i--)
            {
                Extent extent = _extents[root];
                switch (signature.KindAt(i, call.ArgCount))
                {
                    case ParameterKind.Choice:
                        handedOn |= extent;
                        break;

                    case ParameterKind.FirstCell or ParameterKind.Strict or ParameterKind.StrictFlag:
                        // Of a range they read one cell, or refuse it.
                        perValue |= extent & ~Extent.Range;
                        break;

                    case ParameterKind.Value or ParameterKind.Single or
                        ParameterKind.Position or ParameterKind.Option or ParameterKind.Condition:
                        perValue |= PerValue(extent);
                        break;

                    default:
                        lookedAt |= extent;
                        break;
                }

                root = _starts[root] - 1;
            }

            switch (signature.Result)
            {
                case ResultKind.Value:
                    return perValue;

                case ResultKind.Array when name == "XLOOKUP":
                    return perValue | ExtentOfLookup(at, call.ArgCount);

                case ResultKind.Array:
                    return perValue | Extent.Array | (signature.IsModern ? Extent.Modern : Extent.One);
            }

            return perValue | name switch
            {
                "INDEX" => ExtentOfIndex(at, call.ArgCount),
                "OFFSET" => ExtentOfOffset(at, call.ArgCount),
                "INDIRECT" => Extent.Range,

                // Excel expects several cells of these even where one goes in.
                _ when signature.IsModern => Extent.Range,

                // Excel does not look any further here, although one value is all most of these return.
                "CELL" or "IFS" or "SWITCH" => Extent.Array,
                "IF" or "CHOOSE" or "IFERROR" or "IFNA" => handedOn,
                _ => PerValue(lookedAt),
            };
        }

        /// <summary>
        /// <c>INDEX</c> is a single cell only where it says so: every position that is given is
        /// a whole number from one up, as far as Excel stores those in two bytes, or comes
        /// straight out of <c>MATCH</c>.
        /// </summary>
        private readonly Extent ExtentOfIndex(int at, int arguments)
        {
            Extent source = _extents[Argument(at, arguments, 0)];
            if (source == Extent.One)
                return Extent.One;

            // An array has no single row or column of its own, so both have to be given.
            bool isArray = (source & Extent.Array) != 0;
            if (isArray && arguments < 3)
                return source;

            for (int i = 1; i < Math.Min(arguments, 3); i++)
            {
                int root = Argument(at, arguments, i);
                Instruction position = _instructions[root];
                bool isOne = position.Code == OpCode.PushNumber
                    ? _program.Numbers[position.Operand] is >= 1 and <= ushort.MaxValue and var number && double.IsInteger(number)
                    : position.Code == OpCode.Call && _program.Functions[position.Operand]?.Name == "MATCH";
                if (!isOne)
                    return source;
            }

            return Extent.One;
        }

        /// <summary>
        /// <c>OFFSET</c> is a single cell where both sizes are written as 1, whatever it starts from,
        /// or where it starts from one and has no size. Excel does not look into a name here, and it
        /// takes a function such as <c>TAKE</c> for several cells all the same.
        /// </summary>
        private readonly Extent ExtentOfOffset(int at, int arguments)
        {
            Extent source = _extents[Argument(at, arguments, 0)];
            for (int i = 3; i < arguments; i++)
            {
                Instruction size = _instructions[Argument(at, arguments, i)];
                if (size.Code != OpCode.PushNumber || _program.Numbers[size.Operand] != 1)
                    return source | Extent.Range;
            }

            return arguments < 5 || (source & Extent.Modern) != 0 ? source : source & Extent.Unknown;
        }

        /// <summary>
        /// <c>XLOOKUP</c> returns one value when it goes along one row or column and answers from
        /// another. Excel goes by how the two are written: it does not look into anything
        /// computed, and does not compare the size of a table with that of a range.
        /// </summary>
        private readonly Extent ExtentOfLookup(int at, int arguments)
        {
            Extent otherwise = arguments > 3 ? PerValue(_extents[Argument(at, arguments, 3)]) : Extent.One;
            Shape searched = ShapeOf(Argument(at, arguments, 1));
            Shape returned = ShapeOf(Argument(at, arguments, 2));
            if (returned == Shape.Cell)
                return otherwise;
            if (searched == Shape.Name || returned == Shape.Name)
                return otherwise | Extent.Unknown;
            return searched == returned && returned != Shape.Other ? otherwise : Extent.Array;
        }

        /// <summary>What a source of <c>XLOOKUP</c> is, going by how it is written.</summary>
        private enum Shape : byte
        {
            /// <summary>A rectangle or something computed.</summary>
            Other,

            /// <summary>One value.</summary>
            Cell,

            /// <summary>One row or one column of a sheet.</summary>
            Line,

            /// <summary>One column of a table.</summary>
            TableColumn,

            /// <summary>A name, which can stand for anything.</summary>
            Name,
        }

        private readonly Shape ShapeOf(int root)
        {
            if (_extents[root] == Extent.One)
                return Shape.Cell;

            Instruction source = _instructions[root];
            switch (source.Code)
            {
                case OpCode.PushName:
                    return Shape.Name;

                case OpCode.PushTableReference:
                    return _program.TableReferences[source.Operand] is { FirstColumn: not null, LastColumn: null }
                        ? Shape.TableColumn
                        : Shape.Other;

                case OpCode.PushReference:
                    FormulaRef reference = _program.References[source.Operand];
                    bool isLine = (!reference.IsWholeRow && reference.Start.Column == reference.End.Column) ||
                        (!reference.IsWholeColumn && reference.Start.Row == reference.End.Row);
                    return isLine && !reference.IsSpilled && !reference.IsSheetSpan ? Shape.Line : Shape.Other;

                default:
                    return Shape.Other;
            }
        }

        private static bool IsOneCell(in TableRef reference) =>
            reference is { FirstColumn: not null, LastColumn: null, Area: TableArea.ThisRow or TableArea.Headers or TableArea.Totals };

        private static bool IsOneCell(in FormulaRef reference) => FormulaReadings.IsOneCell(reference);

        /// <summary>The instruction that completes an argument of the call at a position.</summary>
        private readonly int Argument(int at, int arguments, int index)
        {
            int root = at - 1;
            for (int i = arguments - 1; i > index; i--)
                root = _starts[root] - 1;
            return root;
        }

        private void FindPlaces()
        {
            _demands[^1] = new Demand(Use == FormulaUse.Name ? Form.Array : Form.Value, Level.Cell);
            for (int at = _instructions.Length - 1; at >= 0; at--)
            {
                Instruction instruction = _instructions[at];
                if (instruction.Code == OpCode.StoreLocal)
                    continue;
                if (instruction.Code == OpCode.EndLambda)
                {
                    at = _starts[at];
                    continue;
                }

                // What LET calculates is what LET comes to, and that is where the one value is taken.
                Demand demand = _demands[at];
                bool isCalculation = at + 1 < _instructions.Length && _instructions[at + 1].Code == OpCode.Let;
                if (!isCalculation && TakesOne(instruction, demand))
                {
                    _singleCell.Add(at);
                    if (demand is { IsLone: true, Level: Level.Cell })
                        _arrayEntered.Add(at);
                }

                if (demand is { Form: Form.Value, Level: Level.Cell } && instruction.Code == OpCode.Call &&
                    SignatureOf(_program, instruction) is { HandsOnArguments: true })
                {
                    _blankKeepers.Add(at);
                }

                switch (instruction.Code)
                {
                    case <= OpCode.PushLocal:
                        break;

                    case OpCode.Let:
                        AskOfLet(at, instruction.ArgCount, demand);
                        break;

                    case OpCode.Call or OpCode.Invoke:
                        AskOfCall(at, instruction, demand);
                        break;

                    case OpCode.Range or OpCode.Union or OpCode.Intersect:
                        _demands[at - 1] = _demands[_starts[at - 1] - 1] = demand with { Form = Form.Whole };
                        break;

                    default:
                        Demand operand = OfOperand(demand);
                        _demands[at - 1] = operand;
                        if (instruction.Code is not (OpCode.Negate or OpCode.Plus or OpCode.Percent))
                            _demands[_starts[at - 1] - 1] = operand;
                        break;
                }
            }
        }

        /// <summary>Whether a formula from before dynamic arrays cuts down what an instruction leaves behind.</summary>
        private readonly bool TakesOne(Instruction instruction, Demand demand)
        {
            bool hasLevel = demand.Form != Form.Array && demand.Level != Level.Array;
            switch (instruction.Code)
            {
                case OpCode.PushArray:
                    return hasLevel && demand.Form != Form.Whole && demand.Level == Level.Cell;

                case OpCode.PushReference or OpCode.PushTableReference or OpCode.PushName or OpCode.PushLocal or
                    OpCode.Range or OpCode.Intersect or OpCode.Let or OpCode.Invoke:
                    return hasLevel && demand.Form is Form.Value or Form.Picked;

                // No formula from before dynamic arrays has a range without its empty edges, so there
                // was no way to compute with one that did not take a single value of it.
                case OpCode.Call when SignatureOf(_program, instruction) is { Result: ResultKind.Reference, IsModern: true }:
                    return demand.Form is Form.Value or Form.Picked;

                case OpCode.Call:
                    return hasLevel && (SignatureOf(_program, instruction)?.Result ?? ResultKind.Reference) switch
                    {
                        ResultKind.Reference => demand.Form is Form.Value or Form.Picked,
                        ResultKind.Array => demand.Form != Form.Whole && demand.Level == Level.Cell,
                        ResultKind.Position or ResultKind.Property => true,
                        _ => false,
                    };

                default:
                    return false;
            }
        }

        /// <summary>What an operator makes of its operands.</summary>
        private static Demand OfOperand(Demand demand) => demand.Form switch
        {
            Form.Array => new Demand(Form.Value, Level.Array),
            Form.Whole or Form.Picked when demand.Level == Level.Cell => new Demand(Form.Value, Level.Nested),
            _ => demand with { Form = Form.Value },
        };

        private readonly void AskOfLet(int at, int bindings, Demand demand)
        {
            _demands[at - 1] = demand.Form is Form.Value or Form.Picked && demand.Level != Level.Array
                ? demand
                : new Demand(Form.Whole, Level.Nested);

            Level own = demand.Level == Level.Cell ? Level.Cell : Level.Nested;
            int start = _starts[at - 1];
            for (int i = 0; i < bindings; i++)
            {
                _demands[start - 2] = new Demand(Form.Whole, own);
                start = _starts[start - 2];
            }
        }

        private void AskOfCall(int at, Instruction call, Demand demand)
        {
            string? name = call.Code == OpCode.Call ? _program.FunctionNames[call.Operand] : null;
            FunctionSignature? signature = call.Code == OpCode.Call ? SignatureOf(_program, call) : null;
            ResultKind result = signature?.Result ?? ResultKind.Reference;
            Level own = demand.Form switch
            {
                Form.Whole or Form.Picked when result is not (ResultKind.Reference or ResultKind.Position) => Level.Nested,
                Form.Array when result != ResultKind.Reference => Level.Array,
                _ => demand.Level,
            };

            int root = at - 1;
            for (int i = call.ArgCount - 1; i >= 0; i--)
            {
                ParameterKind kind = signature?.KindAt(i, call.ArgCount) ?? ParameterKind.Range;
                _demands[root] = OfArgument(kind, own, demand, name, result);
                root = _starts[root] - 1;
            }

            if (call.Code == OpCode.Invoke)
                _demands[root] = new Demand(Form.Whole, own);

            // IF and CHOOSE decide once when what they hand on is a range that has to become one
            // value: IF({1,0},A1:A3,0) goes by the 1, while in SUM and as the table of VLOOKUP
            // the same call puts the ranges next to each other.
            if (demand is { Form: Form.Value or Form.Picked, Level: not Level.Array } && Use is null &&
                name is "IF" or "CHOOSE" && HandsOnRange(at, call.ArgCount))
            {
                _demands[root = Argument(at, call.ArgCount, 0)] = new Demand(Form.Value, Level.Cell);
            }

            // IFERROR does so wherever it is cut down to one value itself, only that no @ tells.
            if (name is "IFERROR" or "IFNA" && TakesOne(call, demand) && HandsOnRange(at, call.ArgCount))
                (_unmarked ??= []).Add(Argument(at, call.ArgCount, 0));
        }

        private readonly bool HandsOnRange(int at, int arguments)
        {
            for (int i = 1; i < arguments; i++)
            {
                if ((_extents[Argument(at, arguments, i)] & (Extent.Range | Extent.Unknown)) != 0)
                    return true;
            }

            return false;
        }

        /// <summary>What a call makes of an argument.</summary>
        /// <param name="kind">How the parameter takes a range.</param>
        /// <param name="own">The level the function computes at.</param>
        /// <param name="demand">What the surroundings of the call make of it.</param>
        /// <param name="name">The function called.</param>
        /// <param name="result">What comes out of it.</param>
        private static Demand OfArgument(ParameterKind kind, Level own, Demand demand, string? name, ResultKind result)
        {
            bool isLone = own == Level.Cell && demand.IsLone;
            switch (kind)
            {
                case ParameterKind.Value:
                    return new Demand(Form.Value, own, isLone || (own == Level.Cell && name is "OFFSET" or "INDIRECT"));

                case ParameterKind.Strict or ParameterKind.StrictFlag or ParameterKind.FirstCell:
                    return new Demand(Form.Strict, own, isLone);

                case ParameterKind.Single:
                    return new Demand(Form.Value, Level.Cell, IsLone: true);

                case ParameterKind.Option:
                    return new Demand(Form.Strict, Level.Cell, IsLone: true);

                case ParameterKind.Position:
                    return own == Level.Array ? new Demand(Form.Whole, Level.Cell) : new Demand(Form.Picked, Level.Cell, isLone);

                case ParameterKind.Condition or ParameterKind.Table:
                    return new Demand(Form.Value, Level.Nested);

                case ParameterKind.Any:
                    return own == Level.Array ? new Demand(Form.Whole, own) : new Demand(Form.Value, Level.Nested);

                // A reference handed on starts over: how it is computed no longer goes by what
                // surrounds the call.
                case ParameterKind.Choice:
                    return new Demand(Form.Whole, Level.Cell, isLone);

                case ParameterKind.LookupTable or ParameterKind.Fallback:
                case ParameterKind.Reference when result == ResultKind.Position:
                    return new Demand(Form.Whole, Level.Cell);

                case ParameterKind.Array:
                    return new Demand(Form.Value, Level.Array);

                case ParameterKind.ArrayOrReference:
                    return new Demand(Form.Array, result == ResultKind.Value ? own : Level.Cell);

                default:
                    return new Demand(Form.Whole, own);
            }
        }
    }
}

/// <summary>A set of instructions of one program, few of which have more than sixty-four.</summary>
internal struct InstructionSet
{
    private ulong _first;
    private ulong[]? _further;

    public readonly bool Contains(int instruction) => instruction < 64
        ? (_first & (1UL << instruction)) != 0
        : _further is not null && (instruction >> 6) <= _further.Length &&
          (_further[(instruction >> 6) - 1] & (1UL << instruction)) != 0;

    public void Add(int instruction)
    {
        if (instruction < 64)
        {
            _first |= 1UL << instruction;
            return;
        }

        int word = instruction >> 6;
        if (_further is null || _further.Length < word)
            Array.Resize(ref _further, word);
        _further[word - 1] |= 1UL << instruction;
    }
}
