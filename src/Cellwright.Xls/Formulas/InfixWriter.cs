using System.Text;

namespace Cellwright.Xls.Formulas;

/// <summary>How tightly the parts of an expression hold together, the loosest first.</summary>
internal enum Binding : byte
{
    Comparison,
    Concatenation,
    Sum,
    Product,
    Power,
    Percent,
    Sign,
    Union,
    Intersection,
    Range,
    Operand,
}

/// <summary>
/// Writes an expression the way a person reads it from parts that arrive the way a machine
/// computes them: operands first, then what is done with them.
/// </summary>
/// <remarks>
/// The parts are only collected at first. An operator's operands are the parts in front of it, so
/// each part needs to know no more than its neighbour to the left, and one walk back from the last
/// part writes the whole text without copying any of it twice.
/// </remarks>
internal sealed class InfixWriter
{
    private readonly List<Part> _parts = [];
    private readonly Stack<Step> _steps = [];
    private readonly StringBuilder _text = new();

    /// <summary>How many expressions stand side by side so far. A finished formula is one.</summary>
    private int _count;

    // White space goes in front of what comes next: an operand, a sign or the name of a function,
    // the opening bracket of a pair, the closing one of a pair or a call.
    private string _before = "";
    private string _beforeOpening = "";
    private string _beforeClosing = "";

    private enum PartKind : byte
    {
        Operand,

        /// <summary>An operand that is a name, and so may be called.</summary>
        Name,
        Binary,
        Prefix,
        Postfix,
        Brackets,
        Call,

        /// <summary>A call of whatever its first operand is.</summary>
        CallOfOperand,
    }

    /// <summary>Forgets the last formula.</summary>
    public void Clear()
    {
        _parts.Clear();
        _steps.Clear();
        _text.Clear();
        _count = 0;
        _before = _beforeOpening = _beforeClosing = "";
    }

    /// <summary>Takes white space as a file keeps it: what it stands in front of, what it is, how much.</summary>
    public void AddSpace(byte kind, int count)
    {
        var space = new string((kind & 1) != 0 ? '\n' : ' ', count);
        if (kind is 2 or 3)
            _beforeOpening += space;
        else if (kind is 4 or 5)
            _beforeClosing += space;
        else
            _before += space;
    }

    public void AddOperand(string text) =>
        Add(PartKind.Operand, text.StartsWith('-') ? Binding.Sign : Binding.Operand, text, 0);

    public void AddName(string text) => Add(PartKind.Name, Binding.Operand, text, 0);

    public bool AddBinary(string sign, Binding binding) => Add(PartKind.Binary, binding, sign, 2);

    public bool AddPrefix(string sign) => Add(PartKind.Prefix, Binding.Sign, sign, 1);

    public bool AddPostfix(string sign) => Add(PartKind.Postfix, Binding.Percent, sign, 1);

    public bool AddBrackets() => Add(PartKind.Brackets, Binding.Operand, "", 1);

    public bool AddCall(string name, int arguments) => Add(PartKind.Call, Binding.Operand, name, arguments);

    /// <summary>
    /// Adds a call whose first operand is what is called: a name, or what another call returns.
    /// The name has to be one of this workbook. Excel refuses a file with a defined name whose
    /// formula calls a function of another.
    /// </summary>
    public bool AddCallOfOperand(int operands)
    {
        if (operands < 1 || operands > _count)
            return false;

        int callee = _parts.Count - 1;
        for (int i = 1; i < operands; i++)
            callee = _parts[callee].Left;
        while (_parts[callee].Kind == PartKind.Brackets)
            callee--;

        return _parts[callee].Kind switch
        {
            PartKind.Name => !_parts[callee].Text.Contains('!'),
            PartKind.Call or PartKind.CallOfOperand => true,
            _ => false,
        } && Add(PartKind.CallOfOperand, Binding.Operand, "", operands);
    }

    /// <summary>Returns the finished text, or nothing when the parts are not one expression.</summary>
    public string? Finish()
    {
        if (_count != 1)
            return null;

        _steps.Push(new Step(_parts.Count - 1));
        while (_steps.TryPop(out Step step))
        {
            if (step.Text is not null)
                _text.Append(step.Text);
            else
                Write(step.Part, _parts[step.Part]);
        }

        return _text.ToString();
    }

    private bool Add(PartKind kind, Binding binding, string text, int operands)
    {
        if (operands > _count)
            return false;

        int left = _parts.Count - 1;
        for (int i = 0; i < operands; i++)
            left = _parts[left].Left;

        bool isPair = kind == PartKind.Brackets;
        bool closes = isPair || kind is PartKind.Call or PartKind.CallOfOperand;
        _parts.Add(new Part(
            kind, binding, text, isPair ? _beforeOpening : _before, closes ? _beforeClosing : "", operands, left));
        _count += 1 - operands;

        if (isPair)
            _beforeOpening = "";
        else
            _before = "";
        if (closes)
            _beforeClosing = "";
        return true;
    }

    /// <summary>
    /// Writes how a part begins and leaves the rest for later. What is left last is written first,
    /// so the steps are given from the end.
    /// </summary>
    private void Write(int at, in Part part)
    {
        int last = at - 1;
        switch (part.Kind)
        {
            case PartKind.Operand or PartKind.Name:
                _text.Append(part.Space).Append(part.Text);
                break;

            case PartKind.Binary:
                Leave(last, part.Binding, isRight: true);
                Leave(part.Text);
                Leave(part.Space);
                Leave(_parts[last].Left, part.Binding, isRight: false);
                break;

            case PartKind.Prefix:
                _text.Append(part.Space).Append(part.Text);
                Leave(last, Binding.Percent, isRight: false);
                break;

            case PartKind.Postfix:
                Leave(part.Text);
                Leave(part.Space);
                Leave(last, part.Binding, isRight: false);
                break;

            case PartKind.Brackets:
                _text.Append(part.Space).Append('(');
                Leave(")");
                Leave(part.InnerSpace);
                _steps.Push(new Step(last));
                break;

            case PartKind.Call:
                _text.Append(part.Space).Append(part.Text).Append('(');
                LeaveArguments(part, last, part.Operands);
                break;

            case PartKind.CallOfOperand:
                _text.Append(part.Space);
                int callee = LeaveArguments(part, last, part.Operands - 1);

                // The space in front of the name is that behind the bracket: the name is taken
                // for the first of the arguments.
                Leave(_parts[callee].Space);
                Leave("(");
                _parts[callee] = _parts[callee] with { Space = "" };
                Leave(callee, Binding.Operand, isRight: false);
                break;
        }
    }

    /// <summary>Leaves the arguments of a call and its closing bracket, and returns the part in front of them.</summary>
    private int LeaveArguments(in Part call, int last, int count)
    {
        Leave(")");
        Leave(call.InnerSpace);
        int argument = last;
        for (int i = count; i > 0; i--)
        {
            // Of all there is, only a union would come apart between the commas.
            Leave(argument, Binding.Comparison, isRight: false);
            if (i > 1)
                Leave(",");
            argument = _parts[argument].Left;
        }

        return argument;
    }

    private void Leave(string text)
    {
        if (text.Length > 0)
            _steps.Push(new Step(-1, text));
    }

    /// <summary>
    /// Leaves an operand, in brackets where it would read differently without them. A file by
    /// Excel holds the brackets itself.
    /// </summary>
    private void Leave(int operand, Binding binding, bool isRight)
    {
        Binding own = _parts[operand].Binding;
        bool needsBrackets = own == Binding.Union
            ? binding != Binding.Union || isRight
            : own < binding || (isRight && own == binding);

        if (needsBrackets)
            Leave(")");
        _steps.Push(new Step(operand));
        if (needsBrackets)
            Leave("(");
    }

    /// <summary>A part of the expression, and where the one to the left of its operands is.</summary>
    private readonly record struct Part(
        PartKind Kind, Binding Binding, string Text, string Space, string InnerSpace, int Operands, int Left);

    /// <summary>Something still to be written: a part, or text as it is.</summary>
    private readonly record struct Step(int Part, string? Text = null);
}
