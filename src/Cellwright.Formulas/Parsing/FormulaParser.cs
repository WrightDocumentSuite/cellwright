using Cellwright.Formulas.Functions;

namespace Cellwright.Formulas.Parsing;

/// <summary>
/// Precedence-climbing parser producing a reverse-Polish program. Precedence follows Excel,
/// including its quirk that unary minus binds tighter than exponentiation, so
/// <c>-2^2</c> is 4.
/// </summary>
internal ref struct FormulaParser
{
    /// <summary>Nesting limit. Excel stops at 64; the extra headroom still rules out stack overflow.</summary>
    private const int MaxDepth = 128;

    private const int UnaryPrecedence = 6;

    private readonly FormulaProgramBuilder _builder;
    private readonly string _text;
    private readonly Workbook? _workbook;
    private readonly List<LocalBinding> _bindings;
    private FormulaLexer _lexer;
    private FormulaToken _current;

    /// <summary>Where the formula names functions without calling them, once that was asked for.</summary>
    private HashSet<int>? _namedFunctions;
    private int _depth;

    /// <summary>
    /// Whether a comma joins references into one with several areas. It does between brackets and
    /// outside of any call, as in the print titles <c>S!$A:$B,S!$1:$2</c>; inside a call it
    /// separates the arguments.
    /// </summary>
    private bool _commaJoins = true;

    private FormulaParser(string text, Workbook? workbook)
    {
        _text = text;
        _workbook = workbook;
        _builder = new FormulaProgramBuilder();
        _bindings = [];
        _lexer = new FormulaLexer(text, _bindings);
        _current = _lexer.Next();
    }

    /// <summary>
    /// Compiles formula text. Sheet names resolve against <paramref name="workbook"/>;
    /// unknown sheets survive as unresolved references that evaluate to <c>#REF!</c>.
    /// </summary>
    public static FormulaProgram Parse(string text, Workbook? workbook = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        string body = text.StartsWith('=') ? text[1..] : text;
        var parser = new FormulaParser(body, workbook);
        return parser.ParseProgram(body);
    }

    private FormulaProgram ParseProgram(string body)
    {
        if (_current.Kind == TokenKind.End)
            throw new FormulaParseException("The formula is empty", _text, 0);

        ParseExpression(1);
        if (_current.Kind != TokenKind.End)
            throw new FormulaParseException($"Unexpected '{_current.Text}'", _text, _current.Start);

        return _builder.Build(body);
    }

    private void ParseExpression(int minPrecedence)
    {
        EnterDepth();
        ParseUnary();
        while (true)
        {
            int precedence = BinaryPrecedence(_current.Kind);
            if (precedence == 0 || precedence < minPrecedence)
                break;

            TokenKind op = _current.Kind;
            Advance();
            ParseExpression(precedence + 1);
            _builder.Emit(BinaryOpCode(op));
        }

        _depth--;
    }

    private void ParseUnary()
    {
        if (_current.Kind is TokenKind.Minus or TokenKind.Plus)
        {
            TokenKind op = _current.Kind;
            Advance();
            ParseExpression(UnaryPrecedence);
            _builder.Emit(op == TokenKind.Minus ? OpCode.Negate : OpCode.Plus);
            return;
        }

        ParseReference();
        while (_current.Kind == TokenKind.Percent)
        {
            Advance();
            _builder.Emit(OpCode.Percent);
        }
    }

    /// <summary>
    /// Parses an operand together with the operators that join references, which bind tighter
    /// than anything else: <c>(A1,B1+1)</c> adds one to both areas.
    /// </summary>
    private void ParseReference()
    {
        ParseArea();
        while (_commaJoins && _current.Kind == TokenKind.Comma && _builder.EndsInReference)
        {
            int comma = _current.Start;
            Advance();
            ParseArea();
            if (!_builder.EndsInReference)
                throw new FormulaParseException("Outside of a call a comma joins references only", _text, comma);

            _builder.Emit(OpCode.Union);
        }
    }

    /// <summary>
    /// Parses an operand with the ranges and intersections it begins: <c>@A1:INDEX(B:B,3)%</c> is
    /// a percentage of the one cell of a range.
    /// </summary>
    private void ParseArea()
    {
        // A leading @ asks for the one value of what follows. It is written as an operator but
        // it is the SINGLE function, and Excel spells it that way too in older files.
        bool isSingle = _current.Kind == TokenKind.At;
        if (isSingle)
            Advance();

        ParseRange();
        while (_current.Kind == TokenKind.Space)
        {
            Advance();
            if (_current.Kind == TokenKind.At)
                ParseArea();
            else
                ParseRange();
            _builder.Emit(OpCode.Intersect);
        }

        if (isSingle)
            _builder.EmitCall(FunctionRegistry.Resolve("SINGLE"), "SINGLE", 1);
    }

    /// <summary>
    /// Parses what a colon joins. It binds tighter than the space of an intersection:
    /// <c>A1:(C2) (C1):C3</c> are the cells two ranges share.
    /// </summary>
    private void ParseRange()
    {
        ParseOperand();
        while (_current.Kind == TokenKind.Colon)
        {
            Advance();
            if (_current.Kind == TokenKind.At)
                ParseArea();
            else
                ParseOperand();
            _builder.Emit(OpCode.Range);
        }
    }

    private void ParseOperand()
    {
        ParsePrimary();
        while (_current.Kind == TokenKind.OpenParen)
        {
            Advance();
            int argCount = ParseArguments();
            Expect(TokenKind.CloseParen, ")");
            _builder.EmitInvoke(argCount);
        }
    }

    private void ParsePrimary()
    {
        switch (_current.Kind)
        {
            case TokenKind.Number:
                _builder.EmitNumber(ParseNumberLiteral(_current.Text));
                Advance();
                return;

            case TokenKind.String:
                _builder.EmitString(_current.Text.ToString());
                Advance();
                return;

            case TokenKind.Boolean:
                _builder.EmitBoolean(_current.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase));
                Advance();
                return;

            case TokenKind.Error:
                ExcelErrorText.TryParse(_current.Text, out ExcelError error);
                _builder.EmitError(error);
                Advance();
                return;

            case TokenKind.Reference:
                EmitReferenceToken();
                Advance();
                return;

            case TokenKind.Name:
                ParseNameOrCall();
                return;

            case TokenKind.TableReference:
                EmitTableReference(tableName: null, _current.Start);
                Advance();
                return;

            case TokenKind.OpenParen:
                ParseParenthesized();
                return;

            case TokenKind.OpenBrace:
                ParseArrayLiteral();
                return;

            default:
                throw new FormulaParseException($"Expected a value but found '{_current.Text}'", _text, _current.Start);
        }
    }

    private void ParseParenthesized()
    {
        Advance();
        bool outside = _commaJoins;
        _commaJoins = true;
        ParseExpression(1);
        _commaJoins = outside;
        Expect(TokenKind.CloseParen, ")");
        _builder.CloseBracket();
    }

    private void ParseNameOrCall()
    {
        string name = _current.Text.ToString();
        int nameStart = _current.Start;
        Advance();
        if (_current.Kind == TokenKind.TableReference)
        {
            EmitTableReference(name, nameStart);
            Advance();
            return;
        }

        if (_current.Kind != TokenKind.OpenParen)
        {
            if (TryEmitLocal(name))
                return;

            _builder.EmitName(name, FunctionRegistry.ResolveNamed(name) is { } named && IsNamedAt(nameStart, name) ? named : null);
            return;
        }

        if (IsLet(name) || IsLambda(name))
        {
            bool outside = _commaJoins;
            _commaJoins = false;
            if (IsLet(name))
                ParseLet();
            else
                ParseLambda();
            _commaJoins = outside;
            return;
        }

        // In front of a bracket a function wins over a variable of the same name, as in Excel:
        // LET(sum,5,SUM(A1:A3)+sum) adds up the range before it adds the five.
        if (!WorksheetFunctions.Contains(name) && TryEmitLocal(name))
            return;

        FunctionDefinition? definition = FunctionRegistry.Resolve(name);
        Advance();
        int argCount = ParseArguments();
        Expect(TokenKind.CloseParen, ")");

        if (definition is not null && (argCount < definition.MinArgs || argCount > definition.MaxArgs))
        {
            throw new FormulaParseException(
                $"{definition.Name} takes {DescribeArity(definition)} but got {argCount}", _text, nameStart);
        }

        _builder.EmitCall(definition, name, argCount);
    }

    /// <summary>
    /// Whether a word stands for the function of that name rather than for a name that is missing:
    /// it says so by its prefix, or it stands where a function is of use.
    /// </summary>
    private bool IsNamedAt(int start, string word) =>
        word.StartsWith(FormulaLocals.FunctionPrefix, StringComparison.OrdinalIgnoreCase) ||
        (_namedFunctions ??= FormulaLocals.FindFunctions(_text)).Contains(start);

    /// <summary>
    /// Parses <c>LET(name, value, …, calculation)</c>. The names are not expressions, so this
    /// cannot go through the ordinary argument loop: each pair becomes a slot the calculation —
    /// and every later value — can read, and the whole thing is one operand on the stack.
    /// </summary>
    private void ParseLet()
    {
        int start = _current.Start;
        Advance();
        int scopeStart = _bindings.Count;
        while (TryReadLocalName(mayBeOptional: false, out string name, out bool isPrefixed, out _))
        {
            Advance();
            if (_current.Kind == TokenKind.Comma)
                _builder.Emit(OpCode.PushBlank); // LET(x,,x+1) is 1: a value left out counts as an empty cell.
            else
                ParseExpression(1);

            // Declared after its value is parsed, so a binding cannot refer to itself.
            _builder.Emit(OpCode.StoreLocal, Declare(name, isPrefixed));
            Expect(TokenKind.Comma, ",");
        }

        int count = _bindings.Count - scopeStart;
        if (count == 0)
            throw new FormulaParseException("LET needs at least one name and value before the calculation", _text, start);

        ParseExpression(1);
        Expect(TokenKind.CloseParen, ")");
        _bindings.RemoveRange(scopeStart, count);
        _builder.EmitLet(count);
    }

    private void ParseLambda()
    {
        int start = _current.Start;
        Advance();
        if (_current.Kind == TokenKind.CloseParen)
            throw new FormulaParseException("LAMBDA needs a calculation expression", _text, start);

        int scopeStart = _bindings.Count;
        var parameters = new List<LambdaParameter>();
        while (TryReadLocalName(mayBeOptional: true, out string name, out bool isPrefixed, out bool isOptional))
        {
            // Declared before the parser moves past the comma: the word behind it may already
            // be the calculation reading the parameter.
            parameters.Add(new LambdaParameter(Declare(name, isPrefixed), isOptional));
            Advance();
        }

        int lambdaIndex = _builder.BeginLambda([.. parameters]);
        ParseExpression(1);
        Expect(TokenKind.CloseParen, ")");
        _bindings.RemoveRange(scopeStart, parameters.Count);
        _builder.EndLambda(lambdaIndex);
    }

    /// <summary>
    /// Reads a name <c>LET</c> or <c>LAMBDA</c> introduces and stops at the comma behind it. The
    /// name may read as a cell: Excel does not let anyone type <c>x1</c> there, but it opens and
    /// calculates a file that has it.
    /// </summary>
    private bool TryReadLocalName(bool mayBeOptional, out string name, out bool isPrefixed, out bool isOptional)
    {
        name = "";
        isPrefixed = isOptional = false;
        ReadOnlySpan<char> word = _current.Text;
        if (mayBeOptional && _current.Kind == TokenKind.TableReference)
        {
            word = word[1..^1].Trim();
            isOptional = true;
        }
        else if (_current.Kind is not (TokenKind.Name or TokenKind.Reference))
        {
            return false;
        }

        if (!FormulaLocals.IsName(word) || !NextTokenIsComma())
            return false;

        ReadOnlySpan<char> bare = FormulaLocals.WithoutPrefix(word, FormulaLocals.Prefix);
        if (mayBeOptional && word.StartsWith(FormulaLocals.OptionalPrefix, StringComparison.OrdinalIgnoreCase))
        {
            bare = FormulaLocals.WithoutPrefix(word, FormulaLocals.OptionalPrefix);
            isOptional = true;
        }

        name = bare.ToString();
        isPrefixed = bare.Length < word.Length;
        Advance();
        return true;
    }

    /// <summary>Gives a name its slot and makes it known to the rest of the call.</summary>
    private int Declare(string name, bool isPrefixed)
    {
        int slot = _builder.DeclareLocal(isPrefixed ? FormulaLocals.Prefix + name : name);
        _bindings.Add(new LocalBinding(name, slot, isPrefixed));
        return slot;
    }

    /// <summary>Emits a read of a <c>LET</c> or <c>LAMBDA</c> binding, innermost first. Returns whether the name was bound.</summary>
    private bool TryEmitLocal(string name)
    {
        for (int i = _bindings.Count - 1; i >= 0; i--)
        {
            if (!_bindings[i].IsNamedBy(name))
                continue;

            _builder.Emit(OpCode.PushLocal, _bindings[i].Slot);
            return true;
        }

        return false;
    }

    /// <summary>
    /// Whether the token after the current one is a comma, which is what tells a binding name
    /// apart from a calculation that happens to start with a name.
    /// </summary>
    private bool NextTokenIsComma()
    {
        FormulaLexer saved = _lexer;
        bool comma = _lexer.Next().Kind == TokenKind.Comma;
        _lexer = saved;
        return comma;
    }

    private static bool IsLet(string name) =>
        name.Equals("LET", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("_xlfn.LET", StringComparison.OrdinalIgnoreCase);

    private static bool IsLambda(string name) =>
        name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("_xlfn.LAMBDA", StringComparison.OrdinalIgnoreCase);

    private int ParseArguments()
    {
        if (_current.Kind == TokenKind.CloseParen)
            return 0;

        bool outside = _commaJoins;
        _commaJoins = false;
        int count = 0;
        while (true)
        {
            if (_current.Kind is TokenKind.Comma or TokenKind.CloseParen)
                _builder.Emit(OpCode.PushBlank); // Omitted argument, as in IF(a,,b).
            else
                ParseExpression(1);

            count++;
            if (_current.Kind != TokenKind.Comma)
                break;
            Advance();
        }

        _commaJoins = outside;
        return count;
    }

    private void ParseArrayLiteral()
    {
        Advance();
        var values = new List<CellValue>();
        int columns = 0;
        int rows = 1;
        int rowLength = 0;

        while (true)
        {
            values.Add(ParseArrayElement());
            rowLength++;
            if (_current.Kind == TokenKind.Comma)
            {
                Advance();
                continue;
            }

            columns = Math.Max(columns, rowLength);
            if (_current.Kind != TokenKind.Semicolon)
                break;

            Advance();
            rows++;
            rowLength = 0;
        }

        Expect(TokenKind.CloseBrace, "}");
        if (values.Count != rows * columns)
            throw new FormulaParseException("Array constant rows must all have the same length", _text, _current.Start);

        _builder.EmitArray(new ArrayLiteral(rows, columns, [.. values]));
    }

    private CellValue ParseArrayElement()
    {
        bool negate = false;
        if (_current.Kind is TokenKind.Minus or TokenKind.Plus)
        {
            negate = _current.Kind == TokenKind.Minus;
            Advance();
        }

        CellValue value = _current.Kind switch
        {
            TokenKind.Number => CellValue.Number(ParseNumberLiteral(_current.Text)),
            TokenKind.String => CellValue.Text(_current.Text.ToString()),
            TokenKind.Boolean => CellValue.Boolean(_current.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase)),
            TokenKind.Error => ParseErrorLiteral(),
            _ => throw new FormulaParseException("Array constants may only contain literals", _text, _current.Start),
        };

        Advance();
        return negate && value.IsNumber ? CellValue.Number(-value.GetNumber()) : value;
    }

    // Excel truncates numeric literals at input. A value obtained from a cell or a
    // calculation keeps its full precision until a function such as ROUND uses it.
    private static double ParseNumberLiteral(ReadOnlySpan<char> text)
    {
        const int precision = 15;
        if (text.Length > precision)
        {
            int significant = 0;
            for (int i = 0; i < text.Length && text[i] is not ('e' or 'E'); i++)
            {
                if (text[i] == '.' || (text[i] == '0' && significant == 0))
                    continue;
                if (++significant <= precision)
                    continue;

                // Preserve both the decimal point and the exponent, including the
                // magnitude of integer literals with more than fifteen digits.
                Span<char> truncated = text.Length <= 64 ? stackalloc char[text.Length] : new char[text.Length];
                text.CopyTo(truncated);
                for (; i < text.Length && text[i] is not ('e' or 'E'); i++)
                {
                    if (text[i] != '.')
                        truncated[i] = '0';
                }
                return double.Parse(truncated, System.Globalization.CultureInfo.InvariantCulture);
            }
        }

        return double.Parse(text, System.Globalization.CultureInfo.InvariantCulture);
    }

    private CellValue ParseErrorLiteral()
    {
        ExcelErrorText.TryParse(_current.Text, out ExcelError error);
        return CellValue.Error(error);
    }

    private void EmitReferenceToken()
    {
        string? sheetName = _lexer.SheetName;
        string? spanEnd = _lexer.SheetSpanEnd;
        int externalBook = _lexer.ExternalBook;
        RefPart start = _lexer.Start;
        RefPart end = _lexer.End;

        int sheetId = FormulaRef.CurrentSheet;
        int sheetNameIndex = -1;
        if (sheetName is not null)
        {
            sheetNameIndex = _builder.InternString(sheetName);

            // A sheet of another workbook never resolves against this one's tabs; the book
            // index and the name travel to the evaluator, which reads the cached values.
            Worksheet? target = externalBook > 0 ? null : _workbook?.Sheets.Find(sheetName);
            sheetId = target?.Id ?? FormulaRef.UnresolvedSheet;
        }

        int spanSheetId = FormulaRef.NoSheet;
        int spanSheetNameIndex = -1;
        if (spanEnd is not null)
        {
            spanSheetNameIndex = _builder.InternString(spanEnd);
            Worksheet? target = externalBook > 0 ? null : _workbook?.Sheets.Find(spanEnd);
            spanSheetId = target?.Id ?? FormulaRef.UnresolvedSheet;
        }

        _builder.EmitReference(new FormulaRef(
            sheetId, sheetNameIndex, start, end, spanSheetId, spanSheetNameIndex, externalBook,
            externalBook > 0 ? sheetName : null, externalBook > 0 ? spanEnd : null,
            IsSpilled: _lexer.SpilledReference));

        // A1:.C9 is the range A1:C9 handed to a function, which is also how a file spells it.
        if (_lexer.Trim != RangeTrim.None)
        {
            string function = _lexer.Trim.ToFunction();
            _builder.EmitCall(FunctionRegistry.Resolve(function), function, 1);
        }
    }

    /// <summary>
    /// Emits the structured reference the lexer just produced. The whole reference, table name
    /// included, is kept as text so that rendering the program back gives the original spelling.
    /// </summary>
    private void EmitTableReference(string? tableName, int start)
    {
        int end = _current.Start + _current.Length;
        string text = _text[start..end];
        _builder.EmitTableReference(TableRef.Parse(tableName, _current.Text, text));
    }

    private void EnterDepth()
    {
        if (++_depth > MaxDepth)
            throw new FormulaParseException($"The formula nests deeper than {MaxDepth} levels", _text, _current.Start);
    }

    private void Advance() => _current = _lexer.Next();

    private void Expect(TokenKind kind, string expected)
    {
        if (_current.Kind != kind)
            throw new FormulaParseException($"Expected '{expected}'", _text, _current.Start);
        Advance();
    }

    private static string DescribeArity(FunctionDefinition definition) =>
        definition.MaxArgs == FunctionDefinition.Unlimited
            ? $"at least {definition.MinArgs} argument(s)"
            : definition.MinArgs == definition.MaxArgs
                ? $"{definition.MinArgs} argument(s)"
                : $"{definition.MinArgs}-{definition.MaxArgs} arguments";

    private static int BinaryPrecedence(TokenKind kind) => kind switch
    {
        TokenKind.Equal or TokenKind.NotEqual or TokenKind.Less or
        TokenKind.LessOrEqual or TokenKind.Greater or TokenKind.GreaterOrEqual => 1,
        TokenKind.Ampersand => 2,
        TokenKind.Plus or TokenKind.Minus => 3,
        TokenKind.Star or TokenKind.Slash => 4,
        TokenKind.Caret => 5,
        _ => 0,
    };

    private static OpCode BinaryOpCode(TokenKind kind) => kind switch
    {
        TokenKind.Plus => OpCode.Add,
        TokenKind.Minus => OpCode.Subtract,
        TokenKind.Star => OpCode.Multiply,
        TokenKind.Slash => OpCode.Divide,
        TokenKind.Caret => OpCode.Power,
        TokenKind.Ampersand => OpCode.Concat,
        TokenKind.Equal => OpCode.Equal,
        TokenKind.NotEqual => OpCode.NotEqual,
        TokenKind.Less => OpCode.Less,
        TokenKind.LessOrEqual => OpCode.LessOrEqual,
        TokenKind.Greater => OpCode.Greater,
        TokenKind.GreaterOrEqual => OpCode.GreaterOrEqual,
        _ => throw new InvalidOperationException($"{kind} is not a binary operator."),
    };
}
