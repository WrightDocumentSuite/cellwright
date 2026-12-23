using System.Buffers;
using System.Text;

namespace Cellwright;

/// <summary>
/// What a file spells differently from a person besides the names of functions: the names
/// <c>LET</c> and <c>LAMBDA</c> introduce, and the spill suffix of <c>A1#</c>.
/// </summary>
/// <remarks>
/// <para>
/// A file writes a local name as <c>_xlpm.x</c> wherever it stands, an optional parameter
/// <c>[y]</c> as <c>_xlop.y</c> where it is introduced, and <c>A1#</c> as
/// <c>_xlfn.ANCHORARRAY(A1)</c> (MS-XLSX 2.2.2). None of this is decoration: Excel refuses to
/// open a workbook that holds a <c>LET</c> name or a spill suffix written the way it is typed.
/// </para>
/// <para>
/// Whether a word is a local name depends on where it stands. The rules below are the ones Excel
/// followed when it was given several hundred formulas to store. A name is known from the end of
/// its own value to the closing bracket of its call. It wins over a column of the same letters:
/// after <c>LET(a,A1,b,A3,…</c> the text <c>a:b</c> is a range between two variables. It loses to
/// a sheet, a table and a function of the same name, and the character behind the word is what
/// gives those away: <c>x!A1</c>, <c>Sales[Amount]</c>, <c>SUM(A1)</c>.
/// </para>
/// </remarks>
internal static class FormulaLocals
{
    /// <summary>The prefix a file puts in front of a local name.</summary>
    public const string Prefix = "_xlpm.";

    /// <summary>The prefix that stands for the square brackets around an optional parameter.</summary>
    public const string OptionalPrefix = "_xlop.";

    private const string SpillFunction = "ANCHORARRAY";

    /// <summary>The calls that introduce names. A longer name ending in one of them only costs a scan.</summary>
    private static readonly SearchValues<string> IntroducingCalls =
        SearchValues.Create(["LET(", "LAMBDA("], StringComparison.OrdinalIgnoreCase);

    private static readonly SearchValues<string> FileSpellings =
        SearchValues.Create([Prefix, OptionalPrefix, SpillFunction + "("], StringComparison.OrdinalIgnoreCase);

    private enum MarkKind : byte
    {
        /// <summary>A local name, where it is introduced or where it is read.</summary>
        Name,

        /// <summary>An optional parameter where it is introduced.</summary>
        OptionalName,

        /// <summary>An operand with the spill suffix behind it.</summary>
        Spill,

        /// <summary>The call a file writes for a spill suffix behind one cell.</summary>
        SpillCall,
    }

    private enum BracketKind : byte
    {
        /// <summary>Parentheses or a call that introduces nothing.</summary>
        Plain,

        Let,

        Lambda,

        SpillCall,
    }

    /// <summary>
    /// Respells local names and spill suffixes the way a file does. Text that is spelled so
    /// already stays as it is, and a formula with neither comes back as the same string.
    /// </summary>
    public static string Qualify(string formula)
    {
        if (!formula.Contains('#', StringComparison.Ordinal) && !MayIntroduceNames(formula))
            return formula;

        var edits = new List<Edit>();
        foreach (Mark mark in new Scanner(formula).Run())
        {
            switch (mark.Kind)
            {
                case MarkKind.Name when !mark.IsPrefixed:
                    edits.Add(new Edit(mark.Start, 0, Prefix));
                    break;

                case MarkKind.OptionalName when !mark.IsPrefixed:
                    ReadOnlySpan<char> name = WithoutPrefix(formula.AsSpan(mark.Start + 1, mark.End - mark.Start - 2).Trim(), Prefix);
                    edits.Add(new Edit(mark.Start, mark.End - mark.Start, $"{OptionalPrefix}{name}"));
                    break;

                case MarkKind.Spill:
                    // The operand is behind us, so the call has to open in front of whatever was
                    // respelled inside it.
                    int first = edits.FindIndex(edit => edit.At >= mark.Start);
                    edits.Insert(first < 0 ? edits.Count : first, new Edit(mark.Start, 0, $"{FutureFunctions.Prefix}{SpillFunction}("));
                    edits.Add(new Edit(mark.End - 1, 1, ")"));
                    break;

                default:
                    break;
            }
        }

        return Apply(formula, edits);
    }

    /// <summary>
    /// Respells a formula from a file the way a person types it, undoing <see cref="Qualify"/>.
    /// </summary>
    /// <remarks>
    /// A file can say things nobody can type: a variable <c>_xlpm.a</c> beside the real column
    /// <c>A:A</c>, or a call of a variable whose name has become a function since. Dropping the
    /// prefix there would change the formula, so a respelling counts only when it leads back to
    /// the text it came from.
    /// </remarks>
    public static string Unqualify(string formula)
    {
        if (!formula.AsSpan().ContainsAny(FileSpellings))
            return formula;

        return UnqualifyNames(UnqualifySpills(formula));
    }

    /// <summary>
    /// Where the local names of a formula stand, in order, or <see langword="null"/> when it
    /// introduces none. An edit that moves references has to step over them.
    /// </summary>
    public static List<Range>? Find(string formula)
    {
        if (!MayIntroduceNames(formula))
            return null;

        List<Range>? names = null;
        foreach (Mark mark in new Scanner(formula).Run())
        {
            if (mark.Kind is MarkKind.Name or MarkKind.OptionalName)
                (names ??= []).Add(mark.Start..mark.End);
        }

        return names;
    }

    /// <summary>
    /// Whether a word that is a known local name means that name where it stands, rather than a
    /// sheet, a table or one side of a reference.
    /// </summary>
    public static bool ReadsAsName(ReadOnlySpan<char> text, int start, int end)
    {
        if (end >= text.Length)
            return true;

        switch (text[end])
        {
            case '!' or '[' or '$':
                return false;

            case ':' when end + 1 < text.Length && text[end + 1] == '$':
                // A:$A is a column whatever the first letter stands for: a dollar sign belongs to
                // references only, and Excel refuses a file that says _xlpm.a:$A.
                int probe = start;
                return !FormulaText.TryScanReference(text, ref probe, out FormulaText.ReferenceToken token) ||
                    token.End.Kind != RefPartKind.Column;

            default:
                return true;
        }
    }

    /// <summary>Whether text is one word that could name something, with nothing around it.</summary>
    public static bool IsName(ReadOnlySpan<char> text)
    {
        for (int i = 0; i < text.Length; i++)
        {
            if (!ReferenceScanner.IsNameChar(text[i], first: i == 0))
                return false;
        }

        return !text.IsEmpty;
    }

    /// <summary>A word as it reads without the prefix a file puts in front of it, if it has it.</summary>
    public static ReadOnlySpan<char> WithoutPrefix(ReadOnlySpan<char> word, string prefix) =>
        word.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ? word[prefix.Length..] : word;

    private static bool MayIntroduceNames(string formula) => formula.AsSpan().ContainsAny(IntroducingCalls);

    private static string UnqualifySpills(string formula)
    {
        var edits = new List<Edit>();
        foreach (Mark mark in new Scanner(formula).Run())
        {
            if (mark.Kind != MarkKind.SpillCall)
                continue;

            int opening = formula.IndexOf('(', mark.Start);
            edits.Add(new Edit(mark.Start, opening + 1 - mark.Start, ""));
            edits.Add(new Edit(mark.End - 1, 1, "#"));
        }

        return KeepIfReversible(formula, Apply(formula, edits));
    }

    private static string UnqualifyNames(string formula)
    {
        var edits = new List<Edit>();
        foreach (Mark mark in new Scanner(formula).Run())
        {
            if (!mark.IsPrefixed)
                continue;

            if (mark.Kind == MarkKind.Name)
            {
                edits.Add(new Edit(mark.Start, Prefix.Length, ""));
            }
            else if (mark.Kind == MarkKind.OptionalName)
            {
                edits.Add(new Edit(mark.Start, OptionalPrefix.Length, "["));
                edits.Add(new Edit(mark.End, 0, "]"));
            }
        }

        return KeepIfReversible(formula, Apply(formula, edits));
    }

    /// <summary>The typed text, if a file spells both the same way; case is not part of a prefix.</summary>
    private static string KeepIfReversible(string formula, string typed) =>
        ReferenceEquals(typed, formula) || Qualify(typed).Equals(Qualify(formula), StringComparison.OrdinalIgnoreCase)
            ? typed
            : formula;

    private static string Apply(string formula, List<Edit> edits)
    {
        if (edits.Count == 0)
            return formula;

        var builder = new StringBuilder(formula.Length + (edits.Count * Prefix.Length));
        int copied = 0;
        foreach (Edit edit in edits)
        {
            builder.Append(formula, copied, edit.At - copied).Append(edit.Insert);
            copied = edit.At + edit.Remove;
        }

        return builder.Append(formula, copied, formula.Length - copied).ToString();
    }

    /// <summary>One replacement in formula text: drop some characters, put others in their place.</summary>
    private readonly record struct Edit(int At, int Remove, string Insert);

    /// <summary>Something a file spells its own way, and whether this text already does.</summary>
    private readonly record struct Mark(MarkKind Kind, int Start, int End, bool IsPrefixed);

    private readonly record struct LocalName(string Name, bool IsPrefixed);

    /// <summary>A pair of parentheses being read, and what its arguments may introduce.</summary>
    private sealed class Bracket(BracketKind kind, int start, int contentStart, int knownNames)
    {
        public BracketKind Kind => kind;

        /// <summary>Where the call begins, its name included.</summary>
        public int Start => start;

        public int ContentStart => contentStart;

        /// <summary>How many names were known outside; the rest go when the bracket closes.</summary>
        public int KnownNames => knownNames;

        public bool AtArgumentStart { get; set; } = true;

        /// <summary>Whether the argument that starts next may introduce a name.</summary>
        public bool TakesName { get; set; } = kind is BracketKind.Let or BracketKind.Lambda;

        /// <summary>The <c>LET</c> name whose value is being read. The value cannot see it yet.</summary>
        public LocalName? Pending { get; set; }
    }

    /// <summary>Walks a formula once and notes everything a file spells its own way.</summary>
    private ref struct Scanner(ReadOnlySpan<char> text)
    {
        private readonly ReadOnlySpan<char> _text = text;
        private readonly List<Mark> _marks = [];
        private readonly List<LocalName> _known = [];
        private readonly Stack<Bracket> _brackets = new();
        private int _position = 0;

        // The operand read last. A '#' right behind it is the spill suffix; anywhere else the
        // character begins an error literal.
        private int _operandStart = 0;
        private int _operandEnd = -1;
        private bool _operandIsCell = false;

        public List<Mark> Run()
        {
            while (_position < _text.Length)
            {
                char c = _text[_position];
                if (char.IsWhiteSpace(c))
                {
                    _position++;
                    continue;
                }

                if (_brackets.TryPeek(out Bracket? bracket) && bracket.AtArgumentStart)
                {
                    bracket.AtArgumentStart = false;
                    if (bracket.TakesName && TryIntroduceName(bracket))
                        continue;
                }

                switch (c)
                {
                    case '"':
                        _position = FormulaText.SkipStringLiteral(_text, _position);
                        break;
                    case '{':
                        _position = SkipArrayConstant(_text, _position);
                        break;
                    case '(':
                        // Right behind an operand the bracket calls it: LAMBDA(x,x+1)(5).
                        Open(BracketKind.Plain, _operandEnd == _position ? _operandStart : _position, _position + 1);
                        break;
                    case ')':
                        Close();
                        break;
                    case ',':
                        StartNextArgument();
                        break;
                    case '#':
                        ReadNumberSign();
                        break;
                    default:
                        ReadWord();
                        break;
                }
            }

            return _marks;
        }

        /// <summary>
        /// Reads an argument that introduces a name: a lone word with a comma behind it, or, for
        /// <c>LAMBDA</c>, one in square brackets. <c>TRUE</c> and <c>FALSE</c> are values and
        /// cannot be names.
        /// </summary>
        private bool TryIntroduceName(Bracket bracket)
        {
            int start = _position;
            bool isOptional = bracket.Kind == BracketKind.Lambda && _text[start] == '[';
            int end = isOptional ? FormulaText.SkipBracketedReference(_text, start) : SkipName(_text, start);
            ReadOnlySpan<char> word = isOptional ? _text[(start + 1)..Math.Max(start + 1, end - 1)].Trim() : _text[start..end];
            if (!IsName(word) ||
                word.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || word.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            int comma = end;
            while (comma < _text.Length && char.IsWhiteSpace(_text[comma]))
                comma++;
            if (comma >= _text.Length || _text[comma] != ',')
                return false;

            bool isMarkedOptional = bracket.Kind == BracketKind.Lambda && word.StartsWith(OptionalPrefix, StringComparison.OrdinalIgnoreCase);
            ReadOnlySpan<char> name = WithoutPrefix(word, isMarkedOptional ? OptionalPrefix : Prefix);
            bool isPrefixed = !isOptional && name.Length < word.Length;
            _marks.Add(new Mark(isOptional || isMarkedOptional ? MarkKind.OptionalName : MarkKind.Name, start, end, isPrefixed));

            var introduced = new LocalName(name.ToString(), isPrefixed);
            if (bracket.Kind == BracketKind.Let)
            {
                bracket.Pending = introduced;
                bracket.TakesName = false;
            }
            else
            {
                _known.Add(introduced);
            }

            bracket.AtArgumentStart = true;
            _position = comma + 1;
            return true;
        }

        private void StartNextArgument()
        {
            _position++;
            if (!_brackets.TryPeek(out Bracket? bracket))
                return;

            // The value of a LET name ends here, and from here on the name can be read. A comma
            // that ends anything else ends the introductions as well.
            bracket.AtArgumentStart = true;
            bracket.TakesName = bracket.Pending is not null;
            if (bracket.Pending is { } introduced)
                _known.Add(introduced);
            bracket.Pending = null;
        }

        private void Open(BracketKind kind, int start, int contentStart)
        {
            _brackets.Push(new Bracket(kind, start, contentStart, _known.Count));
            _position = contentStart;
        }

        private void Close()
        {
            int closing = _position++;
            if (!_brackets.TryPop(out Bracket? bracket))
                return;

            _known.RemoveRange(bracket.KnownNames, _known.Count - bracket.KnownNames);
            if (bracket.Kind == BracketKind.SpillCall && _operandIsCell &&
                _operandStart == bracket.ContentStart && _operandEnd == closing)
            {
                _marks.Add(new Mark(MarkKind.SpillCall, bracket.Start, _position, IsPrefixed: true));
            }

            SetOperand(bracket.Start, _position);
        }

        private void ReadNumberSign()
        {
            if (_operandEnd == _position)
            {
                SetOperand(_operandStart, _position + 1);
                _marks.Add(new Mark(MarkKind.Spill, _operandStart, _operandEnd, IsPrefixed: false));
                return;
            }

            // A spill reference to a deleted cell is #REF!#, so this one error counts as a cell.
            int end = FormulaText.SkipErrorLiteral(_text, _position);
            bool isLostCell = _text[_position..end].Equals("#REF!", StringComparison.OrdinalIgnoreCase);
            SetOperand(_position, end, isLostCell);
        }

        private void ReadWord()
        {
            int start = _position;
            int end = SkipName(_text, start);
            if (end > start && end < _text.Length && _text[end] == '(')
            {
                OpenCall(start, end);
                return;
            }

            if (end > start && IsKnown(_text[start..end], out bool isPrefixed) && ReadsAsName(_text, start, end))
            {
                _marks.Add(new Mark(MarkKind.Name, start, end, isPrefixed));
                SetOperand(start, end);
                return;
            }

            int reference = start;
            if (FormulaText.TryScanReference(_text, ref reference, out FormulaText.ReferenceToken token))
            {
                SetOperand(start, reference, token is { ExternalBook: 0, Start.Kind: RefPartKind.Cell, End.Kind: RefPartKind.None });
                return;
            }

            int qualified = start;
            if (ReferenceScanner.TryScanSheetPrefix(_text, ref qualified, out _))
            {
                ReadQualifiedWord(start, qualified);
            }
            else if (end < _text.Length && _text[end] == '[')
            {
                // A table, or a bare [@Column]; in [1]!Name the brackets hold a workbook instead.
                int closing = FormulaText.SkipBracketedReference(_text, end);
                if (closing < _text.Length && _text[closing] == '!')
                    ReadQualifiedWord(start, closing + 1);
                else
                    SetOperand(start, closing);
            }
            else if (end > start)
            {
                SetOperand(start, end);
            }
            else
            {
                _position = SkipNumber(_text, start);
            }
        }

        /// <summary>Reads what a sheet or workbook prefix qualifies. None of it is a local name.</summary>
        private void ReadQualifiedWord(int start, int word)
        {
            int end = word < _text.Length && _text[word] == '#'
                ? FormulaText.SkipErrorLiteral(_text, word)
                : SkipName(_text, word);
            if (end < _text.Length && _text[end] == '(')
                Open(BracketKind.Plain, start, end + 1);
            else
                SetOperand(start, end);
        }

        private void OpenCall(int start, int end)
        {
            ReadOnlySpan<char> word = _text[start..end];
            ReadOnlySpan<char> function = WithoutPrefix(word, FutureFunctions.Prefix);
            BracketKind kind = BracketKind.Plain;
            if (function.Equals("LET", StringComparison.OrdinalIgnoreCase))
                kind = BracketKind.Let;
            else if (function.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase))
                kind = BracketKind.Lambda;
            else if (function.Equals(SpillFunction, StringComparison.OrdinalIgnoreCase) && function.Length < word.Length)
                kind = BracketKind.SpillCall;
            else if (IsKnown(word, out bool isPrefixed) && (isPrefixed || !WorksheetFunctions.Contains(word.ToString())))
                _marks.Add(new Mark(MarkKind.Name, start, end, isPrefixed));

            Open(kind, start, end + 1);
        }

        /// <summary>
        /// Whether a word names something introduced further out. Where the name was introduced
        /// with its prefix, a bare word is something else: a file keeps the two apart.
        /// </summary>
        private readonly bool IsKnown(ReadOnlySpan<char> word, out bool isPrefixed)
        {
            ReadOnlySpan<char> name = WithoutPrefix(word, Prefix);
            isPrefixed = name.Length < word.Length;
            foreach (LocalName known in _known)
            {
                if ((isPrefixed || !known.IsPrefixed) && name.Equals(known.Name, StringComparison.OrdinalIgnoreCase))
                    return true;
            }

            return false;
        }

        private void SetOperand(int start, int end, bool isCell = false)
        {
            _operandStart = start;
            _operandEnd = end;
            _operandIsCell = isCell;
            _position = end;
        }

        private static int SkipName(ReadOnlySpan<char> text, int position)
        {
            int i = position;
            while (i < text.Length && ReferenceScanner.IsNameChar(text[i], first: i == position))
                i++;
            return i;
        }

        /// <summary>Steps over an array constant; braces do not nest, but strings may hold them.</summary>
        private static int SkipArrayConstant(ReadOnlySpan<char> text, int position)
        {
            int i = position + 1;
            while (i < text.Length && text[i] != '}')
                i = text[i] == '"' ? FormulaText.SkipStringLiteral(text, i) : i + 1;
            return Math.Min(i + 1, text.Length);
        }

        /// <summary>
        /// Steps over a number, so that the exponent of <c>1E3</c> is not read as a name, or over
        /// one character of anything else.
        /// </summary>
        private static int SkipNumber(ReadOnlySpan<char> text, int position)
        {
            int i = position;
            while (i < text.Length && (char.IsAsciiDigit(text[i]) || text[i] == '.'))
                i++;
            if (i == position)
                return position + 1;

            int exponent = i + 1;
            if (i >= text.Length || text[i] is not ('e' or 'E'))
                return i;
            if (exponent < text.Length && text[exponent] is '+' or '-')
                exponent++;
            if (exponent >= text.Length || !char.IsAsciiDigit(text[exponent]))
                return i;
            while (exponent < text.Length && char.IsAsciiDigit(text[exponent]))
                exponent++;
            return exponent;
        }
    }
}
