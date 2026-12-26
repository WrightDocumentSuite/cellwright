namespace Cellwright.Formulas.Patterns;

/// <summary>
/// Reads the text of a pattern. The syntax is that of PCRE2 with the options that Excel sets, and
/// a mistake is a mistake here where it is one there.
/// </summary>
internal sealed partial class PatternParser
{
    private const int MaxDepth = 250;
    private const int MaxRepeat = 65535;
    private const int MaxNameLength = 128;
    private const int MaxNames = 10000;
    private const int MaxArgument = 65535;

    // The release that a pattern can ask for: (?(VERSION>=10.4)…).
    private const int MajorVersion = 10;
    private const int MinorVersion = 46;

    private readonly PatternText _text;
    private readonly PatternSettings _settings = new();
    private readonly Stack<Level> _levels = new();
    private readonly List<GroupName> _names = [];

    private PatternOptions _options;
    private Level _level;
    private int _groupCount;
    private bool _sharesNumbers;
    private bool _namesLineEnd;

    /// <summary>Inside of <c>\Q…\E</c>.</summary>
    private bool _isQuoted;

    /// <summary>Whether what was read last can be repeated.</summary>
    private bool _isRepeatable;

    /// <summary>The item whose quantifier was read last, and may yet be made lazy or possessive.</summary>
    private PatternNode? _repeated;

    /// <summary>After <c>(?(</c>, when the condition has to be an assertion.</summary>
    private bool _needsAssertion;

    /// <summary>Where the last verb begins, with the mark that its name was made into.</summary>
    private int _verbStart;

    private PatternParser(string pattern, bool ignoreCase)
    {
        _text = new PatternText(pattern);
        _options = ignoreCase ? PatternOptions.IgnoreCase : 0;
        _level = new Level(new GroupNode(GroupKind.Plain), _options);
        _levels.Push(_level);
    }

    private List<PatternNode> Items => _level.Group.Branches[^1].Items;

    /// <exception cref="PatternException">The pattern has a mistake.</exception>
    public static ParsedPattern Parse(string pattern, bool ignoreCase)
    {
        PatternParser parser = new(pattern, ignoreCase);
        parser.ReadSettings();
        if (HasHalfPair(pattern))
            throw new PatternException("Half of a pair is no character.");
        while (!parser._text.AtEnd)
            parser.ReadItem();
        if (parser._levels.Count != 1)
            throw new PatternException("A closing parenthesis is missing.");

        return new ParsedPattern
        {
            Settings = parser._settings,
            Root = parser._level.Group,
            GroupCount = parser._groupCount,
            Names = parser._names,
            SharesNumbers = parser._sharesNumbers,
            NamesLineEnd = parser._namesLineEnd,
        };
    }

    /// <summary>Whether a text has a surrogate without its other half.</summary>
    public static bool HasHalfPair(ReadOnlySpan<char> text)
    {
        for (int i = text.IndexOfAnyInRange('\uD800', '\uDFFF'); i >= 0 && i < text.Length; i++)
        {
            if (!char.IsSurrogate(text[i]))
                continue;
            if (!char.IsHighSurrogate(text[i]) || i + 1 == text.Length || !char.IsLowSurrogate(text[i + 1]))
                return true;
            i++;
        }

        return false;
    }

    private void ReadItem()
    {
        if (_levels.Count - 1 > MaxDepth)
            throw new PatternException("The parentheses are nested too deeply.");

        if (_isQuoted)
        {
            ReadQuoted();
            return;
        }

        if (_text.Is(@"\Q") || _text.Is(@"\E"))
        {
            _isQuoted = _text.IsAhead(1, 'Q');
            _text.Position += 2;
            return;
        }

        if (SkipsComment())
            return;

        if (_needsAssertion && !IsAssertionAhead())
            throw new PatternException("The condition has to be an assertion.");

        bool isCondition = _needsAssertion;
        _needsAssertion = false;
        bool wasRepeatable = _isRepeatable;
        _isRepeatable = false;
        PatternNode? repeated = _repeated;
        _repeated = null;

        int character = _text.Next();
        if (repeated is not null && (character is '?' or '+'))
        {
            repeated.Repeat = repeated.Repeat! with
            {
                Kind = character == '+' ? RepeatKind.Possessive : ByGreed(RepeatKind.Lazy),
            };
            return;
        }

        switch (character)
        {
            case '\\':
                ReadEscape();
                break;
            case '^':
                Add(new PlaceNode(Has(PatternOptions.Multiline) ? PlaceKind.LineCircumflex : PlaceKind.Circumflex));
                break;
            case '$':
                Add(new PlaceNode(Has(PatternOptions.Multiline) ? PlaceKind.LineDollar : PlaceKind.Dollar));
                break;
            case '.':
                AddRepeatable(Has(PatternOptions.DotAll) ? AnyCharacter() : NotLineEnd());
                break;
            case '*':
                Repeat(wasRepeatable, 0, Quantifier.Unlimited);
                break;
            case '+':
                Repeat(wasRepeatable, 1, Quantifier.Unlimited);
                break;
            case '?':
                Repeat(wasRepeatable, 0, 1);
                break;
            case '{':
                if (TryReadCounts(out int min, out int max))
                    Repeat(wasRepeatable, min, max);
                else
                    AddLiteral('{');
                break;
            case '[':
                ReadClass();
                break;
            case '(':
                ReadGroup(isCondition);
                break;
            case '|':
                if (_level.ResetsCount)
                {
                    _level.MaxCount = Math.Max(_level.MaxCount, _groupCount);
                    _groupCount = _level.StartCount;
                }

                _level.Group.Branches.Add(new GroupBranch());
                break;
            case ')':
                CloseGroup();
                break;
            default:
                AddLiteral(character);
                break;
        }
    }

    private void ReadQuoted()
    {
        if (_text.Is(@"\E"))
        {
            _text.Position += 2;
            _isQuoted = false;
            return;
        }

        if (_needsAssertion)
            throw new PatternException("The condition has to be an assertion.");
        AddLiteral(_text.Next());
        _repeated = null;
    }

    private bool SkipsComment()
    {
        if (Has(PatternOptions.Extended))
        {
            char next = _text.Text[_text.Position];
            if (next is >= '\t' and <= '\r' or ' ' or '\x85' or '\u200E' or '\u200F' or '\u2028' or '\u2029')
            {
                _text.Position++;
                return true;
            }

            if (next == '#')
            {
                while (!_text.AtEnd)
                {
                    int length = LineEndAt(_text.Position);
                    if (length > 0)
                    {
                        _text.Position += length;
                        break;
                    }

                    _text.Position++;
                }

                return true;
            }
        }

        if (!_text.Is("(?#"))
            return false;

        int end = _text.Text.IndexOf(')', _text.Position + 3);
        if (end < 0)
            throw new PatternException("The comment has no end.");
        _text.Position = end + 1;
        return true;
    }

    private int LineEndAt(int position)
    {
        char unit = _text.Text[position];
        bool isCrLf = unit == '\r' && position + 1 < _text.Text.Length && _text.Text[position + 1] == '\n';
        return _settings.LineEnd switch
        {
            LineEnd.Cr => unit == '\r' ? 1 : 0,
            LineEnd.Lf => unit == '\n' ? 1 : 0,
            LineEnd.Nul => unit == '\0' ? 1 : 0,
            LineEnd.CrLf => isCrLf ? 2 : 0,
            LineEnd.AnyCrLf => isCrLf ? 2 : unit is '\r' or '\n' ? 1 : 0,
            _ => isCrLf ? 2 : CharacterClasses.VerticalSpace.Contains(unit) ? 1 : 0,
        };
    }

    private bool IsAssertionAhead()
    {
        if (!_text.Is('(') || _text.Left < 4)
            return false;
        if (_text.IsAhead(1, '*'))
            return char.IsAsciiLetterLower(_text.Text[_text.Position + 2]);
        return _text.IsAhead(1, '?') &&
            (_text.IsAhead(2, '=') || _text.IsAhead(2, '!') ||
             (_text.IsAhead(2, '<') && (_text.IsAhead(3, '=') || _text.IsAhead(3, '!'))));
    }

    private bool Has(PatternOptions option) => (_options & option) != 0;

    private void Add(PatternNode item) => Items.Add(item);

    private void AddRepeatable(PatternNode item)
    {
        Items.Add(item);
        _isRepeatable = true;
    }

    private void AddLiteral(int character) => AddRepeatable(Literal(character));

    private CaseRule Rule =>
        Has(PatternOptions.Restricted) ? CaseRule.Restricted
        : _settings.TurkishCase ? CaseRule.Turkish
        : CaseRule.Unicode;

    private CharacterNode Literal(int character)
    {
        if (character is '\r' or '\n')
            _namesLineEnd = true;

        CharSet? variants = null;
        bool hasMany = false;
        if (Has(PatternOptions.IgnoreCase))
        {
            Span<int> buffer = stackalloc int[2];
            ReadOnlySpan<int> all = CharacterClasses.CaseVariants(character, Rule, buffer);
            if (all.Length > 1)
                variants = CharSet.Of(all);

            // The Turkish sets hold two characters each, and PCRE2 has them with the larger ones.
            hasMany = all.Length > 2 || (Rule == CaseRule.Turkish && (character is 'i' or 'I' or 0x130 or 0x131));
        }

        return new CharacterNode
        {
            Character = character,
            IgnoresCase = Has(PatternOptions.IgnoreCase),
            Variants = variants,
            HasManyVariants = hasMany,
        };
    }

    private static SetNode AnyCharacter() => new(CharSet.All, new SetOrigin(SetForm.Any), 1);

    /// <summary>What the dot matches when it stops at the end of a line, and <c>\N</c> always.</summary>
    private PatternNode NotLineEnd() => _settings.LineEnd switch
    {
        LineEnd.CrLf => new SpecialNode(SpecialKind.DotCrLf),
        LineEnd.Cr => Dot(CharSet.Of('\r')),
        LineEnd.Lf => Dot(CharSet.Of('\n')),
        LineEnd.Nul => Dot(CharSet.Of(0)),
        LineEnd.AnyCrLf => Dot(CharSet.Of('\r', '\n')),
        _ => Dot(CharacterClasses.VerticalSpace),
    };

    private static SetNode Dot(CharSet ends) => new(ends.Negate(), new SetOrigin(SetForm.Dot), 1);

    private void Repeat(bool isRepeatable, int min, int max)
    {
        if (!isRepeatable)
            throw new PatternException("There is nothing to repeat.");

        PatternNode item = Items[^1];
        if (item is VerbNode)
        {
            // Of the verbs only (*ACCEPT) can be repeated: "succeed when there is nothing better".
            GroupNode group = new(GroupKind.Plain) { Parent = _level.Group };
            group.Branches[0].Items.AddRange(Items[_verbStart..]);
            Items.RemoveRange(_verbStart, Items.Count - _verbStart);
            Items.Add(group);
            item = group;
        }

        item.Repeat = new Quantifier(min, max, ByGreed(RepeatKind.Greedy));
        _repeated = item;
    }

    private RepeatKind ByGreed(RepeatKind kind) =>
        !Has(PatternOptions.Ungreedy) ? kind
        : kind == RepeatKind.Greedy ? RepeatKind.Lazy
        : RepeatKind.Greedy;

    /// <summary>Reads the counts after an opening brace, unless the brace turns out to stand for itself.</summary>
    private bool TryReadCounts(out int min, out int max)
    {
        int start = _text.Position;
        if (!IsCountAhead())
        {
            _text.Position = start;
            min = max = 0;
            return false;
        }

        _text.Position = start;
        _text.SkipBlanks();
        bool hasMin = _text.TryReadNumber(out min, MaxRepeat);
        _text.SkipBlanks();
        max = min;
        if (_text.Take(','))
        {
            _text.SkipBlanks();
            if (!_text.TryReadNumber(out max, MaxRepeat))
                max = Quantifier.Unlimited;
            else if (hasMin && max < min)
                throw new PatternException("The counts are in the wrong order.");
            _text.SkipBlanks();
        }

        _text.Position++;
        return true;
    }

    /// <summary>Whether <c>n}</c>, <c>n,}</c>, <c>,m}</c> or <c>n,m}</c> comes next.</summary>
    private bool IsCountAhead()
    {
        _text.SkipBlanks();
        bool hasMin = SkipDigits();
        _text.SkipBlanks();
        if (_text.Is('}'))
            return hasMin;
        if (!_text.Take(','))
            return false;
        _text.SkipBlanks();
        bool hasMax = SkipDigits();
        _text.SkipBlanks();
        return (hasMin || hasMax) && _text.Is('}');

        bool SkipDigits()
        {
            int start = _text.Position;
            while (_text.IsDigit)
                _text.Position++;
            return _text.Position > start;
        }
    }

    /// <summary>Reads the options that can stand at the very start of a pattern.</summary>
    private void ReadSettings()
    {
        bool restricted = false;
        while (true)
        {
            if (Skips("(*UTF)") || Skips("(*UTF16)") || Skips("(*UCP)") || Skips("(*NO_JIT)"))
                continue;

            if (Skips("(*NOTEMPTY)"))
                _settings.NotEmpty = true;
            else if (Skips("(*NOTEMPTY_ATSTART)"))
                _settings.NotEmptyAtStart = true;
            else if (Skips("(*NO_AUTO_POSSESS)"))
                _settings.NoAutoPossess = true;
            else if (Skips("(*NO_DOTSTAR_ANCHOR)"))
                _settings.NoDotStarAnchor = true;
            else if (Skips("(*NO_START_OPT)"))
                _settings.NoStartOptimization = true;
            else if (Skips("(*CASELESS_RESTRICT)"))
                restricted = true;
            else if (Skips("(*TURKISH_CASING)"))
                _settings.TurkishCase = true;
            else if (Skips("(*LIMIT_HEAP="))
                _settings.HeapLimit = ReadLimit();
            else if (Skips("(*LIMIT_MATCH="))
                _settings.StepLimit = ReadLimit();
            else if (Skips("(*LIMIT_DEPTH=") || Skips("(*LIMIT_RECURSION="))
                _settings.DepthLimit = ReadLimit();
            else if (Skips("(*CR)"))
                _settings.LineEnd = LineEnd.Cr;
            else if (Skips("(*LF)"))
                _settings.LineEnd = LineEnd.Lf;
            else if (Skips("(*CRLF)"))
                _settings.LineEnd = LineEnd.CrLf;
            else if (Skips("(*ANY)"))
                _settings.LineEnd = LineEnd.Any;
            else if (Skips("(*NUL)"))
                _settings.LineEnd = LineEnd.Nul;
            else if (Skips("(*ANYCRLF)"))
                _settings.LineEnd = LineEnd.AnyCrLf;
            else if (Skips("(*BSR_ANYCRLF)"))
                _settings.ShortLineEnds = true;
            else if (Skips("(*BSR_UNICODE)"))
                _settings.ShortLineEnds = false;
            else
                break;
        }

        if (!restricted)
            return;
        if (_settings.TurkishCase)
            throw new PatternException("Turkish letters cannot be held to ASCII.");
        _options |= PatternOptions.Restricted;

        bool Skips(string option)
        {
            if (!_text.Is(option))
                return false;
            _text.Position += option.Length;
            return true;
        }

        long ReadLimit()
        {
            long limit = 0;
            int start = _text.Position;
            while (_text.IsDigit && limit <= uint.MaxValue / 10 - 1)
                limit = limit * 10 + (_text.Text[_text.Position++] - '0');
            if (_text.Position == start || !_text.Take(')'))
                throw new PatternException("The limit is not a number.");
            return limit;
        }
    }

    /// <summary>What a pair of parentheses changes until it closes.</summary>
    private sealed class Level(GroupNode group, PatternOptions options)
    {
        public GroupNode Group { get; } = group;

        /// <summary>The options before the group, which are in force again after it.</summary>
        public PatternOptions Options { get; } = options;

        /// <summary>Whether each branch counts its groups from the same number.</summary>
        public bool ResetsCount { get; init; }

        public int StartCount { get; init; }

        public int MaxCount { get; set; }
    }

    [Flags]
    private enum PatternOptions
    {
        IgnoreCase = 1,
        Multiline = 1 << 1,
        DotAll = 1 << 2,
        Extended = 1 << 3,
        ExtendedMore = 1 << 4,
        Ungreedy = 1 << 5,
        SharedNames = 1 << 6,
        NoCapture = 1 << 7,
        Restricted = 1 << 8,
        AsciiDigit = 1 << 9,
        AsciiSpace = 1 << 10,
        AsciiWord = 1 << 11,
        AsciiPosix = 1 << 12,
        AsciiPosixDigit = 1 << 13,
    }
}
