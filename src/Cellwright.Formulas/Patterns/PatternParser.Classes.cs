namespace Cellwright.Formulas.Patterns;

internal sealed partial class PatternParser
{
    private const int MaxClassDepth = 15;

    /// <summary>How long a set of the first 256 characters is in the code of PCRE2.</summary>
    private const int ClassSize = 17;

    /// <summary>Reads what follows an opening bracket outside of a class.</summary>
    private void ReadClass()
    {
        // The ends of words, in the way of an older library.
        bool startsWord = _text.Is("[:<:]]");
        if (startsWord || _text.Is("[:>:]]"))
        {
            _text.Position += 6;
            Add(new PlaceNode(PlaceKind.WordEdge, Has(PatternOptions.AsciiWord)));
            GroupNode group = new(startsWord ? GroupKind.LookAhead : GroupKind.LookBehind) { Parent = _level.Group };
            group.Branches[0].Items.Add(new SetNode(
                CharacterClasses.Word, new SetOrigin(SetForm.Property, PropertyKind.Word), 3));
            AddRepeatable(group);
            return;
        }

        if (FindPosixEnd() >= 0)
            throw new PatternException("A class of POSIX stands inside of brackets only.");
        AddRepeatable(ReadClassBody(ClassMode.Plain));
    }

    /// <summary>Reads what follows <c>(?</c> when that is a bracket: an expression that reckons with sets.</summary>
    private void ReadSetExpression()
    {
        _text.Position++;
        AddRepeatable(ReadClassBody(ClassMode.Expression));
    }

    private PatternNode ReadClassBody(ClassMode mode)
    {
        Stack<ClassLevel> levels = new();
        ClassLevel level = OpenClass(mode, isRound: false);
        levels.Push(level);
        while (true)
        {
            if (_text.AtEnd)
                throw new PatternException("The class has no end.");

            int character = _text.Next();
            if (_isQuoted)
            {
                if (character == '\\' && _text.Take('E'))
                    _isQuoted = false;
                else if (level.Mode == ClassMode.Expression)
                    throw new PatternException("A character has to be escaped here.");
                else
                    level.AddLiteral(character);
                continue;
            }

            if ((character is ' ' or '\t') &&
                (Has(PatternOptions.ExtendedMore) || level.Mode != ClassMode.Plain))
            {
                continue;
            }

            if (character == '[' && FindPosixEnd() is int end and >= 0)
            {
                ReadPosix(level, end);
                continue;
            }

            if ((character == '[' && level.Mode != ClassMode.Leaf) ||
                (character == '(' && level.Mode == ClassMode.Expression))
            {
                level.PrepareNested();
                if (levels.Count == MaxClassDepth)
                    throw new PatternException("The classes are nested too deeply.");
                level = OpenClass(
                    level.Mode == ClassMode.Expression && character == '[' ? ClassMode.Leaf : level.Mode,
                    isRound: character == '(');
                levels.Push(level);
                continue;
            }

            if (character == ']' || (character == ')' && level.Mode == ClassMode.Expression))
            {
                if (level.Mode == ClassMode.Expression && level.IsRound != (character == ')'))
                    throw new PatternException("The brackets do not match.");

                ClassValue value = level.Close();
                levels.Pop();
                if (levels.Count > 0)
                {
                    ClassLevel nested = level;
                    level = levels.Peek();
                    level.AddNested(nested, value);
                    continue;
                }

                if (mode == ClassMode.Expression && !_text.Take(')'))
                    throw new PatternException("The expression has no end.");
                return level.ToNode(value);
            }

            if (level.Mode == ClassMode.Expression && (character is '+' or '|' or '-' or '&' or '^'))
            {
                level.AddOperator((char)character);
            }
            else if (level.Mode == ClassMode.Expression && character == '!')
            {
                level.AddNegation();
            }
            else if (level.Mode == ClassMode.Plain && (character is '|' or '-' or '&' or '~') &&
                _text.Is((char)character))
            {
                _text.Position++;
                if (_text.Is((char)character))
                    throw new PatternException("The operator is too long.");
                level.AddDoubledOperator((char)character);
            }
            else if (character == '\\')
            {
                ReadClassEscape(level);
            }
            else if (level.Mode == ClassMode.Expression)
            {
                throw new PatternException("A character has to be escaped here.");
            }
            else if (character != '-' || !level.TryStartRange())
            {
                level.AddLiteral(character);
            }
        }
    }

    /// <summary>Reads the start of a class, up to its first member.</summary>
    private ClassLevel OpenClass(ClassMode mode, bool isRound)
    {
        bool isNegated = false;
        while (mode != ClassMode.Expression)
        {
            if (_text.Is(@"\E"))
                _text.Position += 2;
            else if (_text.Is(@"\Q\E"))
                _text.Position += 4;
            else if ((_text.Is(' ') || _text.Is('\t')) && (Has(PatternOptions.ExtendedMore) || mode == ClassMode.Leaf))
                _text.Position++;
            else if (!isNegated && _text.Take('^'))
                isNegated = true;
            else
                break;
        }

        ClassLevel level = new(this, mode, isRound, isNegated);
        if (mode != ClassMode.Expression && _text.Take(']'))
            level.AddLiteral(']');
        return level;
    }

    /// <summary>Where the name of a class of POSIX ends that would begin here, or -1.</summary>
    private int FindPosixEnd()
    {
        if (!_text.Is(':') && !_text.Is('.') && !_text.Is('='))
            return -1;

        string text = _text.Text;
        char end = text[_text.Position];
        for (int i = _text.Position + 1; i + 1 < text.Length; i++)
        {
            if (text[i] == '\\' && (text[i + 1] is ']' or '\\'))
                i++;
            else if (text[i] == ']' || (text[i] == '[' && text[i + 1] == end))
                return -1;
            else if (text[i] == end && text[i + 1] == ']')
                return i;
        }

        return -1;
    }

    private void ReadPosix(ClassLevel level, int end)
    {
        if (!_text.Take(':'))
            throw new PatternException("There are no such classes.");

        bool isNegated = _text.Take('^');
        int index = Array.IndexOf(CharacterClasses.PosixNames, _text.Text[_text.Position..Math.Max(end, _text.Position)]);
        if (index < 0)
            throw new PatternException("There is no such class.");
        _text.Position = end + 2;

        PosixClass name = (PosixClass)index;
        bool isAscii = name == PosixClass.Ascii || Has(PatternOptions.AsciiPosix) ||
            (Has(PatternOptions.AsciiPosixDigit) && (name is PosixClass.Digit or PosixClass.XDigit));
        if (isAscii && Has(PatternOptions.IgnoreCase) && (name is PosixClass.Lower or PosixClass.Upper))
            name = PosixClass.Alpha;
        CharSet set = isAscii ? CharacterClasses.AsciiPosix(name) : CharacterClasses.Posix(name);
        level.AddSet(isNegated ? set.Negate() : set, isProperty: !isAscii && name != PosixClass.Blank);
    }

    private void ReadClassEscape(ClassLevel level)
    {
        Escape escape = NextEscape(inClass: true);
        switch (escape.Letter)
        {
            case Escape.Character:
                level.AddLiteral(escape.Value);
                break;
            case 'b':
                level.AddLiteral('\b');
                break;
            case 'k':
                level.AddLiteral('k');
                break;
            case 'Q':
                _isQuoted = true;
                break;
            case 'E':
                break;
            case 'D' or 'H' or 'P' or 'S' or 'V' or 'W' or 'd' or 'h' or 'p' or 's' or 'v' or 'w':
                (CharSet set, SetOrigin origin) = SetOf(escape.Letter);
                level.AddSet(set, origin.IsProperty);
                break;
            default:
                throw new PatternException("The escape is no member of a class.");
        }
    }

    private enum ClassMode
    {
        /// <summary><c>[…]</c>.</summary>
        Plain,

        /// <summary><c>(?[…])</c>.</summary>
        Expression,

        /// <summary><c>[…]</c> inside of such an expression.</summary>
        Leaf,
    }

    /// <summary>What a class matches, and what it takes in the code of PCRE2.</summary>
    private readonly record struct ClassValue(CharSet Set, int Size, WideParts Wide)
    {
        private const int Mapped = 256;

        public SetForm Form => Wide.Count switch
        {
            0 when Set.IsAll => SetForm.Any,
            0 => HasAllWide ? SetForm.OpenClass : SetForm.Class,
            1 when !Wide.HasProperty => Wide.IsNegated && !Wide.IsMapped ? SetForm.NotWideClass : SetForm.WideClass,
            _ => SetForm.MixedClass,
        };

        /// <summary>For a class without wide parts: whether it has the wide characters.</summary>
        private bool HasAllWide => Set.Contains(Mapped);

        public ClassValue Negate() =>
            new(Set.Negate(), Size, Wide with { IsNegated = !Wide.IsNegated });

        /// <summary>
        /// Joins two classes. A part that has all wide characters, or none, is dropped or makes the
        /// other one needless.
        /// </summary>
        public ClassValue Join(ClassValue other, char sign)
        {
            if (sign == '-')
                return Join(other.Negate(), '&');

            CharSet set = sign switch
            {
                '&' => Set.Intersect(other.Set),
                '^' or '~' => Set.ExceptBoth(other.Set),
                _ => Set.Union(other.Set),
            };
            WideParts wide;
            if (Wide.Count > 0 && other.Wide.Count > 0)
            {
                wide = new WideParts(Wide.Count + other.Wide.Count, false, false, false);
            }
            else
            {
                (ClassValue flat, ClassValue rest) = Wide.Count == 0 ? (this, other) : (other, this);
                wide = sign switch
                {
                    '&' => flat.HasAllWide ? rest.Wide : default,
                    '^' or '~' => rest.Wide with { IsNegated = rest.Wide.IsNegated != flat.HasAllWide },
                    _ => flat.HasAllWide ? default : rest.Wide,
                };
            }

            return new ClassValue(
                set, Size + other.Size + 1, wide with { IsMapped = Wide.IsMapped || other.Wide.IsMapped });
        }
    }

    /// <summary>The parts of a class that tell characters beyond the first 256 apart.</summary>
    /// <param name="Count">How many there are.</param>
    /// <param name="HasProperty">Whether a single one asks for properties.</param>
    /// <param name="IsNegated">Whether a single one says what is not in the class.</param>
    /// <param name="IsMapped">Whether there is anything about the first 256 anywhere in the class.</param>
    private readonly record struct WideParts(int Count, bool HasProperty, bool IsNegated, bool IsMapped);

    /// <summary>One pair of brackets while it is read.</summary>
    private sealed class ClassLevel(PatternParser parser, ClassMode mode, bool isRound, bool isNegated)
    {
        private const int Mapped = 256;

        private CharSetBuilder _literals = new();
        private CharSet _lists = CharSet.Empty;
        private CharSet _properties = CharSet.Empty;
        private int _literalCount;
        private int _propertyCount;
        private bool _hasRange;
        private bool _hasList;
        private int _first;
        private int _last;
        private RangeState _range;
        private OperandState _state;

        // What was reckoned out so far: the nested classes that stand next to each other, what "&"
        // has joined, and what the operators that bind less tightly have.
        private ClassValue? _nested;
        private ClassValue? _tight;
        private ClassValue? _loose;
        private char _operator;
        private char _usedOperator;
        private bool _negatesOperand;
        private bool _isExtended;

        private enum RangeState
        {
            /// <summary>A hyphen is one.</summary>
            None,

            /// <summary>After a hyphen that makes a range.</summary>
            Started,

            /// <summary>After a set: a hyphen can be the last member only.</summary>
            Forbidden,

            /// <summary>After such a hyphen.</summary>
            ForbiddenStarted,

            /// <summary>After a character: a hyphen makes a range.</summary>
            Possible,
        }

        private enum OperandState
        {
            Empty, Operand, Operator,
        }

        public ClassMode Mode { get; } = mode;

        /// <summary>Whether a class stands in this one.</summary>
        public bool HasNested { get; private set; }

        /// <summary>Whether this one or one in it has operators.</summary>
        public bool HasOperators { get; private set; }

        /// <summary>Whether it is a parenthesis that opened the level.</summary>
        public bool IsRound { get; } = isRound;

        public void AddLiteral(int character)
        {
            if (_range == RangeState.ForbiddenStarted)
                throw new PatternException("The range has no start.");
            if (_range != RangeState.Started)
                TakeOperand();
            if (character is '\r' or '\n')
                parser._namesLineEnd = true;

            if (_range == RangeState.Started)
            {
                if (character < _last)
                    throw new PatternException("The range is in the wrong order.");
                if (character > _last)
                {
                    _literals.Add(_last, character);
                    _hasRange = true;
                }

                _range = RangeState.None;
                return;
            }

            AddCharacter(character);
            _range = RangeState.Possible;
        }

        /// <summary>Takes a hyphen for the middle of a range, or for the last member after a set.</summary>
        public bool TryStartRange()
        {
            if (_range == RangeState.Possible)
            {
                _range = RangeState.Started;
                return true;
            }

            if (_range != RangeState.Forbidden)
                return false;
            AddCharacter('-');
            _range = RangeState.ForbiddenStarted;
            return true;
        }

        public void AddSet(CharSet set, bool isProperty)
        {
            if (_range is RangeState.Started or RangeState.ForbiddenStarted)
                throw new PatternException("A set is no end of a range.");
            TakeOperand();
            if (isProperty)
            {
                _properties = _properties.Union(set);
                _propertyCount++;
            }
            else
            {
                _lists = _lists.Union(set);
                _hasList |= !set.IsAll && !set.IsEmpty;
                _literalCount += 2;
                _hasRange = true;
            }

            _range = RangeState.Forbidden;
        }

        public void PrepareNested()
        {
            EndRange();
            if (_state == OperandState.Operand && Mode == ClassMode.Expression)
                throw new PatternException("There is no operator between the sets.");
            EndLeaf();
            _isExtended = true;
        }

        public void AddNested(ClassLevel nested, ClassValue value)
        {
            HasNested = true;
            HasOperators |= nested.HasOperators;
            AddOperand(value);
        }

        private void AddOperand(ClassValue value)
        {
            _nested = _nested?.Join(value, '+') ?? value;
            _state = OperandState.Operand;
        }

        public void AddOperator(char sign)
        {
            EndRange();
            if (_state != OperandState.Operand)
                throw new PatternException("There is nothing in front of the operator.");
            HasOperators = true;
            EndOperand();
            if (sign == '&')
                return;
            EndTight();
            _operator = sign;
        }

        public void AddDoubledOperator(char sign)
        {
            if (_state == OperandState.Operand && _usedOperator != '\0' && _usedOperator != sign)
                throw new PatternException("Different operators need brackets.");
            AddOperator(sign);
            _usedOperator = sign;
        }

        public void AddNegation()
        {
            if (_state == OperandState.Operand)
                throw new PatternException("There is no operator between the sets.");
            _negatesOperand = !_negatesOperand;
            _isExtended = true;
            HasOperators = true;
            _state = OperandState.Operator;
        }

        public ClassValue Close()
        {
            if (_state == OperandState.Operator || (_state == OperandState.Empty && Mode == ClassMode.Expression))
                throw new PatternException("There is nothing behind the operator.");
            EndRange();
            if (!_isExtended)
                return Leaf(isNegated);

            EndOperand();
            EndTight();
            return isNegated ? _loose!.Value.Negate() : _loose!.Value;
        }

        /// <summary>The item for the class as a whole, once it is closed.</summary>
        public PatternNode ToNode(ClassValue value)
        {
            if (_isExtended)
            {
                return new SetNode(
                    value.Set,
                    new SetOrigin(value.Form),
                    value.Wide.Count == 0 ? ClassSize : value.Size + ClassSize + 2)
                {
                    HasNested = HasNested,
                    HasOperators = HasOperators,
                };
            }

            bool isSingle = _propertyCount == 0 && !_hasRange;
            if (isSingle && _literalCount == 1)
            {
                if (!isNegated)
                    return parser.Literal(_first);

                CharacterNode literal = parser.Literal(_first);
                CharSet set = (literal.Variants ?? CharSet.Of(_first)).Negate();
                SetOrigin origin = new(SetForm.NotLetter) { HasManyVariants = literal.HasManyVariants };
                return new SetNode(set, origin, literal.HasManyVariants ? 3 : 1 + UnitsOf(_first));
            }

            if (isSingle && _literalCount == 2 && !isNegated && ArePartners(_first, _last))
            {
                return new CharacterNode
                {
                    Character = _first,
                    IgnoresCase = true,
                    Variants = CharSet.Of(_first, _last),
                    HasManyVariants = false,
                };
            }

            return new SetNode(value.Set, new SetOrigin(value.Form), value.Size);
        }

        private static int UnitsOf(int character) => character > 0xFFFF ? 2 : 1;

        /// <summary>Whether a class of two characters is one letter whose case does not matter.</summary>
        private bool ArePartners(int first, int second)
        {
            CaseRule rule = parser.Rule;
            if (rule == CaseRule.Turkish && (first is 'i' or 'I' or 0x130 or 0x131))
                return false;
            return (UnicodeData.CaseSetOf(first) == 0 ||
                    (rule == CaseRule.Restricted && first < 128 && second < 128)) &&
                first != second && UnicodeData.OtherCaseOf(first) == second;
        }

        private void AddCharacter(int character)
        {
            _literals.Add(character);
            if (_literalCount == 0)
                _first = character;
            _last = character;
            _literalCount++;
        }

        /// <summary>Notes that a member comes; in an expression there has to be an operator before it.</summary>
        private void TakeOperand()
        {
            if (_state == OperandState.Operand && Mode == ClassMode.Expression)
                throw new PatternException("There is no operator between the sets.");
            _state = OperandState.Operand;
        }

        /// <summary>A hyphen that was to make a range and got no end stands for itself.</summary>
        private void EndRange()
        {
            if (_range == RangeState.Started)
                AddCharacter('-');
            _range = RangeState.None;
        }

        private void EndOperand()
        {
            EndLeaf();
            _isExtended = true;
            ClassValue operand = _negatesOperand ? _nested!.Value.Negate() : _nested!.Value;
            _tight = _tight?.Join(operand, '&') ?? operand;
            _nested = null;
            _negatesOperand = false;
            _state = OperandState.Operator;
        }

        /// <summary>Takes the members so far together, if there are any since the last nested class.</summary>
        private void EndLeaf()
        {
            if (_literalCount == 0 && _propertyCount == 0)
                return;
            AddOperand(Leaf(negated: false));
            _literals = new CharSetBuilder();
            _lists = CharSet.Empty;
            _properties = CharSet.Empty;
            _literalCount = 0;
            _propertyCount = 0;
            _hasRange = false;
            _hasList = false;
        }

        private void EndTight()
        {
            _loose = _loose?.Join(_tight!.Value, _operator) ?? _tight;
            _tight = null;
        }

        /// <summary>The members that are no classes themselves.</summary>
        private ClassValue Leaf(bool negated)
        {
            CharSet literals = _literals.ToSet();
            if (parser.Has(PatternOptions.IgnoreCase))
                literals = CharacterClasses.IgnoreCase(literals, parser.Rule);

            CharSet ranges = literals.Union(_lists);
            CharSet set = ranges.Union(_properties);
            if (negated)
                set = set.Negate();

            int count = 0;
            int units = 0;
            bool holdsAllWide = false;
            for (int i = 0; i < ranges.RangeCount; i++)
            {
                (int first, int last) = ranges.Range(i);
                if (last < Mapped)
                    continue;
                holdsAllWide = first <= Mapped && last == UnicodeData.CodePoints - 1;
                count++;
                units += 1 + UnitsOf(last) + (Math.Max(first, Mapped) < last ? UnitsOf(first) : 0);
            }

            if (holdsAllWide || (count == 0 && _propertyCount == 0))
            {
                return new ClassValue(
                    set, set.IsAll ? 1 : ClassSize, new WideParts(0, false, false, !set.IsAll && !set.IsEmpty));
            }

            bool isMapped = _hasList || (ranges.RangeCount > 0 && ranges.Range(0).First < Mapped);
            int size = 3 + (isMapped ? ClassSize - 1 : 0) + 3 * _propertyCount +
                (count >= 6 ? 2 + 2 * count : units + 1);
            return new ClassValue(set, size, new WideParts(1, _propertyCount > 0, negated, isMapped));
        }
    }
}
