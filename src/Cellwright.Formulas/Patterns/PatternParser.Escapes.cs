namespace Cellwright.Formulas.Patterns;

internal sealed partial class PatternParser
{
    /// <summary>What an escape came to: a character, a group by number, or the letter of something else.</summary>
    private readonly record struct Escape(char Letter, int Value = 0)
    {
        public const char Character = '\0';
        public const char Group = '1';
    }

    private void ReadEscape()
    {
        Escape escape = NextEscape(inClass: false);
        switch (escape.Letter)
        {
            case Escape.Character:
                AddLiteral(escape.Value);
                break;
            case Escape.Group:
                AddRepeatable(Reference(new GroupReference(escape.Value, null)));
                break;
            case 'A':
                Add(new PlaceNode(PlaceKind.TextStart));
                break;
            case 'G':
                Add(new PlaceNode(PlaceKind.SearchStart));
                break;
            case 'K':
                Add(new PlaceNode(PlaceKind.ResetStart));
                break;
            case 'Z':
                Add(new PlaceNode(PlaceKind.TextEndOrLineEnd));
                break;
            case 'z':
                Add(new PlaceNode(PlaceKind.TextEnd));
                break;
            case 'b':
                Add(new PlaceNode(PlaceKind.WordEdge, Has(PatternOptions.AsciiWord)));
                break;
            case 'B':
                Add(new PlaceNode(PlaceKind.NotWordEdge, Has(PatternOptions.AsciiWord)));
                break;
            case 'N':
                AddRepeatable(NotLineEnd());
                break;
            case 'R':
                AddRepeatable(new SpecialNode(SpecialKind.LineEnd));
                break;
            case 'X':
                AddRepeatable(new SpecialNode(SpecialKind.Cluster));
                break;
            case 'g':
            case 'k':
                ReadNamedEscape(escape.Letter);
                break;
            case 'C':
                throw new PatternException(@"\C is switched off.");
            default:
                (CharSet set, SetOrigin origin) = SetOf(escape.Letter);
                AddRepeatable(new SetNode(
                    set, origin, origin.IsProperty ? 3 : origin.Form == SetForm.Class ? ClassSize : 1));
                break;
        }
    }

    /// <summary>The set of <c>\d</c> and its like.</summary>
    private (CharSet Set, SetOrigin Origin) SetOf(char letter)
    {
        bool isNegated = char.IsAsciiLetterUpper(letter);
        switch (char.ToLowerInvariant(letter))
        {
            case 'h':
                return Of(CharacterClasses.HorizontalSpace, SetForm.Horizontal, SetForm.NotHorizontal);
            case 'v':
                return Of(CharacterClasses.VerticalSpace, SetForm.Vertical, SetForm.NotVertical);
            case 'd' when Has(PatternOptions.AsciiDigit):
                return Of(CharacterClasses.AsciiDigit, SetForm.Digit, SetForm.NotDigit);
            case 's' when Has(PatternOptions.AsciiSpace):
                return Of(CharacterClasses.AsciiSpace, SetForm.Space, SetForm.NotSpace);
            case 'w' when Has(PatternOptions.AsciiWord):
                return Of(CharacterClasses.AsciiWord, SetForm.Word, SetForm.NotWord);
            case 'd':
                return OfProperty(PropertyKind.Type, (int)CharacterType.Nd, isNegated);
            case 's':
                return OfProperty(PropertyKind.Space, 0, isNegated);
            case 'w':
                return OfProperty(PropertyKind.Word, 0, isNegated);
            default:
                (PropertyKind kind, int value, bool isNot) = ReadProperty();
                return OfProperty(kind, value, isNegated != isNot);
        }

        (CharSet, SetOrigin) Of(CharSet set, SetForm form, SetForm notForm) =>
            isNegated ? (set.Negate(), new SetOrigin(notForm)) : (set, new SetOrigin(form));

        static (CharSet, SetOrigin) OfProperty(PropertyKind kind, int value, bool isNegated)
        {
            // PCRE2 has other ways to say "any character" and "none".
            if (kind == PropertyKind.Any)
            {
                return isNegated
                    ? (CharSet.Empty, new SetOrigin(SetForm.Class))
                    : (CharSet.All, new SetOrigin(SetForm.Any));
            }

            CharSet set = CharacterClasses.Property(kind, value);
            return isNegated
                ? (set.Negate(), new SetOrigin(SetForm.NotProperty, kind, value))
                : (set, new SetOrigin(SetForm.Property, kind, value));
        }
    }

    private ReferenceNode Reference(GroupReference group) => new(group, Has(PatternOptions.IgnoreCase), Rule);

    /// <summary>Reads what follows a <c>\g</c> or a <c>\k</c> that is not a number in braces.</summary>
    private void ReadNamedEscape(char letter)
    {
        char end = _text.Is('{') ? '}' : _text.Is('<') ? '>' : _text.Is('\'') ? '\'' : '\0';
        if (end == '\0')
            throw new PatternException("The name of a group is missing.");
        _text.Position++;

        if (letter == 'g' && end != '}' && _text.TryReadNumber(out int number, PatternText.MaxGroup, _groupCount))
        {
            if (!_text.Take(end))
                throw new PatternException("The number of the group has no end.");
            AddRepeatable(new CallNode(new GroupReference(number, null)));
            return;
        }

        GroupReference group = new(0, ReadName(end));
        AddRepeatable(letter == 'k' || end == '}' ? Reference(group) : new CallNode(group));
    }

    /// <summary>Reads what follows a backslash.</summary>
    private Escape NextEscape(bool inClass)
    {
        if (_text.AtEnd)
            throw new PatternException("There is nothing after the backslash.");

        int character = _text.Next();
        switch (character)
        {
            case 'a':
                return new Escape(Escape.Character, 7);
            case 'e':
                return new Escape(Escape.Character, 27);
            case 'f':
                return new Escape(Escape.Character, 12);
            case 'n':
                return new Escape(Escape.Character, 10);
            case 'r':
                return new Escape(Escape.Character, 13);
            case 't':
                return new Escape(Escape.Character, 9);
            case 'c':
                return new Escape(Escape.Character, _text.ReadControl());
            case 'o':
                return new Escape(Escape.Character, _text.ReadOctal());
            case 'x':
                return new Escape(Escape.Character, _text.ReadHex());
            case '0':
                return new Escape(Escape.Character, _text.ReadShortOctal(0));
            case 'g':
                return inClass ? new Escape(Escape.Character, 'g') : ReadGroupEscape();
            case 'N':
                return ReadNotLineEnd(inClass);
            case 'A' or 'B' or 'C' or 'D' or 'E' or 'G' or 'H' or 'K' or 'P' or 'Q' or 'R' or 'S' or 'V' or 'W'
                or 'X' or 'Z' or 'b' or 'd' or 'h' or 'k' or 'p' or 's' or 'v' or 'w' or 'z':
                return new Escape((char)character);
            case >= '1' and <= '9':
                return ReadNumberEscape((char)character, inClass);
            default:
                if (character < 0x80 && char.IsAsciiLetter((char)character))
                    throw new PatternException("There is no such escape.");
                return new Escape(Escape.Character, character);
        }
    }

    /// <summary>A digit after a backslash: three octal digits make a character, all else the number of a group.</summary>
    private Escape ReadNumberEscape(char digit, bool inClass)
    {
        bool isOctal = digit <= '7' && _text.Left >= 2 &&
            _text.Text[_text.Position] is >= '0' and <= '7' && _text.Text[_text.Position + 1] is >= '0' and <= '7';
        if (inClass || isOctal)
        {
            return new Escape(
                Escape.Character, digit >= '8' ? digit : _text.ReadShortOctal(digit - '0'));
        }

        _text.Position--;
        _text.TryReadNumber(out int number, PatternText.MaxGroup);
        return new Escape(Escape.Group, number);
    }

    private Escape ReadGroupEscape()
    {
        if (_text.AtEnd)
            throw new PatternException("The group is missing.");
        if (_text.Is('<') || _text.Is('\''))
            return new Escape('g');

        int start = _text.Position;
        bool isBraced = _text.Take('{');
        if (isBraced)
            _text.SkipBlanks();
        if (!_text.TryReadNumber(out int number, PatternText.MaxGroup, _groupCount))
        {
            if (!isBraced)
                throw new PatternException("The number of the group is missing.");

            // The name of a group: \g{name} is \k{name}.
            _text.Position = start;
            return new Escape('k');
        }

        if (isBraced)
        {
            _text.SkipBlanks();
            if (!_text.Take('}'))
                throw new PatternException("The number of the group has no end.");
        }

        return number > 0
            ? new Escape(Escape.Group, number)
            : throw new PatternException("There is no such group.");
    }

    /// <summary><c>\N</c>, or the character of <c>\N{U+…}</c>.</summary>
    private Escape ReadNotLineEnd(bool inClass)
    {
        if (!_text.Is('{'))
            return new Escape('N');

        int start = _text.Position++;
        _text.SkipBlanks();
        if (_text.Is("U+"))
        {
            _text.Position += 2;
            return new Escape(Escape.Character, _text.ReadBraced(16));
        }

        _text.Position = start + 1;
        if (inClass || !TryReadCounts(out _, out _))
            throw new PatternException("Characters have no names here.");
        _text.Position = start;
        return new Escape('N');
    }

    /// <summary>Reads what follows <c>\p</c>.</summary>
    private (PropertyKind Kind, int Value, bool IsNegated) ReadProperty()
    {
        if (_text.AtEnd)
            throw new PatternException("The property is missing.");

        char first = _text.Text[_text.Position++];
        if (first != '{')
        {
            if (!char.IsAsciiLetter(first))
                throw new PatternException("There is no such property.");
            return FindProperty(char.ToLowerInvariant(first).ToString(), null, isNegated: false);
        }

        const int maxLength = 49;
        Span<char> name = stackalloc char[maxLength];
        int length = 0;
        int separator = -1;
        bool isNegated = false;
        while (true)
        {
            if (_text.AtEnd)
                throw new PatternException("The property has no end.");
            char next = _text.Text[_text.Position++];
            if (next is '_' or '-' or ' ' or (>= '\t' and <= '\r'))
                continue;
            if (length == 0 && !isNegated && next == '^')
            {
                isNegated = true;
                continue;
            }

            if (next == '}')
                break;
            if (next is < '&' or > 'z' || length == maxLength)
                throw new PatternException("There is no such property.");
            if (separator < 0 && (next is ':' or '='))
                separator = length;
            name[length++] = char.ToLowerInvariant(next);
        }

        return separator < 0
            ? FindProperty(name[..length].ToString(), null, isNegated)
            : FindProperty(name[(separator + 1)..length].ToString(), name[..separator].ToString(), isNegated);
    }

    private (PropertyKind Kind, int Value, bool IsNegated) FindProperty(string value, string? name, bool isNegated)
    {
        bool isScript = name is "script" or "sc";
        bool isShared = name is "scriptextensions" or "scx";
        if (name is "bidiclass" or "bc")
            value = "bidi" + value;
        else if (name is not null && !isScript && !isShared)
            throw new PatternException("There is no such property.");

        if (!UnicodeData.TryFindName(value, out PropertyKind kind, out int number))
            throw new PatternException("There is no such property.");
        if (isScript || isShared)
        {
            if (kind is not (PropertyKind.Script or PropertyKind.ScriptExtension))
                throw new PatternException("There is no such script.");
            if (isScript)
                kind = PropertyKind.Script;
        }

        // Without case, a letter in one case is any that has a case.
        if (Has(PatternOptions.IgnoreCase) && kind == PropertyKind.Type &&
            ((CharacterType)number is CharacterType.Lu or CharacterType.Ll or CharacterType.Lt))
        {
            (kind, number) = (PropertyKind.CasedLetter, 0);
        }

        return (kind, number, isNegated);
    }

    /// <summary>Reads the name of a group up to what ends it, and that too.</summary>
    private string ReadName(char end)
    {
        if (end == '}')
            _text.SkipBlanks();
        int start = _text.Position;
        while (!_text.AtEnd)
        {
            int character = PatternText.PeekAt(_text.Text, _text.Position);
            CharacterType type = UnicodeData.TypeOf(character);
            if (type == CharacterType.Nd && _text.Position == start)
                throw new PatternException("The name of a group cannot begin with a digit.");
            if (type is not (CharacterType.Nd or (>= CharacterType.Ll and <= CharacterType.Lu)) && character != '_')
                break;
            _text.Next();
        }

        string name = _text.Text[start.._text.Position];
        if (name.Length is 0 or > MaxNameLength)
            throw new PatternException("The name of the group is missing or too long.");
        if (end == '}')
            _text.SkipBlanks();
        if (!_text.Take(end))
            throw new PatternException("The name of the group has no end.");
        return name;
    }

    /// <summary>Reads the name of a verb or of an assertion.</summary>
    private string ReadVerbName()
    {
        int start = _text.Position;
        while (!_text.AtEnd && (char.IsAsciiLetterOrDigit(_text.Text[_text.Position]) || _text.Is('_')))
            _text.Position++;
        return _text.Text[start.._text.Position];
    }
}
