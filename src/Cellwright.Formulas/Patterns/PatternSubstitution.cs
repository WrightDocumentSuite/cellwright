using System.Text;

namespace Cellwright.Formulas.Patterns;

/// <summary>Writes what stands for a match, in the extended syntax that PCRE2 has for replacements.</summary>
/// <param name="replacement">The replacement as it was written.</param>
/// <param name="program">The pattern whose groups it speaks of.</param>
/// <param name="maxLength">How long the result may be.</param>
internal sealed class PatternSubstitution(string replacement, PatternProgram program, int maxLength)
{
    private const int MaxDepth = 10;
    private const int MaxNameLength = 128;

    private readonly bool _isPlain = replacement.AsSpan().IndexOfAny('$', '\\') < 0;
    private readonly bool _hasHalfPair = PatternParser.HasHalfPair(replacement);
    private readonly Stack<PatternText> _outer = new();
    private readonly StringBuilder _result = new();

    /// <summary>What becomes of the next character, and of those after it.</summary>
    private (Letters Next, Letters Others) _letters;

    private enum Letters
    {
        AsTheyAre,
        Lower,
        Upper,
    }

    private enum Escape
    {
        Character,
        Group,

        /// <summary><c>\g</c> with a name, which has yet to be read.</summary>
        NamedGroup,
        Quote,
        End,
    }

    public StringBuilder Result => _result;

    /// <summary>Whether the result has more than it may, and was cut short.</summary>
    public bool IsTooLong { get; private set; }

    /// <summary>Adds text that no match has touched.</summary>
    public void Keep(ReadOnlySpan<char> text)
    {
        if (text.Length > maxLength - _result.Length)
            IsTooLong = true;
        else
            _result.Append(text);
    }

    /// <summary>Adds what stands for a match.</summary>
    /// <exception cref="PatternException">The replacement has a mistake.</exception>
    public void Replace(string subject, PatternMatcher match)
    {
        if (_hasHalfPair)
            throw new PatternException("Half of a pair is no character.");
        if (_isPlain)
        {
            Keep(replacement);
            return;
        }

        _outer.Clear();
        _letters = default;
        bool isQuoted = false;
        PatternText text = new(replacement);
        while (true)
        {
            if (text.AtEnd)
            {
                if (!_outer.TryPop(out PatternText? outer))
                    return;
                text = outer;
            }
            else if (isQuoted)
            {
                if (text.Is(@"\E"))
                {
                    text.Position += 2;
                    isQuoted = false;
                }
                else
                {
                    AddNext(text);
                }
            }
            else if (text.Take('$'))
            {
                text = ReplaceDollar(text, subject, match);
            }
            else if (text.Is('\\'))
            {
                if (!TrySetLetters(text))
                    isQuoted = ReplaceEscape(text, subject, match);
            }
            else
            {
                AddNext(text);
            }
        }
    }

    /// <summary>Goes past what follows a dollar sign; returns the text to go on with.</summary>
    private PatternText ReplaceDollar(PatternText text, string subject, PatternMatcher match)
    {
        if (text.AtEnd)
            throw Mistake();

        switch (text.Text[text.Position])
        {
            case '$':
                AddNext(text);
                return text;
            case '&':
                text.Position++;
                AddGroup(0, subject, match);
                return text;
            case '`':
                text.Position++;
                Add(subject.AsSpan(0, match.Start));
                return text;
            case '\'':
                text.Position++;
                Add(subject.AsSpan(match.End));
                return text;
            case '_':
                text.Position++;
                Add(subject);
                return text;
            case '<':
                text.Position++;
                int named = FindGroup(ReadName(text), match);
                if (!text.Take('>'))
                    throw Mistake();
                AddGroup(named, subject, match);
                return text;
        }

        bool isBraced = text.Take('{');
        if (text.Take('*'))
        {
            string mark = ReadName(text);
            if ((isBraced && !text.Take('}')) || mark != "MARK")
                throw Mistake();
            Add(match.Mark);
            return text;
        }

        int group = -1;
        string name = "";
        if (text.IsDigit)
            group = ReadGroup(text);
        else
            name = ReadName(text);

        if (!isBraced)
        {
            AddGroup(group < 0 ? FindGroup(name, match) : group, subject, match);
            return text;
        }

        char form = '\0';
        string first = "";
        string second = "";
        if (text.Is(':') && text.Left > 2)
        {
            form = text.Text[text.Position + 1];
            if (form is not ('+' or '-'))
                throw Mistake();
            text.Position += 2;
            first = ReadInner(text, isLast: form == '-');
            if (form == '+' && text.Take(':'))
                second = ReadInner(text, isLast: true);
        }

        if (!text.Take('}'))
            throw Mistake();
        if (group < 0)
            group = FindGroup(name, match);
        bool isSet = IsSet(group, match);
        if (form == '\0' || (form == '-' && isSet))
        {
            AddGroup(group, subject, match);
            return text;
        }

        // What stands there is a replacement again.
        if (_outer.Count == MaxDepth)
            throw new PatternException("The replacement is nested too deeply.");
        _outer.Push(text);
        return new PatternText(isSet || form == '-' ? first : second);
    }

    /// <summary>Goes past an escape; returns whether what follows is to be taken literally.</summary>
    private bool ReplaceEscape(PatternText text, string subject, PatternMatcher match)
    {
        text.Position++;
        (Escape kind, int value) = ReadEscape(text);
        switch (kind)
        {
            case Escape.Quote:
                return true;
            case Escape.End:
                _letters = default;
                break;
            case Escape.Group:
                AddGroup(value, subject, match);
                break;
            case Escape.NamedGroup:
                if (!text.Take('<'))
                    throw Mistake();
                int group = FindGroup(ReadName(text), match);
                if (!text.Take('>'))
                    throw Mistake();
                AddGroup(group, subject, match);
                break;
            default:
                Span<char> units = stackalloc char[2];
                Add(units[..new Rune(value).EncodeToUtf16(units)]);
                break;
        }

        return false;
    }

    /// <summary>Goes past an escape that is about upper and lower case.</summary>
    private bool TrySetLetters(PatternText text)
    {
        if (text.Left < 2)
            return false;

        switch (text.Text[text.Position + 1])
        {
            case 'L':
                _letters = (Letters.Lower, Letters.Lower);
                break;
            case 'U':
                _letters = (Letters.Upper, Letters.Upper);
                break;
            case 'l':
                _letters = (Letters.Lower, IsFollowedBy('U') ? Letters.Upper : Letters.AsTheyAre);
                break;
            case 'u':
                _letters = (Letters.Upper, IsFollowedBy('L') ? Letters.Lower : Letters.AsTheyAre);
                break;
            default:
                return false;
        }

        text.Position += 2;
        return true;

        // Only if something is left behind the two; if not, the second one is as good as alone.
        bool IsFollowedBy(char other)
        {
            if (text.Left <= 4 || !text.IsAhead(2, '\\') || !text.IsAhead(3, other))
                return false;
            text.Position += 2;
            return true;
        }
    }

    /// <summary>Reads an escape from behind the backslash on.</summary>
    private static (Escape Kind, int Value) ReadEscape(PatternText text)
    {
        if (text.AtEnd)
            throw Mistake();

        int character = text.Next();
        switch (character)
        {
            case 'a':
                return (Escape.Character, '\a');
            case 'b':
                return (Escape.Character, '\b');
            case 'c':
                return (Escape.Character, text.ReadControl());
            case 'e':
                return (Escape.Character, '\e');
            case 'f':
                return (Escape.Character, '\f');
            case 'n':
                return (Escape.Character, '\n');
            case 'o':
                return (Escape.Character, text.ReadOctal());
            case 'r':
                return (Escape.Character, '\r');
            case 't':
                return (Escape.Character, '\t');
            case 'v':
                return (Escape.Character, '\v');
            case 'x':
                return (Escape.Character, text.ReadHex());
            case 'E':
                return (Escape.End, 0);
            case 'N':
                if (!text.Take('{'))
                    throw Mistake();
                text.SkipBlanks();
                if (!text.Is("U+"))
                    throw Mistake();
                text.Position += 2;
                return (Escape.Character, text.ReadBraced(16));
            case 'Q':
                return (Escape.Quote, 0);
            case 'g':
            {
                if (!text.Is('<'))
                    throw Mistake();
                if (!text.IsDigitAhead(1))
                    return (Escape.NamedGroup, 0);
                text.Position++;
                text.TryReadNumber(out int number, PatternText.MaxGroup);
                return text.Take('>') ? (Escape.Group, number) : throw Mistake();
            }

            case '0':
                return (Escape.Character, text.ReadShortOctal(0));
            case >= '1' and <= '9':
            {
                if (character <= '7' && IsOctalAhead(0) && IsOctalAhead(1))
                    return (Escape.Character, text.ReadShortOctal(character - '0'));
                text.Position--;
                text.TryReadNumber(out int number, PatternText.MaxGroup);
                return (Escape.Group, number);
            }

            default:
                return character <= 'z' && char.IsAsciiLetter((char)character)
                    ? throw Mistake()
                    : (Escape.Character, character);
        }

        bool IsOctalAhead(int distance) => text.IsDigitAhead(distance) && text.Text[text.Position + distance] <= '7';
    }

    /// <summary>Goes to the end of a text that is given for a group that is set, or is not.</summary>
    /// <param name="text">What to read it from.</param>
    /// <param name="isLast">Whether a colon does not end it.</param>
    private static string ReadInner(PatternText text, bool isLast)
    {
        int start = text.Position;
        int depth = 0;
        bool isQuoted = false;
        while (!text.AtEnd)
        {
            if (isQuoted)
            {
                if (text.Is(@"\E"))
                {
                    isQuoted = false;
                    text.Position++;
                }

                text.Position++;
                continue;
            }

            switch (text.Text[text.Position])
            {
                case '}':
                    if (depth == 0)
                        return text.Text[start..text.Position];
                    depth--;
                    break;
                case ':' when !isLast && depth == 0:
                    return text.Text[start..text.Position];
                case '$' when text.IsAhead(1, '{'):
                    depth++;
                    text.Position++;
                    break;
                case '\\' when text.Left > 1 && text.Text[text.Position + 1] is 'L' or 'l' or 'U' or 'u':
                    text.Position++;
                    break;
                case '\\':
                    text.Position++;
                    isQuoted = ReadEscape(text).Kind == Escape.Quote;
                    continue;
            }

            text.Position++;
        }

        throw Mistake();
    }

    private int ReadGroup(PatternText text)
    {
        int group = 0;
        while (text.IsDigit)
        {
            group = group * 10 + (text.Text[text.Position++] - '0');
            if (group > program.GroupCount)
                throw new PatternException("There is no such group.");
        }

        return group;
    }

    private static string ReadName(PatternText text)
    {
        int start = text.Position;
        while (!text.AtEnd)
        {
            int character = PatternText.PeekAt(text.Text, text.Position);
            if (UnicodeData.TypeOf(character) is not (CharacterType.Nd or (>= CharacterType.Ll and <= CharacterType.Lu)) &&
                character != '_')
            {
                break;
            }

            text.Next();
        }

        return text.Position - start is > 0 and <= MaxNameLength ? text.Text[start..text.Position] : throw Mistake();
    }

    /// <summary>The first group of a name that is set, or the first one if none is.</summary>
    private int FindGroup(string name, PatternMatcher match)
    {
        int group = -1;
        foreach (GroupName known in program.Names)
        {
            if (!string.Equals(known.Name, name, StringComparison.Ordinal))
                continue;
            if (IsSet(known.Number, match))
                return known.Number;
            if (group < 0)
                group = known.Number;
        }

        return group >= 0 ? group : throw new PatternException("There is no such group.");
    }

    private bool IsSet(int group, PatternMatcher match) =>
        group > program.GroupCount
            ? throw new PatternException("There is no such group.")
            : group == 0 || match.TryGetGroup(group, out _, out _);

    private void AddGroup(int group, string subject, PatternMatcher match)
    {
        if (group == 0)
            Add(subject.AsSpan(match.Start, match.End - match.Start));
        else if (IsSet(group, match) && match.TryGetGroup(group, out int start, out int end))
            Add(subject.AsSpan(start, end - start));
    }

    private void AddNext(PatternText text)
    {
        int start = text.Position;
        text.Next();
        Add(text.Text.AsSpan(start, text.Position - start));
    }

    private void Add(ReadOnlySpan<char> text)
    {
        Span<char> units = stackalloc char[2];
        while (_letters != default && !text.IsEmpty)
        {
            Rune.DecodeFromUtf16(text, out Rune rune, out int length);
            Keep(units[..new Rune(Change(rune.Value, _letters.Next)).EncodeToUtf16(units)]);
            _letters.Next = _letters.Others;
            text = text[length..];
        }

        Keep(text);
    }

    private static int Change(int character, Letters letters)
    {
        if (letters == Letters.AsTheyAre)
            return character;
        if (character < 128)
        {
            return letters == Letters.Upper
                ? char.ToUpperInvariant((char)character)
                : char.ToLowerInvariant((char)character);
        }

        // A letter has one other case at most, and changes to it unless it has the right one.
        CharacterType type = UnicodeData.TypeOf(character);
        return type is >= CharacterType.Ll and <= CharacterType.Lu &&
            type != (letters == Letters.Upper ? CharacterType.Lu : CharacterType.Ll)
                ? UnicodeData.OtherCaseOf(character)
                : character;
    }

    private static PatternException Mistake() => new("The replacement has a mistake.");
}
