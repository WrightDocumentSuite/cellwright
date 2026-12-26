namespace Cellwright.Formulas.Patterns;

internal sealed partial class PatternParser
{
    /// <summary>Reads what follows an opening parenthesis; comments and callouts never get here.</summary>
    private void ReadGroup(bool isCondition)
    {
        if (_text.AtEnd)
            throw Unclosed();

        if (_text.Take('?'))
        {
            ReadQuestion(isCondition);
        }
        else if (_text.Is('*'))
        {
            // With nothing after it the star is one that has nothing to repeat.
            if (_text.Left == 1 || _text.IsAhead(1, ')'))
                return;
            _text.Position++;
            if (char.IsAsciiLetterLower(_text.Text[_text.Position]))
                ReadNamedAssertion(isCondition);
            else
                ReadVerb();
        }
        else if (Has(PatternOptions.NoCapture))
        {
            Open(new GroupNode(GroupKind.Plain));
        }
        else
        {
            Open(new GroupNode(GroupKind.Capture, NextGroup()));
        }
    }

    private static PatternException Unclosed() => new("A closing parenthesis is missing.");

    private int NextGroup() => _groupCount < PatternText.MaxGroup
        ? ++_groupCount
        : throw new PatternException("There are too many groups.");

    private void Open(GroupNode group)
    {
        group.Parent = _level.Group;
        Items.Add(group);
        Enter(new Level(group, _options));
    }

    private void Enter(Level level)
    {
        _levels.Push(level);
        _level = level;
    }

    private void CloseGroup()
    {
        if (_levels.Count == 1)
            throw new PatternException("There is no group to close.");

        Level level = _levels.Pop();
        _level = _levels.Peek();
        _options = level.Options;
        if (level.ResetsCount)
            _groupCount = Math.Max(_groupCount, level.MaxCount);
        _isRepeatable = !level.Group.IsCondition;
    }

    /// <summary>Reads what follows <c>(?</c>.</summary>
    private void ReadQuestion(bool isCondition)
    {
        if (_text.AtEnd)
            throw Unclosed();

        switch (_text.Text[_text.Position])
        {
            case 'P':
                _text.Position++;
                if (_text.AtEnd)
                    throw Unclosed();
                if (_text.Take('<'))
                    OpenNamed('>');
                else if (_text.Take('>'))
                    AddRepeatable(new CallNode(new GroupReference(0, ReadName(')'))));
                else if (_text.Take('='))
                    AddRepeatable(Reference(new GroupReference(0, ReadName(')'))));
                else
                    throw new PatternException("There is no such group.");
                break;

            case 'R':
                _text.Position++;
                if (!_text.Take(')'))
                    throw new PatternException("(?R must be closed at once.");
                AddRepeatable(new CallNode(default));
                break;

            case '+' when !_text.IsDigitAhead(1):
                throw new PatternException("The number of the group is missing.");

            case '-' when !_text.IsDigitAhead(1):
                ReadOptions();
                break;

            case '+' or '-' or (>= '0' and <= '9'):
                _text.TryReadNumber(out int number, PatternText.MaxGroup, _groupCount);
                if (!_text.Take(')'))
                    throw Unclosed();
                AddRepeatable(new CallNode(new GroupReference(number, null)));
                break;

            case '&':
                _text.Position++;
                AddRepeatable(new CallNode(new GroupReference(0, ReadName(')'))));
                break;

            case 'C':
                throw new PatternException("Callouts are switched off.");

            case '(':
                _text.Position++;
                ReadCondition();
                break;

            case '>':
                _text.Position++;
                Open(new GroupNode(GroupKind.Atomic));
                break;

            case '=':
                _text.Position++;
                Open(new GroupNode(GroupKind.LookAhead) { IsCondition = isCondition });
                break;

            case '*':
                _text.Position++;
                Open(new GroupNode(GroupKind.LookAheadOpen) { IsCondition = isCondition });
                break;

            case '!':
                _text.Position++;
                Open(new GroupNode(GroupKind.LookAheadNot) { IsCondition = isCondition });
                break;

            case '<':
                _text.Position++;
                if (_text.Take('='))
                    Open(new GroupNode(GroupKind.LookBehind) { IsCondition = isCondition });
                else if (_text.Take('!'))
                    Open(new GroupNode(GroupKind.LookBehindNot) { IsCondition = isCondition });
                else if (_text.Take('*'))
                    Open(new GroupNode(GroupKind.LookBehindOpen) { IsCondition = isCondition });
                else
                    OpenNamed('>');
                break;

            case '\'':
                _text.Position++;
                OpenNamed('\'');
                break;

            case '[':
                ReadSetExpression();
                break;

            case '|':
                _text.Position++;
                _sharesNumbers = true;
                GroupNode group = new(GroupKind.Plain) { Parent = _level.Group };
                Items.Add(group);
                Enter(new Level(group, _options)
                {
                    ResetsCount = true,
                    StartCount = _groupCount,
                    MaxCount = _groupCount,
                });
                break;

            default:
                ReadOptions();
                break;
        }
    }

    private void OpenNamed(char end)
    {
        string name = ReadName(end);
        int number = NextGroup();
        Open(new GroupNode(GroupKind.Capture, number));
        if (_names.Count >= MaxNames)
            throw new PatternException("There are too many names.");

        bool isShared = false;
        foreach (GroupName other in _names)
        {
            if (string.Equals(other.Name, name, StringComparison.Ordinal))
            {
                if (other.Number == number)
                    return;
                if (!Has(PatternOptions.SharedNames))
                    throw new PatternException("Two groups have the same name.");
                isShared = other.Shared = true;
            }
            else if (other.Number == number)
            {
                throw new PatternException("One group has two names.");
            }
        }

        _names.Add(new GroupName(name, number) { Shared = isShared });
    }

    /// <summary>Reads <c>(?i)</c>, which holds up to the end of the group around it, and <c>(?i:…)</c>.</summary>
    private void ReadOptions()
    {
        PatternOptions before = _options;
        PatternOptions set = 0;
        PatternOptions unset = 0;
        bool turnsOff = false;
        bool canTurnOff = true;
        if (_text.Take('^'))
        {
            _options &= ~(PatternOptions.IgnoreCase | PatternOptions.Multiline | PatternOptions.NoCapture |
                PatternOptions.DotAll | PatternOptions.Extended | PatternOptions.ExtendedMore |
                PatternOptions.Restricted);
            canTurnOff = false;
        }

        while (!_text.AtEnd && !_text.Is(')') && !_text.Is(':'))
        {
            char letter = _text.Text[_text.Position++];
            if (letter == '-')
            {
                if (!canTurnOff)
                    throw new PatternException("There is a hyphen too many.");
                turnsOff = true;
                canTurnOff = false;
                continue;
            }

            PatternOptions option = letter switch
            {
                'a' => ReadAsciiOption(),
                'J' => PatternOptions.SharedNames,
                'i' => PatternOptions.IgnoreCase,
                'm' => PatternOptions.Multiline,
                'n' => PatternOptions.NoCapture,
                'r' => PatternOptions.Restricted,
                's' => PatternOptions.DotAll,
                'U' => PatternOptions.Ungreedy,
                'x' => _text.Take('x')
                    ? PatternOptions.Extended | PatternOptions.ExtendedMore
                    : PatternOptions.Extended,
                _ => throw new PatternException("There is no such option."),
            };
            if (turnsOff)
                unset |= option;
            else
                set |= option;
        }

        if ((set & (PatternOptions.Extended | PatternOptions.ExtendedMore)) == PatternOptions.Extended ||
            (unset & PatternOptions.Extended) != 0)
        {
            unset |= PatternOptions.ExtendedMore;
        }

        if (_text.AtEnd)
            throw Unclosed();

        PatternOptions after = (_options | set) & ~unset;
        if (_text.Text[_text.Position++] == ':')
        {
            _options = before;
            Open(new GroupNode(GroupKind.Plain));
        }

        _options = after;
    }

    private PatternOptions ReadAsciiOption() =>
        _text.Take('D') ? PatternOptions.AsciiDigit
        : _text.Take('P') ? PatternOptions.AsciiPosix | PatternOptions.AsciiPosixDigit
        : _text.Take('S') ? PatternOptions.AsciiSpace
        : _text.Take('T') ? PatternOptions.AsciiPosixDigit
        : _text.Take('W') ? PatternOptions.AsciiWord
        : PatternOptions.AsciiDigit | PatternOptions.AsciiSpace | PatternOptions.AsciiWord |
          PatternOptions.AsciiPosix | PatternOptions.AsciiPosixDigit;

    /// <summary>Reads what follows <c>(?(</c>.</summary>
    private void ReadCondition()
    {
        if (_text.AtEnd)
            throw Unclosed();

        if (_text.Is('?') || _text.Is('*'))
        {
            _text.Position--;
            Open(new GroupNode(GroupKind.Conditional) { Condition = new ConditionNode(ConditionKind.Assertion) });
            _needsAssertion = true;
            return;
        }

        ConditionNode condition;
        if (_text.TryReadNumber(out int number, PatternText.MaxGroup, _groupCount))
        {
            if (number == 0)
                throw new PatternException("There is no such group.");
            condition = new ConditionNode(ConditionKind.Group, new GroupReference(number, null));
        }
        else if (_text.Left >= 10 && _text.Is("VERSION") && !_text.IsAhead(7, ')'))
        {
            condition = ReadVersion();
        }
        else if (_text.Is("R&"))
        {
            _text.Position += 2;
            condition = new ConditionNode(ConditionKind.Call, new GroupReference(0, ReadName(')')));
            _text.Position--;
        }
        else if (_text.Is('<') || _text.Is('\''))
        {
            char end = _text.Take('<') ? '>' : '\'';
            if (end == '\'')
                _text.Position++;
            condition = new ConditionNode(ConditionKind.Group, new GroupReference(0, ReadName(end)));
        }
        else
        {
            string name = ReadName(')');
            _text.Position--;
            condition = name == "DEFINE"
                ? new ConditionNode(ConditionKind.Define)
                : new ConditionNode(
                    name[0] == 'R' && !name.AsSpan(1).ContainsAnyExceptInRange('0', '9')
                        ? ConditionKind.CallOrGroup
                        : ConditionKind.Group,
                    new GroupReference(0, name));
        }

        if (!_text.Take(')'))
            throw new PatternException("The condition has no end.");
        Open(new GroupNode(GroupKind.Conditional) { Condition = condition });
    }

    private ConditionNode ReadVersion()
    {
        _text.Position += 7;
        bool orLater = _text.Take('>');
        if (!_text.Take('=') || !_text.TryReadNumber(out int major, 1000))
            throw new PatternException("The condition for the version is wrong.");

        int minor = 0;
        if (_text.Take('.'))
        {
            if (!_text.IsDigit)
                throw new PatternException("The condition for the version is wrong.");
            minor = (_text.Next() - '0') * 10;
            if (_text.IsDigit)
                minor += _text.Next() - '0';
        }

        int difference = MajorVersion != major ? MajorVersion - major : MinorVersion - minor;
        return new ConditionNode(ConditionKind.Version, Holds: orLater ? difference >= 0 : difference == 0);
    }

    /// <summary>Reads an assertion with a name, such as <c>(*pla:…)</c>.</summary>
    private void ReadNamedAssertion(bool isCondition)
    {
        string name = ReadVerbName();
        if (!_text.Is(':'))
            throw new PatternException("The assertion has no colon.");

        (GroupKind kind, bool isAtomicRun) = name switch
        {
            "pla" or "positive_lookahead" => (GroupKind.LookAhead, false),
            "plb" or "positive_lookbehind" => (GroupKind.LookBehind, false),
            "napla" or "non_atomic_positive_lookahead" => (GroupKind.LookAheadOpen, false),
            "naplb" or "non_atomic_positive_lookbehind" => (GroupKind.LookBehindOpen, false),
            "nla" or "negative_lookahead" => (GroupKind.LookAheadNot, false),
            "nlb" or "negative_lookbehind" => (GroupKind.LookBehindNot, false),
            "scs" or "scan_substring" => (GroupKind.Scan, false),
            "atomic" => (GroupKind.Atomic, false),
            "sr" or "script_run" => (GroupKind.ScriptRun, false),
            "asr" or "atomic_script_run" => (GroupKind.ScriptRun, true),
            _ => throw new PatternException("There is no such assertion."),
        };
        if (isCondition && kind is not (GroupKind.LookAhead or GroupKind.LookAheadNot or
            GroupKind.LookBehind or GroupKind.LookBehindNot))
        {
            throw new PatternException("The condition has to be an assertion.");
        }

        _text.Position++;
        GroupNode group = new(kind) { IsCondition = isCondition };
        if (kind == GroupKind.Scan)
            ReadScanned(group);
        Open(group);
        if (!isAtomicRun)
            return;

        // One parenthesis closes both of them.
        GroupNode atomic = new(GroupKind.Atomic) { Parent = group };
        Items.Add(atomic);
        Level outer = _levels.Pop();
        Enter(new Level(atomic, outer.Options));
    }

    /// <summary>Reads the groups that <c>(*scs:(1,2)…)</c> goes through.</summary>
    private void ReadScanned(GroupNode group)
    {
        if (_text.AtEnd)
            throw Unclosed();
        if (!_text.Take('('))
            throw new PatternException("The groups to go through are missing.");

        do
        {
            if (_text.TryReadNumber(out int number, PatternText.MaxGroup, _groupCount))
            {
                if (number == 0)
                    throw new PatternException("There is no such group.");
                group.Scanned.Add(new GroupReference(number, null));
            }
            else if (_text.Take('<'))
            {
                group.Scanned.Add(new GroupReference(0, ReadName('>')));
            }
            else if (_text.Take('\''))
            {
                group.Scanned.Add(new GroupReference(0, ReadName('\'')));
            }
            else
            {
                throw new PatternException("There is no such group.");
            }
        }
        while (_text.Take(','));

        if (!_text.Take(')'))
            throw new PatternException("The list of groups has no end.");
    }

    /// <summary>Reads a verb such as <c>(*SKIP)</c> or <c>(*SKIP:name)</c>.</summary>
    private void ReadVerb()
    {
        VerbKind kind = ReadVerbName() switch
        {
            "" or "MARK" => VerbKind.Mark,
            "ACCEPT" => VerbKind.Accept,
            "F" or "FAIL" => VerbKind.Fail,
            "COMMIT" => VerbKind.Commit,
            "PRUNE" => VerbKind.Prune,
            "SKIP" => VerbKind.Skip,
            "THEN" => VerbKind.Then,
            _ => throw new PatternException("There is no such verb."),
        };

        string? argument = null;
        if (_text.Take(':'))
        {
            int end = _text.Text.IndexOf(')', _text.Position);
            if (end < 0)
                throw new PatternException("The verb has no end.");
            if (end - _text.Position > MaxArgument)
                throw new PatternException("The name of the verb is too long.");
            if (end > _text.Position)
                argument = _text.Text[_text.Position..end];
            _text.Position = end;
        }

        if (!_text.Take(')'))
            throw new PatternException("The verb has no end.");
        if (kind == VerbKind.Mark && argument is null)
            throw new PatternException("A mark needs a name.");

        _verbStart = Items.Count;
        _isRepeatable = kind == VerbKind.Accept;
        if (argument is not null && kind is (VerbKind.Accept or VerbKind.Fail))
        {
            Add(new VerbNode(VerbKind.Mark, argument));
            argument = null;
        }

        Add(new VerbNode(kind, argument));
    }
}
