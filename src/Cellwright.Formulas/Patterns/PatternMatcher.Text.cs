namespace Cellwright.Formulas.Patterns;

internal sealed partial class PatternMatcher
{
    /// <summary>How far a unit that has to be there is looked for, when only one place can match.</summary>
    private const int MaxAnchoredSearch = 2_000;

    private const int MaxSearch = 2_000_000;

    /// <summary>What may stand behind each <see cref="GraphemeBreak"/> without a break, one bit for each.</summary>
    private static readonly uint[] s_joins = MakeJoins();

    /// <summary>Looks for the pattern from a place on.</summary>
    /// <param name="from">Where to begin; what stands before can still be looked back at.</param>
    /// <param name="again">Whether a match may begin at that place only, and take something.</param>
    public MatchOutcome Match(int from, bool again)
    {
        MatchOutcome outcome = Find(from, again);

        // A column of texts is searched with one set of frames.
        if (_frames.Length is > 0 and <= MaxKeptNumbers)
            t_keptFrames = _frames;
        _frames = [];
        return outcome;
    }

    private MatchOutcome Find(int from, bool again)
    {
        string text = _text;
        if (from < text.Length && char.IsLowSurrogate(text[from]))
            return MatchOutcome.GivenUp;

        PatternProgram program = _program;
        PatternSettings settings = program.Settings;
        _from = from;
        _end = text.Length;
        _floor = from;
        for (int i = program.MaxLookbehind; i > 0 && _floor > 0; i--)
            _floor -= _floor > 1 && char.IsLowSurrogate(text[_floor - 1]) ? 2 : 1;
        _notEmpty = settings.NotEmpty;
        _notEmptyAtStart = settings.NotEmptyAtStart || again;
        _skipsToIgnore = 0;
        if (settings.HeapLimit < uint.MaxValue && !TrySetHeap(settings.HeapLimit))
            return MatchOutcome.GivenUp;

        bool isAnchored = program.IsAnchored || again;
        int requiredAt = from - 1;
        int start = from;
        while (true)
        {
            if (!settings.NoStartOptimization && !TryFindStart(ref start, ref requiredAt, isAnchored))
                return MatchOutcome.NotFound;

            if (_frames.Length == 0)
                TakeFrames();
            _seen = start;
            _skipCount = 0;
            Result result = Run(start);
            int next;
            switch (result)
            {
                case Result.Match:
                    return MatchOutcome.Found;
                case Result.Commit:
                    return MatchOutcome.NotFound;
                case Result.SkipArgument:
                    // There was no such mark: once more, as if the verb were not there.
                    next = start;
                    _skipsToIgnore = _skipCount;
                    break;
                case Result.Skip when _verbPosition > start:
                    next = _verbPosition;
                    break;
                case Result.NoMatch or Result.Prune or Result.Then or Result.Skip:
                    _skipsToIgnore = 0;
                    next = start + 1;
                    if (next < text.Length && char.IsLowSurrogate(text[next]))
                        next++;
                    break;
                default:
                    return MatchOutcome.GivenUp;
            }

            start = next;
            if (isAnchored || start > text.Length)
                return MatchOutcome.NotFound;

            // The end of a line is one, unless the pattern looks for its parts.
            if (start > from && start < text.Length && text[start] == '\n' && text[start - 1] == '\r' &&
                !program.NamesLineEnd && (settings.LineEnd is LineEnd.Any or LineEnd.AnyCrLf or LineEnd.CrLf))
            {
                start++;
            }
        }
    }

    private void TakeFrames()
    {
        int[]? kept = t_keptFrames;
        t_keptFrames = null;
        _frames = kept?.Length >= _frameSize * 16 ? kept : new int[_frameSize * 16];
    }

    private bool TrySetHeap(long limit)
    {
        long size = Math.Max(HeapFrameSize * 10, 20480);
        if (size / 1024 > limit)
        {
            size = 1024 * limit;
            if (size < HeapFrameSize)
                return false;
        }

        _heapSize = Math.Max(_heapSize, size);
        return true;
    }

    /// <summary>Goes on to the next place that a match can begin at, or finds that there is none.</summary>
    private bool TryFindStart(ref int start, ref int requiredAt, bool isAnchored)
    {
        PatternProgram program = _program;
        ReadOnlySpan<char> text = _text;
        NeededUnit first = program.First;
        if (isAnchored)
        {
            if ((first.Exists || program.StartUnits is not null) &&
                (start >= text.Length || !CanBegin(text[start])))
            {
                return false;
            }
        }
        else if (first.Exists)
        {
            int distance = IndexOf(text[start..], first);
            if (distance < 0)
                return false;
            start += distance;
        }
        else if (program.StartsLine)
        {
            if (start > _from)
            {
                while (start < text.Length && !IsBehindLineEnd(start))
                    start++;
                if (start < text.Length && text[start] == '\n' && text[start - 1] == '\r' &&
                    (program.Settings.LineEnd is LineEnd.Any or LineEnd.AnyCrLf))
                {
                    start++;
                }
            }
        }
        else if (program.StartUnits is not null)
        {
            while (start < text.Length && !CanBegin(text[start]))
                start++;
            if (start == text.Length)
                return false;
        }

        if (text.Length - start < program.MinLength)
            return false;

        int from = first.Exists ? start + 1 : start;
        if (program.Required.Exists && from > requiredAt &&
            text.Length - start < (isAnchored ? MaxAnchoredSearch : MaxSearch))
        {
            int distance = from < text.Length ? IndexOf(text[from..], program.Required) : -1;
            if (distance < 0)
                return false;
            requiredAt = from + distance;
        }

        return true;

        bool CanBegin(char unit) => first.Exists
            ? unit == first.Unit || (HasCase(first) && unit == UnicodeData.OtherCaseOf(first.Unit))
            : program.StartUnits![Math.Min(unit, (char)255)];
    }

    private static bool HasCase(NeededUnit unit) => (unit.Flags & NeededUnit.IgnoresCase) != 0;

    private static int IndexOf(ReadOnlySpan<char> text, NeededUnit unit) => HasCase(unit)
        ? text.IndexOfAny((char)unit.Unit, (char)UnicodeData.OtherCaseOf(unit.Unit))
        : text.IndexOf((char)unit.Unit);

    private int CharacterAt(int position)
    {
        char unit = _text[position];
        return char.IsHighSurrogate(unit) ? char.ConvertToUtf32(unit, _text[position + 1]) : unit;
    }

    private static int UnitsOf(int character) => character > 0xFFFF ? 2 : 1;

    /// <summary>Takes one item from a place on; returns where it ends, or -1 if it is not there.</summary>
    private int Take(Op op, int operand, int position)
    {
        if (position >= _end)
            return -1;

        int character = CharacterAt(position);
        switch (op)
        {
            case Op.Character:
                return character == operand ? position + UnitsOf(character) : -1;

            case Op.Set:
                return _program.Sets[operand].Contains(character) ? position + UnitsOf(character) : -1;

            case Op.DotCrLf:
                return LineEndAt(position) > 0 ? -1 : position + UnitsOf(character);

            case Op.LineEnd:
                switch (character)
                {
                    case '\r':
                        return position + 1 < _end && _text[position + 1] == '\n' ? position + 2 : position + 1;
                    case '\n':
                        return position + 1;
                    case '\v' or '\f' or 0x85 or 0x2028 or 0x2029 when !_program.Settings.ShortLineEnds:
                        return position + 1;
                    default:
                        return -1;
                }

            default:
                return EndOfCluster(position);
        }
    }

    /// <summary>Takes an item as often as it is there, up to a number of times; returns where the last one ends.</summary>
    private int TakeAll(Op op, int operand, int position, int max)
    {
        ReadOnlySpan<char> text = _text.AsSpan(0, _end);
        if (op == Op.Character && operand <= 0xFFFF)
        {
            for (; max > 0 && position < text.Length && text[position] == operand; max--)
                position++;
            return position;
        }

        if (op == Op.Set)
        {
            CharSet set = _program.Sets[operand];
            if (set.IsAll && max >= text.Length - position)
                return text.Length;
            for (; max > 0 && position < text.Length; max--)
            {
                int character = text[position];
                if (char.IsHighSurrogate((char)character))
                    character = char.ConvertToUtf32((char)character, text[position + 1]);
                if (!set.Contains(character))
                    break;
                position += UnitsOf(character);
            }

            return position;
        }

        for (; max > 0; max--)
        {
            int after = Take(op, operand, position);
            if (after < 0)
                break;
            position = after;
        }

        return position;
    }

    /// <summary>Gives back the last of the items that were taken from a place on.</summary>
    private int GiveBack(Op op, int position, int from)
    {
        position--;
        if (char.IsLowSurrogate(_text[position]))
            position--;
        if (op == Op.LineEnd)
            return position > from && _text[position] == '\n' && _text[position - 1] == '\r' ? position - 1 : position;
        if (op != Op.Cluster)
            return position;

        GraphemeBreak right = UnicodeData.BreakOf(CharacterAt(position));
        while (position > from)
        {
            int before = position - 1;
            if (char.IsLowSurrogate(_text[before]))
                before--;
            GraphemeBreak left = UnicodeData.BreakOf(CharacterAt(before));
            if (!Joins(left, right))
                break;
            (position, right) = (before, left);
        }

        return position;
    }

    /// <summary>Goes back by a number of characters, or returns -1 if there are not as many.</summary>
    private int StepBack(int position, int count)
    {
        for (; count > 0; count--)
        {
            if (position <= _floor)
                return -1;
            position--;
            if (position > 0 && char.IsLowSurrogate(_text[position]))
                position--;
        }

        return position;
    }

    /// <summary>How long the end of a line at a place is, or 0 if there is none.</summary>
    private int LineEndAt(int position)
    {
        char unit = _text[position];
        bool isPair = unit == '\r' && position + 1 < _end && _text[position + 1] == '\n';
        return _program.Settings.LineEnd switch
        {
            LineEnd.Cr => unit == '\r' ? 1 : 0,
            LineEnd.Lf => unit == '\n' ? 1 : 0,
            LineEnd.Nul => unit == '\0' ? 1 : 0,
            LineEnd.CrLf => isPair ? 2 : 0,
            LineEnd.AnyCrLf => isPair ? 2 : unit is '\r' or '\n' ? 1 : 0,
            _ => isPair ? 2 : unit is (>= '\n' and <= '\r') or '\u0085' or '\u2028' or '\u2029' ? 1 : 0,
        };
    }

    private bool IsBehindLineEnd(int position)
    {
        if (position == 0)
            return false;
        char unit = _text[position - 1];
        return _program.Settings.LineEnd switch
        {
            LineEnd.Cr => unit == '\r',
            LineEnd.Lf => unit == '\n',
            LineEnd.Nul => unit == '\0',
            LineEnd.CrLf => unit == '\n' && position > 1 && _text[position - 2] == '\r',
            LineEnd.AnyCrLf => unit is '\r' or '\n',
            _ => unit is (>= '\n' and <= '\r') or '\u0085' or '\u2028' or '\u2029',
        };
    }

    private bool IsWordEdge(int position, bool ascii)
    {
        CharSet word = ascii ? CharacterClasses.AsciiWord : s_word;
        bool before = false;
        if (position != _floor)
        {
            int last = position - 1;
            if (last > 0 && char.IsLowSurrogate(_text[last]))
                last--;
            before = word.Contains(CharacterAt(last));
        }

        if (position >= _end)
            return before;
        int character = CharacterAt(position);
        _seen = Math.Max(_seen, position + UnitsOf(character));
        return before != word.Contains(character);
    }

    private static readonly CharSet s_word = CharacterClasses.Word;

    /// <summary>Takes what a group has captured; returns where it ends, or -1 if it is not there.</summary>
    /// <param name="frame">The frame that knows what was captured.</param>
    /// <param name="number">The number of the group.</param>
    /// <param name="form">0, or one more than a <see cref="CaseRule"/> if case does not matter.</param>
    /// <param name="position">Where to take it from.</param>
    private int TakeReference(int frame, int number, int form, int position)
    {
        int from = _frames[frame + FrameCaptures + number * 2 - 2];
        int to = _frames[frame + FrameCaptures + number * 2 - 1];
        if (form == 0)
        {
            int length = to - from;
            return _end - position >= length &&
                _text.AsSpan(from, length).SequenceEqual(_text.AsSpan(position, length))
                    ? position + length
                    : -1;
        }

        while (from < to)
        {
            if (position >= _end)
                return -1;
            int character = CharacterAt(position);
            int expected = CharacterAt(from);
            if (!IsSameLetter(character, expected, (CaseRule)(form - 1)))
                return -1;
            position += UnitsOf(character);
            from += UnitsOf(expected);
        }

        return position;
    }

    private static bool IsSameLetter(int character, int expected, CaseRule rule)
    {
        if (rule == CaseRule.Turkish && (expected is 'i' or 'I' or 0x130 or 0x131))
            return FoldTurkish(character) == FoldTurkish(expected);
        if (character == expected || character == UnicodeData.OtherCaseOf(expected))
            return true;
        int set = UnicodeData.CaseSetOf(expected);
        if (set == 0)
            return false;
        ReadOnlySpan<int> letters = UnicodeData.CaseSet(set);
        return (rule != CaseRule.Restricted || letters[0] >= 128) && letters.Contains(character);

        static int FoldTurkish(int character) => character switch
        {
            0x130 => 'i',
            'I' => 0x131,
            _ => character,
        };
    }

    /// <summary>Where the characters end that belong together with the one at a place.</summary>
    private int EndOfCluster(int position)
    {
        int character = CharacterAt(position);
        GraphemeBreak left = UnicodeData.BreakOf(character);
        position += UnitsOf(character);
        bool joinsPictures = false;
        while (position < _end)
        {
            character = CharacterAt(position);
            GraphemeBreak right = UnicodeData.BreakOf(character);
            if (!Joins(left, right) ||
                (left == GraphemeBreak.Joiner && right == GraphemeBreak.Pictograph && !joinsPictures) ||
                (left == GraphemeBreak.RegionalIndicator && right == GraphemeBreak.RegionalIndicator &&
                    HasHalfFlag(position)))
            {
                break;
            }

            joinsPictures = left == GraphemeBreak.Pictograph && right == GraphemeBreak.Joiner;
            if (left != GraphemeBreak.Pictograph || right != GraphemeBreak.Extend)
                left = right;
            position += UnitsOf(character);
        }

        return position;
    }

    /// <summary>Whether the letter of a flag before a place is the second one of a pair.</summary>
    private bool HasHalfFlag(int position)
    {
        int count = 0;
        for (int at = position - 4; at >= 0 && char.IsHighSurrogate(_text[at]); at -= 2)
        {
            if (UnicodeData.BreakOf(CharacterAt(at)) != GraphemeBreak.RegionalIndicator)
                break;
            count++;
        }

        return (count & 1) != 0;
    }

    private static bool Joins(GraphemeBreak left, GraphemeBreak right) => (s_joins[(int)left] >> (int)right & 1) != 0;

    private static uint[] MakeJoins()
    {
        uint[] joins = new uint[(int)GraphemeBreak.Pictograph + 1];
        uint marks = Bits(GraphemeBreak.Extend, GraphemeBreak.SpacingMark, GraphemeBreak.Joiner);
        for (GraphemeBreak left = GraphemeBreak.Extend; left <= GraphemeBreak.Pictograph; left++)
        {
            joins[(int)left] = left switch
            {
                GraphemeBreak.Prepend => marks | Bits(
                    GraphemeBreak.Prepend, GraphemeBreak.L, GraphemeBreak.V, GraphemeBreak.T, GraphemeBreak.LV,
                    GraphemeBreak.LVT, GraphemeBreak.Other, GraphemeBreak.RegionalIndicator),
                GraphemeBreak.L => marks | Bits(
                    GraphemeBreak.L, GraphemeBreak.V, GraphemeBreak.LV, GraphemeBreak.LVT),
                GraphemeBreak.V or GraphemeBreak.LV => marks | Bits(GraphemeBreak.V, GraphemeBreak.T),
                GraphemeBreak.T or GraphemeBreak.LVT => marks | Bits(GraphemeBreak.T),
                GraphemeBreak.RegionalIndicator => Bits(GraphemeBreak.RegionalIndicator),
                GraphemeBreak.Joiner => marks | Bits(GraphemeBreak.Pictograph),
                _ => marks,
            };
        }

        joins[(int)GraphemeBreak.CarriageReturn] = Bits(GraphemeBreak.LineFeed);
        return joins;

        static uint Bits(params ReadOnlySpan<GraphemeBreak> breaks)
        {
            uint bits = 0;
            foreach (GraphemeBreak value in breaks)
                bits |= 1u << (int)value;
            return bits;
        }
    }
}
