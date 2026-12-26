namespace Cellwright.Formulas.Patterns;

/// <summary>
/// Finds the repeats of one character that never gain from giving something back, such as the one in
/// <c>\d+[a-z]</c>, and makes them possessive. The rules are those of PCRE2, where they are stricter
/// than they would have to be and where they are not strict enough: they decide how many steps a
/// pattern takes, and in rare cases whether it matches.
/// </summary>
internal sealed class PatternPossession
{
    /// <summary>How often the way behind a repeat may fork in one pattern.</summary>
    private const int MaxForks = 1000;

    /// <summary>
    /// What can stand behind what, one bit for each <see cref="SetForm"/> up to <see cref="SetForm.LineDollar"/>,
    /// the first form in the highest bit.
    /// </summary>
    private static readonly int[] s_apart =
    [
        0b0_1000_0000_0000_0000_0100, // \D
        0b1_0011_0000_0010_1010_1111, // \d
        0b0_0010_0000_0010_1010_1111, // \S
        0b0_1100_1000_0000_0000_0100, // \s
        0b0_1000_1000_0000_0000_0100, // \W
        0b0_0011_0000_0010_1010_1111, // \w
        0b0_0000_0000_0010_0000_0100, // .
        0b0_0000_0000_0000_0000_0100, // any
        0b0_0000_0000_0000_0000_0100, // \C
        0b0_0000_0000_0000_0000_0000, // \P
        0b0_0000_0000_0000_0000_0000, // \p
        0b0_1010_1100_0000_1000_0100, // \R
        0b0_0000_0000_0000_1000_0100, // \H
        0b0_1100_1000_0011_0010_0100, // \h
        0b0_0000_0000_0010_0010_0100, // \V
        0b0_1100_1000_0000_1100_0100, // \v
        0b0_0000_0000_0000_0000_0100, // \X
    ];

    private readonly PatternProgram _program;
    private readonly IReadOnlyList<SetOrigin> _origins;
    private readonly bool _hasCall;
    private readonly int[] _code;
    private int _forksLeft = MaxForks;

    private PatternPossession(PatternProgram program, IReadOnlyList<SetOrigin> origins, bool hasCall)
    {
        _program = program;
        _origins = origins;
        _hasCall = hasCall;
        _code = program.Code;
    }

    public static void Run(PatternProgram program, IReadOnlyList<SetOrigin> origins, bool hasCall) =>
        new PatternPossession(program, origins, hasCall).Run();

    private void Run()
    {
        for (int at = 0; at < _code.Length; at += Ops.LengthOf(_code[at]))
        {
            if ((Op)_code[at] != Op.Repeat || (RepeatKind)_code[at + 1] == RepeatKind.Possessive)
                continue;

            Item item = ItemAt(at + 4);
            if (_code[at + 2] == _code[at + 3] && !IsClass(item.Form))
                continue;

            bool isGreedy = (RepeatKind)_code[at + 1] == RepeatKind.Greedy;
            if (NeverGivesBack(at + Ops.LengthOf(_code[at]), item, isGreedy))
                _code[at + 1] = (int)RepeatKind.Possessive;
        }
    }

    /// <summary>One item that takes a character, or a place that can end a repeat.</summary>
    private readonly record struct Item(SetForm Form, CharSet Set, SetOrigin Origin);

    private Item ItemAt(int at)
    {
        switch ((Op)_code[at])
        {
            case Op.Character:
                return new Item(SetForm.Letter, CharSet.Of(_code[at + 1]), new SetOrigin(SetForm.Letter));
            case Op.Set:
                SetOrigin origin = _origins[_code[at + 1]];
                return new Item(origin.Form, _program.Sets[_code[at + 1]], origin);
            case Op.LineEnd:
                return Of(SetForm.LineEnd, CharacterClasses.VerticalSpace);
            case Op.DotCrLf:
                return Of(SetForm.Dot, CharSet.All);
            case Op.Cluster:
                return Of(SetForm.Cluster, CharSet.All);
            case Op.TextEndOrLineEnd:
                return Of(SetForm.TextEndOrLineEnd, CharacterClasses.VerticalSpace);
            case Op.TextEnd:
                return Of(SetForm.TextEnd, CharSet.Empty);
            case Op.Dollar:
                return Of(SetForm.Dollar, CharacterClasses.VerticalSpace);
            default:
                return Of(SetForm.LineDollar, CharSet.All);
        }

        static Item Of(SetForm form, CharSet set) => new(form, set, new SetOrigin(form));
    }

    private static bool IsClass(SetForm form) => form >= SetForm.Class;

    /// <summary>Whether what follows a repeat can do nothing with a character that the repeat gives back.</summary>
    private bool NeverGivesBack(int at, Item item, bool isGreedy)
    {
        if (--_forksLeft <= 0)
            return false;

        bool enteredGroup = false;
        while (true)
        {
            if ((Op)_code[at] == Op.Alternative)
                at = CloseOf(at);

            Op op = (Op)_code[at];
            switch (op)
            {
                case Op.End:
                    return isGreedy;

                case Op.Close or Op.ClosePossessive:
                    if (!isGreedy)
                        return false;
                    int open = at - _code[at + 1];
                    switch ((Op)_code[open])
                    {
                        case Op.Capture or Op.EmptyCapture or Op.CapturePossessive or Op.EmptyCapturePossessive
                            when _hasCall:
                        case Op.ScriptRun when item.Form != SetForm.Letter:
                        case Op.LookAheadOpen or Op.LookBehindOpen:
                            return false;
                        case Op.LookAhead or Op.LookAheadNot or Op.Atomic:
                            return !enteredGroup;
                        case Op.LookBehind or Op.LookBehindNot:
                            return !enteredGroup && !Varies(open);
                    }

                    at += 2;
                    continue;

                case Op.Atomic or Op.Plain or Op.Capture:
                    int next = at + _code[at + 1];
                    at += Ops.LengthOf(_code[at]);
                    while ((Op)_code[next] == Op.Alternative)
                    {
                        if (!NeverGivesBack(at, item, isGreedy))
                            return false;
                        at = next + 2;
                        next += _code[next + 1];
                    }

                    enteredGroup = true;
                    continue;

                case Op.ZeroGreedy or Op.ZeroLazy:
                    if ((Op)_code[at + 1] is not (Op.Plain or Op.Capture or Op.Atomic) ||
                        !NeverGivesBack(CloseOf(at + 1) + 2, item, isGreedy))
                    {
                        return false;
                    }

                    at++;
                    continue;
            }

            bool isRepeat = op == Op.Repeat;
            if (!isRepeat && !Ops.IsSingle(_code[at]) && op is not (>= Op.TextEndOrLineEnd and <= Op.LineDollar))
                return false;

            bool canBeAbsent = isRepeat && _code[at + 2] == 0;
            Item following = ItemAt(isRepeat ? at + 4 : at);
            if (!AreApart(item, following, canBeAbsent))
                return false;
            if (!canBeAbsent)
                return true;
            at += Ops.LengthOf(_code[at]);
        }
    }

    /// <summary>The end of the group that a start or an alternative belongs to.</summary>
    private int CloseOf(int at)
    {
        do
            at += _code[at + 1];
        while ((Op)_code[at] == Op.Alternative);
        return at;
    }

    private bool Varies(int open)
    {
        do
        {
            if ((Op)_code[open + 2] == Op.BackVarying)
                return true;
            open += _code[open + 1];
        }
        while ((Op)_code[open] == Op.Alternative);
        return false;
    }

    private static bool AreApart(Item left, Item right, bool canBeAbsent)
    {
        if (left.Form == SetForm.Letter)
            return IsLetterApart(left.Set, right);
        if (right.Form == SetForm.Letter)
            return IsLetterApart(right.Set, left);

        if (left.Form == SetForm.Class || right.Form == SetForm.Class)
        {
            Item other = left.Form == SetForm.Class ? right : left;
            return other.Form switch
            {
                SetForm.NotWideClass => canBeAbsent,
                SetForm.Class or SetForm.OpenClass or SetForm.WideClass or <= SetForm.Word =>
                    !left.Set.Overlaps(right.Set),
                _ => false,
            };
        }

        if (left.Origin.IsProperty)
        {
            return right.Form == SetForm.TextEnd ||
                (right.Origin.IsProperty && ArePropertiesApart(left.Origin, right.Origin));
        }

        return left.Form <= SetForm.Cluster && right.Form <= SetForm.LineDollar &&
            (s_apart[(int)left.Form] >> (SetForm.LineDollar - right.Form) & 1) != 0;
    }

    private static bool IsLetterApart(CharSet letter, Item other)
    {
        switch (other.Form)
        {
            case SetForm.Dot or SetForm.Any or SetForm.Cluster or SetForm.LineDollar:
                return false;
            case SetForm.Property or SetForm.NotProperty:
                switch (other.Origin.Kind)
                {
                    case PropertyKind.UniversalName or PropertyKind.BidiClass or PropertyKind.Boolean:
                        return false;
                    case PropertyKind.Word:
                        // Marks and the other connectors count as words, but not here.
                        CharSet word = s_oldWord;
                        return other.Form == SetForm.Property
                            ? !letter.Overlaps(word)
                            : letter.Except(word).IsEmpty;
                }

                break;
        }

        return !letter.Overlaps(other.Set);
    }

    private static readonly CharSet s_oldWord =
        CharacterClasses.Property(PropertyKind.Category, (int)CharacterCategory.L)
            .Union(CharacterClasses.Property(PropertyKind.Category, (int)CharacterCategory.N))
            .Union(CharSet.Of('_'));

    /// <summary>Whether two properties have nothing in common, by the rules that PCRE2 has for them.</summary>
    private static bool ArePropertiesApart(SetOrigin left, SetOrigin right)
    {
        bool isLeft = left.Form == SetForm.Property;
        bool isRight = right.Form == SetForm.Property;
        bool isSame = isLeft == isRight;
        PropertyKind leftKind = left.Kind == PropertyKind.PosixSpace ? PropertyKind.Space : left.Kind;
        PropertyKind rightKind = right.Kind == PropertyKind.PosixSpace ? PropertyKind.Space : right.Kind;
        switch (leftKind, rightKind)
        {
            case (PropertyKind.CasedLetter or PropertyKind.Alphanumeric,
                PropertyKind.CasedLetter or PropertyKind.Alphanumeric):
            case (PropertyKind.Space, PropertyKind.Space):
            case (PropertyKind.Word, PropertyKind.Word):
            case (PropertyKind.UniversalName, PropertyKind.UniversalName):
                return !isSame;

            case (PropertyKind.CasedLetter or PropertyKind.Alphanumeric or PropertyKind.Word, PropertyKind.Space):
            case (PropertyKind.Space, PropertyKind.CasedLetter or PropertyKind.Alphanumeric or PropertyKind.Word):
                return isLeft && isRight;

            case (PropertyKind.Category, PropertyKind.Category):
            case (PropertyKind.Type, PropertyKind.Type):
            case (PropertyKind.Script or PropertyKind.ScriptExtension,
                PropertyKind.Script or PropertyKind.ScriptExtension):
                return (left.Value == right.Value) != isSame;

            case (PropertyKind.Category, PropertyKind.Type):
                return isRight && (CategoryOf(right.Value) != left.Value) == isSame;
            case (PropertyKind.Type, PropertyKind.Category):
                return isLeft && (CategoryOf(left.Value) != right.Value) == isSame;

            case (PropertyKind.Alphanumeric or PropertyKind.Space or PropertyKind.Word,
                PropertyKind.Category or PropertyKind.Type):
                return isRight && isLeft == IsForeign(leftKind, isLeft, right);
            case (PropertyKind.Category or PropertyKind.Type,
                PropertyKind.Alphanumeric or PropertyKind.Space or PropertyKind.Word):
                return isLeft && isRight == IsForeign(rightKind, isRight, left);

            default:
                return false;
        }
    }

    /// <summary>Whether a category or a type has no part in what makes up one of the wider kinds.</summary>
    private static bool IsForeign(PropertyKind kind, bool isPositive, SetOrigin origin)
    {
        // The last two hold more than the kind has of them, which matters only where it is not negated.
        (CharacterCategory first, CharacterCategory second, CharacterCategory third, CharacterType type) = kind switch
        {
            PropertyKind.Alphanumeric =>
                (CharacterCategory.L, CharacterCategory.N, CharacterCategory.N, CharacterType.Nl),
            PropertyKind.Space =>
                (CharacterCategory.Z, CharacterCategory.Z, CharacterCategory.C, CharacterType.Cc),
            _ => (CharacterCategory.L, CharacterCategory.N, CharacterCategory.P, CharacterType.Po),
        };
        int category = origin.Kind == PropertyKind.Category ? origin.Value : CategoryOf(origin.Value);
        if (category == (int)first || category == (int)second)
            return false;
        bool isPartOfLast = origin.Kind == PropertyKind.Category
            ? origin.Value == (int)third
            : origin.Value == (int)type;
        return !isPartOfLast || !isPositive;
    }

    private static int CategoryOf(int type) => (int)((CharacterType)type switch
    {
        <= CharacterType.Cs => CharacterCategory.C,
        <= CharacterType.Lu => CharacterCategory.L,
        <= CharacterType.Mn => CharacterCategory.M,
        <= CharacterType.No => CharacterCategory.N,
        <= CharacterType.Ps => CharacterCategory.P,
        <= CharacterType.So => CharacterCategory.S,
        _ => CharacterCategory.Z,
    });
}
