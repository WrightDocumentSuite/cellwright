using System.Diagnostics.CodeAnalysis;

namespace Cellwright.Formulas.Patterns;

/// <summary>What came of looking for a pattern in a text.</summary>
internal enum MatchOutcome
{
    NotFound,
    Found,

    /// <summary>The search took too many steps, or went round in circles.</summary>
    GivenUp,
}

/// <summary>
/// Looks for a pattern in a text, going back to the last choice whenever it is stuck. The choices are
/// frames in one array: each holds all that was known when it was made, captures included.
/// </summary>
/// <remarks>
/// Every frame is one step to the matcher of PCRE2 that Excel uses, and it gives up after a million
/// from one place of the text. So a frame is made here where it is made there, needed or not.
/// </remarks>
internal sealed partial class PatternMatcher
{
    private const int MaxSteps = 1_000_000;

    /// <summary>How many numbers the frames may take, a quarter of a gigabyte.</summary>
    private const int MaxFrameNumbers = 1 << 26;

    /// <summary>How many of them are kept for the next search.</summary>
    private const int MaxKeptNumbers = 1 << 14;

    private const int StepsBetweenChecks = 1 << 14;

    // A frame. What comes before the position belongs to the frame alone, the rest is handed on.
    private const int FrameAt = 0;
    private const int FrameResume = 1;
    private const int FrameBack = 2;
    private const int FrameType = 3;
    private const int Slot0 = 4;
    private const int Slot1 = 5;
    private const int Slot2 = 6;
    private const int Slot3 = 7;
    private const int Slot4 = 8;
    private const int FramePosition = 9;
    private const int FrameStart = 10;
    private const int FrameSeen = 11;
    private const int FrameCall = 12;
    private const int FrameGroup = 13;
    private const int FrameTop = 14;
    private const int FrameMark = 15;
    private const int FrameCaptures = 16;

    // Types of the frames that groups begin with; the lower half is a number.
    private const int CaptureGroup = 1 << 16;
    private const int OtherGroup = 2 << 16;
    private const int ConditionGroup = 3 << 16;
    private const int CallGroup = 4 << 16;
    private const int TypeMask = ~0xFFFF;

    private const int NoCall = -1;

    private readonly PatternProgram _program;
    private readonly int[] _code;
    private readonly string _text;
    private readonly CancellationToken _cancellation;
    private readonly int _frameSize;
    private readonly long _stepLimit;
    private readonly long _depthLimit;
    private int[] _frames = [];

    [ThreadStatic]
    private static int[]? t_keptFrames;

    /// <summary>The end of the text, or of the part that a group looks at.</summary>
    private int _end;

    /// <summary>Where the search began.</summary>
    private int _from;

    /// <summary>How far back anything may look.</summary>
    private int _floor;

    /// <summary>The farthest place that was looked at.</summary>
    private int _seen;

    private bool _notEmpty;
    private bool _notEmptyAtStart;

    // What a verb hands back.
    private int _verbAt;
    private int _verbCall;
    private int _verbPosition;
    private string? _verbArgument;
    private int _skipCount;
    private int _skipsToIgnore;

    private int _acceptFrame;
    private long _heapSize;

    public PatternMatcher(PatternProgram program, string text, CancellationToken cancellation)
    {
        _program = program;
        _code = program.Code;
        _text = text;
        _end = text.Length;
        _cancellation = cancellation;
        _frameSize = FrameCaptures + 2 * program.GroupCount;
        _stepLimit = Math.Min(MaxSteps, program.Settings.StepLimit);
        _depthLimit = program.Settings.DepthLimit;
    }

    /// <summary>Where the last match begins.</summary>
    public int Start { get; private set; }

    /// <summary>Where the last match ends; this can be before the start if the pattern looks ahead for it.</summary>
    public int End { get; private set; }

    /// <summary>What a group captured in the last match.</summary>
    public bool TryGetGroup(int number, out int start, out int end)
    {
        start = end = -1;
        if (number > _captureCount)
            return false;
        start = _captures[number * 2 - 2];
        end = _captures[number * 2 - 1];
        return start >= 0;
    }

    /// <summary>The argument of the last verb on the way to the last match, if one had any.</summary>
    public string? Mark { get; private set; }

    private int[] _captures = [];
    private int _captureCount;

    /// <summary>What an attempt from one place ends with.</summary>
    private enum Result
    {
        NoMatch,
        Match,
        GivenUp,

        /// <summary>An assertion was accepted before its end.</summary>
        Accept,

        /// <summary>A possessive group has matched once more.</summary>
        Again,

        // The verbs.
        Commit,
        Prune,
        Skip,
        SkipArgument,
        Then,
    }

    /// <summary>What a frame goes on with when what it has tried comes back.</summary>
    private enum Resume
    {
        Return,
        Greedy,
        Lazy,
        ReferenceGreedy,
        ReferenceLazy,
        ZeroGreedy,
        ZeroLazy,
        Branch,
        Group,
        Possessive,
        Call,
        Assertion,
        AssertionNot,
        Scan,
        ScanEnd,
        Condition,
        BackVarying,
        CloseGreedy,
        CloseLazy,
        Mark,
        Commit,
        Prune,
        Skip,
        SkipArgument,
        Then,
    }

    [SuppressMessage("Maintainability", "CA1502", Justification = "One loop over all operations.")]
    [SuppressMessage("Maintainability", "CA1505", Justification = "One loop over all operations.")]
    private Result Run(int start)
    {
        int[] code = _code;
        int[] frames = _frames;
        string text = _text;
        int size = _frameSize;
        int frame = 0;
        int position = start;
        int at = 0;
        int groupType = 0;
        int branchEnd;
        int next;
        int steps = 0;
        long stepLimit = _stepLimit;
        Resume resume;
        Result result;

        frames.AsSpan(FrameCaptures, size - FrameCaptures).Fill(-1);
        frames[FrameStart] = start;
        frames[FrameSeen] = 0;
        frames[FrameCall] = NoCall;
        frames[FrameGroup] = -1;
        frames[FrameTop] = 0;
        frames[FrameMark] = -1;
        goto NewFrame;

    Push:
        frames[frame + FramePosition] = position;
        frames[frame + FrameAt] = at;
        frames[frame + FrameResume] = (int)resume;
        if (frame + 2 * size > frames.Length || _heapSize > 0)
        {
            if (!TryGrow(frame + size))
                return Result.GivenUp;
            frames = _frames;
        }

        frames.AsSpan(frame + FramePosition, size - FramePosition)
            .CopyTo(frames.AsSpan(frame + size + FramePosition));
        frame += size;
        at = next;

    NewFrame:
        frames[frame + FrameType] = groupType;
        frames[frame + FrameBack] = size;
        if (groupType != 0)
        {
            frames[frame + FrameGroup] = frame;
            if ((groupType & TypeMask) == CallGroup)
                frames[frame + FrameCall] = groupType & ~TypeMask;
            groupType = 0;
        }

        if (steps++ >= stepLimit || frame / size >= _depthLimit)
            return Result.GivenUp;
        if (steps % StepsBetweenChecks == 0)
            _cancellation.ThrowIfCancellationRequested();

    Next:
        switch ((Op)code[at])
        {
            case Op.Character:
            {
                int character = code[at + 1];
                if (character <= 0xFFFF)
                {
                    if (position >= _end || text[position++] != character)
                        goto Fail;
                }
                else
                {
                    int after = Take(Op.Character, character, position);
                    if (after < 0)
                        goto Fail;
                    position = after;
                }

                at += 2;
                goto Next;
            }

            case Op.Set or Op.LineEnd or Op.Cluster or Op.DotCrLf:
            {
                int after = Take((Op)code[at], code[at + 1], position);
                if (after < 0)
                {
                    if (position < _end)
                        position++;
                    goto Fail;
                }

                position = after;
                at += 2;
                goto Next;
            }

            case Op.Repeat:
            {
                int min = code[at + 2];
                int max = code[at + 3];
                Op op = (Op)code[at + 4];
                int operand = code[at + 5];
                for (int i = 0; i < min; i++)
                {
                    int after = Take(op, operand, position);
                    if (after < 0)
                        goto Fail;
                    position = after;
                }

                if (min == max)
                {
                    at += 6;
                    goto Next;
                }

                RepeatKind kind = (RepeatKind)code[at + 1];
                if (kind == RepeatKind.Lazy)
                {
                    frames[frame + Slot0] = min;
                    next = at + 6;
                    resume = Resume.Lazy;
                    goto Push;
                }

                int from = position;
                position = TakeAll(op, operand, position, max - min);
                if (kind == RepeatKind.Possessive || (position == from && !_program.IsClass(op, operand)))
                {
                    at += 6;
                    goto Next;
                }

                frames[frame + Slot0] = from;
                next = at + 6;
                resume = Resume.Greedy;
                goto Push;
            }

            case Op.Reference or Op.SharedReference:
            {
                int number = FindCaptured(frame, at);
                int last = at + Ops.LengthOf(code[at]);
                int min = code[last - 2];
                int max = code[last - 1];
                if (number < 0 && min == 0)
                {
                    at = last;
                    goto Next;
                }

                for (int i = 0; i < min; i++)
                {
                    int after = number < 0 ? -1 : TakeReference(frame, number, code[last - 4], position);
                    if (after < 0)
                        goto Fail;
                    if (after == position)
                        break;
                    position = after;
                }

                int length = frames[frame + FrameCaptures + number * 2 - 1] -
                    frames[frame + FrameCaptures + number * 2 - 2];
                if (min == max || length == 0)
                {
                    at = last;
                    goto Next;
                }

                next = last;
                if ((RepeatKind)code[last - 3] == RepeatKind.Lazy)
                {
                    frames[frame + Slot0] = min;
                    resume = Resume.ReferenceLazy;
                    goto Push;
                }

                frames[frame + Slot0] = position;
                frames[frame + Slot1] = length;
                for (int i = min; i < max; i++)
                {
                    int after = TakeReference(frame, number, code[last - 4], position);
                    if (after < 0)
                        break;
                    position = after;
                }

                resume = Resume.ReferenceGreedy;
                goto Push;
            }

            // The starts of groups.
            case Op.ZeroGreedy:
                next = at + 1;
                resume = Resume.ZeroGreedy;
                goto Push;

            case Op.ZeroLazy:
                next = Behind(at + 1);
                resume = Resume.ZeroLazy;
                goto Push;

            case Op.Never:
                at = Behind(at + 1);
                goto Next;

            case Op.ZeroPossessive:
                frames[frame + Slot2] = 1;
                at++;
                goto PossessiveGroup;

            case Op.PlainPossessive or Op.EmptyPlainPossessive or Op.CapturePossessive or Op.EmptyCapturePossessive:
                frames[frame + Slot2] = 0;
                goto PossessiveGroup;

            case Op.Plain:
                if (_program.HasThen || frame == 0)
                {
                    frames[frame + Slot0] = 0;
                    goto GroupBranch;
                }

                goto PlainBranch;

            case Op.Capture or Op.EmptyCapture:
                frames[frame + Slot0] = CaptureGroup | code[at + 2];
                goto GroupBranch;

            case Op.Atomic or Op.ScriptRun or Op.EmptyPlain:
                frames[frame + Slot0] = OtherGroup;
                goto GroupBranch;

            case Op.Call:
            {
                int number = code[at + 1];
                if (frames[frame + FrameCall] != NoCall && IsCircle(frame, number, position))
                    return Result.GivenUp;
                frames[frame + FrameSeen] = _seen;
                frames[frame + Slot0] = CallGroup | number;
                frames[frame + Slot1] = _program.GroupStarts[number];
                goto CalledBranch;
            }

            case Op.LookAhead or Op.LookBehind or Op.LookAheadOpen or Op.LookBehindOpen:
                goto AssertionBranch;

            case Op.LookAheadNot or Op.LookBehindNot:
                goto NegativeBranch;

            case Op.Scan:
            {
                int number = 0;
                int first = at + 2;
                for (; (Op)code[first] is Op.IfGroup or Op.IfSharedGroup; first += Ops.LengthOf(code[first]))
                {
                    if (number <= 0)
                        number = FindCaptured(frame, first);
                }

                if (number <= 0)
                    goto Fail;
                frames[frame + Slot2] = _end;
                frames[frame + Slot3] = position;
                position = frames[frame + FrameCaptures + number * 2 - 2];
                _end = frames[frame + FrameCaptures + number * 2 - 1];
                next = first;
                groupType = OtherGroup;
                resume = Resume.Scan;
                goto Push;
            }

            case Op.Conditional or Op.EmptyConditional:
            {
                int condition = at + 2;
                bool holds;
                switch ((Op)code[condition])
                {
                    case Op.IfCall:
                        int call = frames[frame + FrameCall];
                        holds = call != NoCall && (code[condition + 1] == 0 || code[condition + 1] == call);
                        break;
                    case Op.IfSharedCall:
                        holds = frames[frame + FrameCall] != NoCall && _program.SharedGroups
                            .AsSpan(code[condition + 1], code[condition + 2]).Contains(frames[frame + FrameCall]);
                        break;
                    case Op.IfGroup or Op.IfSharedGroup:
                        holds = FindCaptured(frame, condition) > 0;
                        break;
                    case Op.IfNever or Op.Fail:
                        holds = false;
                        break;
                    case Op.IfAlways:
                        holds = true;
                        break;
                    default:
                        frames[frame + Slot1] = condition;
                        goto ConditionBranch;
                }

                if (holds)
                    at = condition + Ops.LengthOf(code[condition]);
                else
                    at = SecondBranch(at);
                if ((Op)code[condition - 2] != Op.EmptyConditional)
                    goto Next;
                next = at;
                goto RepeatedCondition;
            }

            // The ends of groups.
            case Op.Alternative:
                branchEnd = at;
                do
                    at += code[at + 1];
                while ((Op)code[at] == Op.Alternative);
                goto CloseGroup;

            case Op.Close or Op.CloseGreedy or Op.CloseLazy or Op.ClosePossessive:
                branchEnd = at;
                goto CloseGroup;

            case Op.EndCapture:
                if (frames[frame + FrameCall] == NoCall)
                    EndCapture(frame, code[at + 1], position);
                at += 2;
                goto Next;

            case Op.AcceptAssertion:
                _seen = Math.Max(_seen, position);
                _acceptFrame = frame;
                result = Result.Accept;
                goto Return;

            case Op.Accept when frames[frame + FrameCall] != NoCall:
            {
                int parent = CallerOf(frame);
                frames[parent + FrameStart] = frames[frame + FrameStart];
                frames[parent + FrameMark] = frames[frame + FrameMark];
                frame = parent;
                at = frames[frame + FrameAt] + 2;
                goto Next;
            }

            case Op.Accept or Op.End:
                if (position == frames[frame + FrameStart] && (_notEmpty || (_notEmptyAtStart && position == _from)))
                    goto Fail;
                Start = frames[frame + FrameStart];
                End = position;
                Mark = frames[frame + FrameMark] is int mark and >= 0 ? _program.Arguments[mark] : null;
                _captureCount = frames[frame + FrameTop];
                _captures = frames.AsSpan(frame + FrameCaptures, _captureCount * 2).ToArray();
                return Result.Match;

            // Going back.
            case Op.Back:
                position = StepBack(position, code[at + 1]);
                if (position < 0)
                    goto Fail;
                at += 2;
                goto Next;

            case Op.BackVarying:
            {
                int least = code[at + 1];
                int most = code[at + 2];
                for (int i = 0; i < most; i++)
                {
                    if (position == 0)
                    {
                        if (i < least)
                            goto Fail;
                        most = i;
                        break;
                    }

                    position--;
                    if (position > 0 && char.IsLowSurrogate(text[position]))
                        position--;
                }

                frames[frame + Slot0] = most;
                next = at + 3;
                resume = Resume.BackVarying;
                goto Push;
            }

            // Places.
            case Op.Circumflex or Op.TextStart:
                if (position != 0)
                    goto Fail;
                at++;
                goto Next;

            case Op.LineCircumflex:
                if (position != 0 && !IsBehindLineEnd(position))
                    goto Fail;
                at++;
                goto Next;

            case Op.TextEnd:
                if (position < _end)
                    goto Fail;
                at++;
                goto Next;

            case Op.Dollar or Op.TextEndOrLineEnd:
                if (position < _end && position + LineEndAt(position) != _end)
                    goto Fail;
                at++;
                goto Next;

            case Op.LineDollar:
                if (position < _end && LineEndAt(position) == 0)
                    goto Fail;
                at++;
                goto Next;

            case Op.SearchStart:
                if (position != _from)
                    goto Fail;
                at++;
                goto Next;

            case Op.ResetStart:
                frames[frame + FrameStart] = position;
                at++;
                goto Next;

            case Op.WordEdge or Op.AsciiWordEdge:
                if (!IsWordEdge(position, (Op)code[at] == Op.AsciiWordEdge))
                    goto Fail;
                at++;
                goto Next;

            case Op.NotWordEdge or Op.NotAsciiWordEdge:
                if (IsWordEdge(position, (Op)code[at] == Op.NotAsciiWordEdge))
                    goto Fail;
                at++;
                goto Next;

            // Verbs.
            case Op.Mark:
                frames[frame + FrameMark] = code[at + 1];
                next = at + 2;
                resume = Resume.Mark;
                goto Push;

            case Op.Commit:
                NoteMark(frame, at);
                next = at + 2;
                resume = Resume.Commit;
                goto Push;

            case Op.Prune:
                NoteMark(frame, at);
                next = at + 2;
                resume = Resume.Prune;
                goto Push;

            case Op.Skip when code[at + 1] < 0:
                next = at + 2;
                resume = Resume.Skip;
                goto Push;

            case Op.Skip:
                if (++_skipCount <= _skipsToIgnore)
                {
                    at += 2;
                    goto Next;
                }

                next = at + 2;
                resume = Resume.SkipArgument;
                goto Push;

            case Op.Then:
                NoteMark(frame, at);
                next = at + 2;
                resume = Resume.Then;
                goto Push;

            case Op.Fail:
                goto Fail;

            default:
                throw new InvalidOperationException();
        }

    PlainBranch:
        // The last branch needs no frame: there is nothing to go back to.
        if ((Op)code[at + code[at + 1]] != Op.Alternative)
        {
            at += 2;
            goto Next;
        }

        next = at + 2;
        resume = Resume.Branch;
        goto Push;

    GroupBranch:
        groupType = frames[frame + Slot0];
        next = at + Ops.LengthOf(code[at]);
        resume = Resume.Group;
        goto Push;

    PossessiveGroup:
        frames[frame + Slot0] = (Op)code[at] is Op.CapturePossessive or Op.EmptyCapturePossessive
            ? CaptureGroup | code[at + 2]
            : OtherGroup;
        frames[frame + Slot1] = 0;
        frames[frame + Slot3] = at;

    PossessiveBranch:
        frames[frame + Slot4] = position;
        groupType = frames[frame + Slot0];
        next = at + Ops.LengthOf(code[at]);
        resume = Resume.Possessive;
        goto Push;

    PossessiveEnd:
        if (frames[frame + Slot1] == 0 && frames[frame + Slot2] == 0)
            goto Fail;
        at += 2;
        goto Next;

    CalledBranch:
        groupType = frames[frame + Slot0];
        next = frames[frame + Slot1];
        next += Ops.LengthOf(code[next]);
        resume = Resume.Call;
        goto Push;

    AssertionBranch:
        groupType = OtherGroup;
        next = at + 2;
        resume = Resume.Assertion;
        goto Push;

    NegativeBranch:
        groupType = OtherGroup;
        next = at + 2;
        resume = Resume.AssertionNot;
        goto Push;

    ConditionBranch:
        groupType = ConditionGroup;
        next = frames[frame + Slot1] + 2;
        resume = Resume.Condition;
        goto Push;

    RepeatedCondition:
        groupType = OtherGroup;
        resume = Resume.Return;
        goto Push;

    CloseGroup:
        {
            int open = at - code[at + 1];
            Op openOp = (Op)code[open];
            int parent = -1;
            if (openOp is not (Op.Plain or Op.Conditional))
            {
                int group = frames[frame + FrameGroup];
                parent = group - size;
                frames[frame + FrameGroup] = frames[parent + FrameGroup];
                if ((frames[group + FrameType] & TypeMask) == ConditionGroup)
                {
                    if (position != frames[parent + FramePosition] &&
                        (openOp is Op.LookBehind or Op.LookBehindNot) && IsBranchVarying(open, branchEnd))
                    {
                        goto Fail;
                    }

                    CopyCaptures(frame, parent);
                    frames[frame + FrameBack] = frame - parent;
                    result = Result.Match;
                    goto Return;
                }
            }

            switch (openOp)
            {
                case Op.Plain when frames[frame + FrameCall] == 0 && (Op)code[at + 2] == Op.End:
                    parent = frames[frame + FrameGroup] - size;
                    frames[frame + FrameGroup] = frames[parent + FrameGroup];
                    goto case Op.Call;

                case Op.Call:
                    // The end of a call: what was captured in it is forgotten.
                    frames.AsSpan(parent + FrameCaptures, frames[frame + FrameTop] * 2)
                        .CopyTo(frames.AsSpan(frame + FrameCaptures));
                    frames[frame + FrameTop] = frames[parent + FrameTop];
                    frames[frame + FrameCall] = frames[parent + FrameCall];
                    at = frames[parent + FrameAt] + 2;
                    goto Next;

                case Op.LookBehindOpen or Op.LookBehind or Op.LookBehindNot
                    when position != frames[parent + FramePosition] && IsBranchVarying(open, branchEnd):
                    goto Fail;

                case Op.LookAheadOpen or Op.LookBehindOpen:
                    _seen = Math.Max(_seen, position);
                    position = frames[parent + FramePosition];
                    break;

                case Op.LookAhead or Op.LookBehind:
                    _seen = Math.Max(_seen, position);
                    position = frames[parent + FramePosition];
                    goto case Op.Atomic;

                case Op.Atomic:
                    // Forget the choices within, the branches not tried included.
                    frames[frame + FrameBack] = frame - parent;
                    int branch = frames[parent + FrameAt];
                    while ((Op)code[branch + code[branch + 1]] == Op.Alternative)
                        branch += code[branch + 1];
                    frames[parent + FrameAt] = branch;
                    break;

                case Op.LookAheadNot or Op.LookBehindNot:
                    result = Result.Match;
                    goto Return;

                case Op.Scan:
                    frames[frame + Slot0] = _end;
                    _end = frames[parent + Slot2];
                    position = frames[parent + Slot3];
                    next = at + 2;
                    resume = Resume.ScanEnd;
                    goto Push;

                case Op.ScriptRun:
                    if (!ScriptRun.IsValid(text.AsSpan(frames[parent + FramePosition]..position)))
                        goto Fail;
                    break;

                case Op.Capture or Op.CapturePossessive or Op.EmptyCapture or Op.EmptyCapturePossessive:
                    int number = code[open + 2];
                    if (frames[frame + FrameCall] == number)
                        goto case Op.Call;
                    SetCapture(frame, number, frames[parent + FramePosition], position);
                    break;
            }

            switch ((Op)code[at])
            {
                case Op.ClosePossessive:
                    frames[frame + FramePosition] = position;
                    frames.AsSpan(frame + FramePosition, size - FramePosition)
                        .CopyTo(frames.AsSpan(parent + FramePosition));
                    result = Result.Again;
                    goto Return;

                case Op.CloseLazy when parent < 0 || position != frames[parent + FramePosition]:
                    next = at + 2;
                    resume = Resume.CloseLazy;
                    goto Push;

                case Op.CloseGreedy when parent < 0 || position != frames[parent + FramePosition]:
                    next = open;
                    resume = Resume.CloseGreedy;
                    goto Push;
            }

            at += 2;
            goto Next;
        }

    Fail:
        result = Result.NoMatch;

    Return:
        if (position > _seen)
            _seen = position;
        if (frame == 0)
            return result;
        frame -= frames[frame + FrameBack];
        position = frames[frame + FramePosition];
        at = frames[frame + FrameAt];
        resume = (Resume)frames[frame + FrameResume];

        // Most frames have something to do only when what they have tried did not match.
        switch (resume)
        {
            case Resume.Group or Resume.Possessive or Resume.Call or Resume.Assertion or Resume.AssertionNot:
            case Resume.Scan or Resume.ScanEnd or Resume.Condition or Resume.Mark:
                break;
            default:
                if (result != Result.NoMatch)
                    goto Return;
                break;
        }

        switch (resume)
        {
            case Resume.Return:
                goto Return;

            case Resume.Greedy:
            {
                int from = frames[frame + Slot0];
                Op op = (Op)code[at + 4];
                bool isClass = _program.IsClass(op, code[at + 5]);
                if (isClass && position <= from)
                    goto Return;
                position = GiveBack(op, position, from);
                if (!isClass && position <= from)
                {
                    at += 6;
                    goto Next;
                }

                next = at + 6;
                goto Push;
            }

            case Resume.Lazy:
            {
                if (frames[frame + Slot0]++ >= code[at + 3])
                    goto Return;
                int after = Take((Op)code[at + 4], code[at + 5], position);
                if (after < 0)
                    goto Return;
                position = after;
                next = at + 6;
                goto Push;
            }

            case Resume.ReferenceGreedy:
                position -= frames[frame + Slot1];
                if (position < frames[frame + Slot0])
                {
                    position = frames[frame + Slot0];
                    goto Return;
                }

                next = at + Ops.LengthOf(code[at]);
                goto Push;

            case Resume.ReferenceLazy:
            {
                next = at + Ops.LengthOf(code[at]);
                if (frames[frame + Slot0]++ >= code[next - 1])
                    goto Return;
                int after = TakeReference(frame, FindCaptured(frame, at), code[next - 4], position);
                if (after < 0)
                    goto Return;
                position = after;
                goto Push;
            }

            case Resume.ZeroGreedy:
                at = Behind(at + 1);
                goto Next;

            case Resume.ZeroLazy:
                at++;
                goto Next;

            case Resume.Branch:
                at += code[at + 1];
                goto PlainBranch;

            case Resume.Group:
                if (result == Result.Then && EndsThen(at))
                    result = Result.NoMatch;
                if (result != Result.NoMatch)
                    goto Return;
                at += code[at + 1];
                if ((Op)code[at] != Op.Alternative)
                    goto Return;
                goto GroupBranch;

            case Resume.Possessive:
                if (result == Result.Again)
                {
                    frames[frame + Slot1] = 1;
                    if (position == frames[frame + Slot4])
                    {
                        do
                            at += code[at + 1];
                        while ((Op)code[at] == Op.Alternative);
                        goto PossessiveEnd;
                    }

                    at = frames[frame + Slot3];
                    goto PossessiveBranch;
                }

                if (result == Result.Then && EndsThen(at))
                    result = Result.NoMatch;
                if (result != Result.NoMatch)
                    goto Return;
                at += code[at + 1];
                if ((Op)code[at] != Op.Alternative)
                    goto PossessiveEnd;
                goto PossessiveBranch;

            case Resume.Call:
            {
                int branch = frames[frame + Slot1];
                if (result is >= Result.Commit and <= Result.Then &&
                    _verbCall == (frames[frame + Slot0] & ~TypeMask))
                {
                    // Verbs do not work beyond the call they are in.
                    bool goesOn = result == Result.Then && EndsThen(branch);
                    result = Result.NoMatch;
                    if (!goesOn)
                        goto Return;
                }

                if (result != Result.NoMatch)
                    goto Return;
                branch += code[branch + 1];
                if ((Op)code[branch] != Op.Alternative)
                    goto Return;
                frames[frame + Slot1] = branch;
                goto CalledBranch;
            }

            case Resume.Assertion:
                if (result == Result.Accept)
                {
                    CopyCaptures(_acceptFrame, frame);
                    at = Behind(at);
                    goto Next;
                }

                if (result is not (Result.NoMatch or Result.Then))
                    goto Return;
                result = Result.NoMatch;
                at += code[at + 1];
                if ((Op)code[at] != Op.Alternative)
                    goto Return;
                goto AssertionBranch;

            case Resume.AssertionNot:
                switch (result)
                {
                    case Result.Accept or Result.Match:
                        goto Fail;
                    case Result.NoMatch or Result.Then:
                        at += code[at + 1];
                        if ((Op)code[at] == Op.Alternative)
                            goto NegativeBranch;
                        at += 2;
                        goto Next;
                    case Result.Commit or Result.Skip or Result.Prune:
                        at = Behind(at);
                        goto Next;
                    default:
                        goto Return;
                }

            case Resume.Scan:
                if (result is Result.NoMatch or Result.Then)
                {
                    result = Result.NoMatch;
                    at += code[at + 1];
                    if ((Op)code[at] == Op.Alternative)
                    {
                        next = at + 2;
                        groupType = OtherGroup;
                        goto Push;
                    }
                }

                _end = frames[frame + Slot2];
                if (result != Result.Accept)
                    goto Return;
                CopyCaptures(_acceptFrame, frame);
                position = frames[frame + Slot3];
                at = Behind(at);
                goto Next;

            case Resume.ScanEnd:
                _end = frames[frame + Slot0];
                goto Return;

            case Resume.Condition:
            {
                int branch = frames[frame + Slot1];
                bool isPositive = (Op)code[at + 2] is Op.LookAhead or Op.LookBehind;
                bool holds;
                switch (result)
                {
                    case Result.Accept or Result.Match:
                        if (result == Result.Accept)
                            CopyCaptures(_acceptFrame, frame);
                        holds = isPositive;
                        break;
                    case Result.NoMatch or Result.Then:
                        branch += code[branch + 1];
                        if ((Op)code[branch] == Op.Alternative)
                        {
                            frames[frame + Slot1] = branch;
                            goto ConditionBranch;
                        }

                        holds = !isPositive;
                        break;
                    case Result.Commit or Result.Skip or Result.Prune:
                        holds = !isPositive;
                        break;
                    default:
                        goto Return;
                }

                bool isRepeated = (Op)code[at] == Op.EmptyConditional;
                at = holds ? Behind(at + 2) : SecondBranch(at);
                next = at;
                if (isRepeated)
                    goto RepeatedCondition;
                goto Next;
            }

            case Resume.BackVarying:
                if (frames[frame + Slot0]-- <= code[at + 1])
                    goto Return;
                position++;
                if (position < _end && char.IsLowSurrogate(text[position]))
                    position++;
                next = at + 3;
                goto Push;

            case Resume.CloseGreedy:
                at += 2;
                goto Next;

            case Resume.CloseLazy:
                at -= code[at + 1];
                goto Next;

            case Resume.Mark:
                if (result == Result.SkipArgument &&
                    string.Equals(_program.Arguments[code[at + 1]], _verbArgument, StringComparison.Ordinal))
                {
                    _verbPosition = position;
                    result = Result.Skip;
                }

                goto Return;

            case Resume.Commit:
                result = Result.Commit;
                goto Verb;

            case Resume.Prune:
                result = Result.Prune;
                goto Verb;

            case Resume.Skip:
                _verbPosition = position;
                result = Result.Skip;
                goto Verb;

            case Resume.SkipArgument:
                _verbArgument = _program.Arguments[code[at + 1]];
                result = Result.SkipArgument;
                goto Verb;

            default:
                _verbAt = at;
                result = Result.Then;
                goto Verb;
        }

    Verb:
        _verbCall = frames[frame + FrameCall];
        goto Return;
    }

    private bool TryGrow(int frame)
    {
        if (_heapSize > 0 && !FitsHeap(frame / _frameSize))
            return false;
        if (frame + _frameSize <= _frames.Length)
            return true;
        if (_frames.Length >= MaxFrameNumbers)
            return false;
        Array.Resize(ref _frames, Math.Max(_frames.Length * 2, frame + _frameSize));
        return true;
    }

    /// <summary>
    /// Whether the frames fit into the memory that the pattern allows with <c>(*LIMIT_HEAP=…)</c>,
    /// going by the sizes that they have in PCRE2.
    /// </summary>
    private bool FitsHeap(int depth)
    {
        long limit = _program.Settings.HeapLimit;
        long size = HeapFrameSize;
        if ((depth + 1) * size < _heapSize)
            return true;
        long grown = _heapSize * 2;
        if (grown / 1024 >= limit)
        {
            if (limit <= _heapSize / 1024)
                return false;
            grown = 1024 * limit;
        }

        if (grown - depth * size < size)
            return false;
        _heapSize = grown;
        return true;
    }

    private long HeapFrameSize => 136 + 16L * _program.GroupCount;

    /// <summary>Whether a call of a group is in a call of the same group from the same place.</summary>
    private bool IsCircle(int frame, int number, int position)
    {
        for (int group = _frames[frame + FrameGroup]; group >= 0;)
        {
            int parent = group - _frameSize;
            if (_frames[group + FrameType] == (CallGroup | number))
                return position == _frames[parent + FramePosition] && _seen == _frames[parent + FrameSeen];
            group = _frames[parent + FrameGroup];
        }

        return false;
    }

    /// <summary>The frame that made the call which a frame is in.</summary>
    private int CallerOf(int frame)
    {
        int group = _frames[frame + FrameGroup];
        while ((_frames[group + FrameType] & TypeMask) != CallGroup)
            group = _frames[group - _frameSize + FrameGroup];
        return group - _frameSize;
    }

    private void EndCapture(int frame, int number, int position)
    {
        int group = _frames[frame + FrameGroup];
        while (_frames[group + FrameType] != (CaptureGroup | number))
            group = _frames[group - _frameSize + FrameGroup];
        SetCapture(frame, number, _frames[group - _frameSize + FramePosition], position);
    }

    private void SetCapture(int frame, int number, int start, int end)
    {
        _frames[frame + FrameCaptures + number * 2 - 2] = start;
        _frames[frame + FrameCaptures + number * 2 - 1] = end;
        if (_frames[frame + FrameTop] < number)
            _frames[frame + FrameTop] = number;
    }

    private void NoteMark(int frame, int at)
    {
        if (_code[at + 1] >= 0)
            _frames[frame + FrameMark] = _code[at + 1];
    }

    /// <summary>Hands on what an assertion has captured, and its mark.</summary>
    private void CopyCaptures(int from, int to)
    {
        _frames[to + FrameMark] = _frames[from + FrameMark];
        int top = _frames[from + FrameTop];
        _frames.AsSpan(from + FrameCaptures, top * 2).CopyTo(_frames.AsSpan(to + FrameCaptures));
        _frames[to + FrameTop] = top;
    }

    /// <summary>What comes after a group, from its start or one of its branches on.</summary>
    private int Behind(int at)
    {
        do
            at += _code[at + 1];
        while ((Op)_code[at] == Op.Alternative);
        return at + 2;
    }

    /// <summary>Where a conditional group goes on if the condition does not hold: at its end if there is nothing.</summary>
    private int SecondBranch(int at)
    {
        int next = at + _code[at + 1];
        return (Op)_code[next] == Op.Alternative ? next + 2 : next;
    }

    /// <summary>Whether <c>(*THEN)</c> has given up a branch of a group that has more than one.</summary>
    private bool EndsThen(int branch)
    {
        int next = branch + _code[branch + 1];
        return _verbAt < next && ((Op)_code[branch] == Op.Alternative || (Op)_code[next] == Op.Alternative);
    }

    /// <summary>Whether the branch of a lookbehind that ends at a place steps back by a varying length.</summary>
    private bool IsBranchVarying(int open, int end)
    {
        while (open + _code[open + 1] != end)
            open += _code[open + 1];
        return (Op)_code[open + 2] == Op.BackVarying;
    }

    /// <summary>The first group that has captured something of those that an operation names, or -1.</summary>
    private int FindCaptured(int frame, int at)
    {
        if ((Op)_code[at] is Op.IfGroup or Op.Reference)
            return IsCaptured(frame, _code[at + 1]) ? _code[at + 1] : -1;

        foreach (int number in _program.SharedGroups.AsSpan(_code[at + 1], _code[at + 2]))
        {
            if (IsCaptured(frame, number))
                return number;
        }

        return -1;
    }

    private bool IsCaptured(int frame, int number) =>
        number <= _frames[frame + FrameTop] && _frames[frame + FrameCaptures + number * 2 - 2] >= 0;
}
