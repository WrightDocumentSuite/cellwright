namespace Cellwright.Formulas.Patterns;

/// <summary>Goes through the matches of a pattern in a text, one after the other, in the way Excel does.</summary>
internal sealed class PatternSearch
{
    private readonly PatternMatcher _matcher;
    private readonly string _text;
    private readonly bool _hasHalfPair;
    private int _from;
    private bool _isAgain;
    private bool _isStuck;

    public PatternSearch(PatternProgram program, string text, CancellationToken cancellation)
    {
        _matcher = new PatternMatcher(program, text, cancellation);
        _text = text;
        _hasHalfPair = PatternParser.HasHalfPair(text);
    }

    public PatternMatcher Match => _matcher;

    /// <summary>Where the search for the last match began.</summary>
    public int From { get; private set; }

    /// <summary>
    /// Looks for the next match. After an empty one it is looked for in the same place, but it must
    /// not be empty there; failing that the search goes on one unit further. This can be in the
    /// middle of a character, and then Excel gives up.
    /// </summary>
    public MatchOutcome FindNext()
    {
        if (_hasHalfPair || _isStuck)
            return MatchOutcome.GivenUp;

        while (_from <= _text.Length)
        {
            MatchOutcome outcome = _matcher.Match(_from, _isAgain);
            if (outcome == MatchOutcome.Found)
            {
                From = _from;
                _isAgain = _matcher.Start == _matcher.End;

                // With \K a match can end where it was looked for without being empty, over and over.
                _isStuck = _matcher.End == _from && !_isAgain;
                _from = _matcher.End;
                return outcome;
            }

            if (outcome == MatchOutcome.GivenUp || !_isAgain)
                return outcome;

            _isAgain = false;
            _from += _from > 0 && _from + 1 < _text.Length && _text[_from - 1] == '\r' && _text[_from] == '\n' ? 2 : 1;
        }

        return MatchOutcome.NotFound;
    }
}
