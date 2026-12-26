namespace Cellwright.Formulas.Patterns;

/// <summary>What came of replacing matches.</summary>
internal enum ReplaceOutcome
{
    Done,

    /// <summary>The replacement has a mistake, or the search was given up.</summary>
    Failed,
    TooLong,
}

/// <summary>
/// A regular expression that behaves as it does in Excel, which hands it to PCRE2. The expressions
/// of .NET differ from those in what is a mistake, in what the classes contain and in what is
/// matched, and have no way to write a good part of them.
/// </summary>
internal sealed class Pattern
{
    private readonly PatternProgram _program;

    private Pattern(PatternProgram program) => _program = program;

    public int GroupCount => _program.GroupCount;

    /// <summary>Reads a pattern; returns <see langword="null"/> if it has a mistake.</summary>
    public static Pattern? TryCompile(string pattern, bool ignoreCase)
    {
        try
        {
            return new Pattern(PatternCompiler.Compile(pattern, ignoreCase));
        }
        catch (PatternException)
        {
            return null;
        }
    }

    public PatternSearch Search(string text, CancellationToken cancellation) => new(_program, text, cancellation);

    /// <summary>Puts something else in the place of matches.</summary>
    /// <param name="text">Where to look for them.</param>
    /// <param name="replacement">What to put there.</param>
    /// <param name="which">The match to replace, counted from the end if it is negative; 0 for all.</param>
    /// <param name="maxLength">How long the result may be.</param>
    /// <param name="cancellation">Stops a search that takes long.</param>
    /// <param name="result">The text with that done, or without if there is no such match.</param>
    public ReplaceOutcome Replace(
        string text, string replacement, double which, int maxLength, CancellationToken cancellation, out string result)
    {
        result = text;
        if (which < 0)
        {
            long count = 0;
            PatternSearch all = Search(text, cancellation);
            MatchOutcome last;
            while ((last = all.FindNext()) == MatchOutcome.Found)
                count++;
            if (last == MatchOutcome.GivenUp)
                return ReplaceOutcome.Failed;
            which += count + 1;
            if (which <= 0)
                return ReplaceOutcome.Done;
        }

        PatternSubstitution substitution = new(replacement, _program, maxLength);
        try
        {
            int done = 0;
            long number = 0;
            PatternSearch search = Search(text, cancellation);
            MatchOutcome outcome;
            while ((outcome = search.FindNext()) == MatchOutcome.Found)
            {
                number++;
                if ((which != 0 && number != which) || substitution.IsTooLong)
                    continue;

                PatternMatcher match = search.Match;
                if (match.End < match.Start || match.Start < search.From)
                    return ReplaceOutcome.Failed;
                substitution.Keep(text.AsSpan(done, match.Start - done));
                substitution.Replace(text, match);
                done = match.End;
            }

            if (outcome == MatchOutcome.GivenUp)
                return ReplaceOutcome.Failed;
            substitution.Keep(text.AsSpan(done));
            if (substitution.IsTooLong)
                return ReplaceOutcome.TooLong;
            result = substitution.Result.ToString();
            return ReplaceOutcome.Done;
        }
        catch (PatternException)
        {
            return ReplaceOutcome.Failed;
        }
    }
}
