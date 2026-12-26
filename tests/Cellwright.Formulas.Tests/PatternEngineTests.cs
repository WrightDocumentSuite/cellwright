using System.Text.Json;
using Cellwright.Formulas.Patterns;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// The regular expression engine against PCRE2 10.46, the library Excel's functions are made of, set
/// up the way Excel has it.
/// </summary>
/// <remarks>
/// The patterns and texts are random; the answers are the library's. Many patterns begin with a
/// limit of a few steps, which makes the answer say whether both engines take the same steps: that is
/// what decides where Excel gives a search up. <c>refused</c> stands for <c>#VALUE!</c>: a pattern
/// with a mistake in it, a search given up, or groups asked of a pattern that has none.
/// </remarks>
public sealed class PatternEngineTests
{
    [Fact]
    public void TheEngineAnswersAsPcre2Does()
    {
        var failures = new List<string>();
        int count = 0;
        foreach (JsonElement line in ArraySurvey.Lines("pcre2-answers.jsonl"))
        {
            count++;
            string expected = line.TryGetProperty("answer", out JsonElement answer) ? JsonSerializer.Serialize(answer) : "refused";
            string actual = Answer(line);
            if (actual != expected)
                failures.Add($"{line.GetRawText()}: got {actual}");
        }

        Assert.True(count > 3000, $"Only {count} lines were read; the file looks wrong.");
        Assert.True(failures.Count == 0, $"{failures.Count} of {count} changed:\n{string.Join("\n", failures.Take(15))}");
    }

    private static string Answer(JsonElement line)
    {
        const string refused = "refused";
        string text = line.GetProperty("text").GetString()!;
        string action = line.GetProperty("do").GetString()!;
        Pattern? pattern = Pattern.TryCompile(line.GetProperty("pattern").GetString()!, line.TryGetProperty("ignoreCase", out _));
        if (pattern is null || (action == "groups" && pattern.GroupCount == 0))
            return refused;

        CancellationToken cancellation = TestContext.Current.CancellationToken;
        if (action == "replace")
        {
            ReplaceOutcome done = pattern.Replace(
                text, line.GetProperty("with").GetString()!, line.GetProperty("occurrence").GetInt32(), int.MaxValue, cancellation, out string result);
            return done == ReplaceOutcome.Done ? JsonSerializer.Serialize(result) : refused;
        }

        PatternSearch search = pattern.Search(text, cancellation);
        var found = new List<string?>();
        MatchOutcome outcome;
        while ((outcome = search.FindNext()) == MatchOutcome.Found)
        {
            PatternMatcher match = search.Match;
            if (action == "all" || action == "first")
                found.Add(text[match.Start..Math.Max(match.Start, match.End)]);
            for (int group = 1; action == "groups" && group <= pattern.GroupCount; group++)
                found.Add(match.TryGetGroup(group, out int start, out int end) ? text[start..Math.Max(start, end)] : null);
            if (action != "all")
                break;
        }

        if (outcome == MatchOutcome.GivenUp)
            return refused;
        if (action == "test")
            return found.Count == 0 && outcome == MatchOutcome.NotFound ? "false" : "true";
        return found.Count == 0 ? "null" : JsonSerializer.Serialize(found);
    }
}
