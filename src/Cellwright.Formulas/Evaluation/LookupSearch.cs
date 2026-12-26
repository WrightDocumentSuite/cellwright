using Cellwright.Formulas.Patterns;

namespace Cellwright.Formulas;

/// <summary>
/// The first row or column of a rectangle, which is what a lookup goes through. In one cut from
/// a whole column the last value is that of every position down to the bottom of the sheet.
/// </summary>
internal readonly struct LookupLine
{
    private readonly CellValue[] _values;
    private readonly int _step;

    public LookupLine(ArrayValue array, LookupAxis axis)
    {
        _values = array.Values;
        (_step, Count, Length) = axis == LookupAxis.FirstColumn
            ? (array.Columns, array.Rows, array.FullRows)
            : (1, array.Columns, array.FullColumns);
    }

    /// <summary>How many positions were read.</summary>
    public int Count { get; }

    /// <summary>How many positions there are with all those the last value stands for.</summary>
    public int Length { get; }

    /// <summary>The value at a position.</summary>
    public ref readonly CellValue this[int position] => ref _values[Math.Min(position, Count - 1) * _step];

    /// <summary>Where a search that goes value by value comes to with a step, from either end of the line.</summary>
    public int PositionAt(int step, bool backwards) =>
        !backwards ? step : step == 0 ? Length - 1 : Count - 1 - step;

    /// <summary>The last position with the same value as one, as far as that is known without looking.</summary>
    public int LastAlike(int position) => position >= Count - 1 ? Length - 1 : position;
}

/// <summary>
/// The searches behind <c>MATCH</c>, <c>LOOKUP</c>, <c>VLOOKUP</c> and <c>XLOOKUP</c>. Each answers
/// with a position counted from zero, or -1.
/// </summary>
/// <remarks>
/// On sorted data any search for the nearest value finds the same thing. The files that matter
/// are the others: <c>LOOKUP(2,1/(A1:A9="x"),B1:B9)</c> finds the last match only because the
/// search halves the range and steps over errors. The way the searches go was worked out from
/// some twenty thousand answers of Excel over random columns, sorted and not, with gaps, errors
/// and mixed types.
/// </remarks>
internal static class LookupSearch
{
    /// <summary>
    /// The first value equal to the key, or the last one when going backwards. Values of
    /// different types are never equal, and neither a blank cell nor an error equals anything
    /// here but itself.
    /// </summary>
    /// <param name="line">The values to search.</param>
    /// <param name="key">What to look for.</param>
    /// <param name="wildcards">Whether <c>*</c> and <c>?</c> in the key stand for other characters.</param>
    /// <param name="asWords">Whether texts are compared as <see cref="TextFolding.KeyOf"/> has them.</param>
    /// <param name="backwards">Whether to find the last one.</param>
    /// <param name="dateSystem">The date system of the workbook.</param>
    public static int Equal(
        in LookupLine line, in CellValue key, bool wildcards, bool asWords, bool backwards, ExcelDateSystem dateSystem)
    {
        CellValue wanted = asWords && key.IsText ? CellValue.Text(TextFolding.KeyOf(key.GetText())) : key;
        string? pattern = wildcards && key.IsText && Wildcard.IsPattern(key.GetText()) ? key.GetText() : null;
        for (int step = 0; step < line.Count; step++)
        {
            int at = line.PositionAt(step, backwards);
            ref readonly CellValue value = ref line[at];
            if (pattern is not null
                ? value.IsText && Wildcard.IsMatch(value.GetText(), pattern)
                : asWords && value.IsText
                    ? wanted.IsText && string.Equals(TextFolding.KeyOf(value.GetText()), wanted.GetText(), StringComparison.OrdinalIgnoreCase)
                    : AreEqual(value, wanted, dateSystem))
            {
                return at;
            }
        }

        return -1;
    }

    /// <summary>
    /// The first value, or the last one, in which a regular expression matches anywhere. Numbers and
    /// logicals are searched as the text they convert to, an empty cell as an empty text; errors are
    /// passed over.
    /// </summary>
    /// <returns><see langword="false"/> if the search in one of the values was given up.</returns>
    public static bool TryMatch(
        in LookupLine line, Pattern pattern, bool backwards, ExcelDateSystem dateSystem,
        CancellationToken cancellation, out int found)
    {
        found = -1;
        for (int step = 0; step < line.Count; step++)
        {
            int at = line.PositionAt(step, backwards);
            if (line[at].IsError)
                continue;

            MatchOutcome outcome = pattern.Search(Coercion.ToText(line[at], dateSystem), cancellation).FindNext();
            if (outcome == MatchOutcome.NotFound)
                continue;
            if (outcome == MatchOutcome.Found)
                found = at;
            return outcome == MatchOutcome.Found;
        }

        return true;
    }

    /// <summary>
    /// The largest value not above the key in data taken to be in ascending order: the match
    /// type 1 of <c>MATCH</c>, <c>LOOKUP</c> and the approximate <c>VLOOKUP</c>.
    /// </summary>
    public static int NotAbove(in LookupLine line, in CellValue key, ExcelDateSystem dateSystem)
    {
        int rank = RankOf(key);
        int low = 0;
        int high = line.Length - 1;
        int best = -1;
        while (low <= high)
        {
            // Whatever is of another type than the key does not count, so the search goes on to
            // the next value that is of the same.
            int middle = low + ((high - low) >> 1);
            int at = middle;
            while (at <= high && RankOf(line[at]) != rank)
                at = line.LastAlike(at) + 1;

            if (at > high)
            {
                high = middle - 1;
                continue;
            }

            int order = CompareAlike(line[at], key, dateSystem);
            if (order == 0)
            {
                while (at + 1 < line.Count && RankOf(line[at + 1]) == rank && CompareAlike(line[at + 1], key, dateSystem) == 0)
                    at++;
                return line.LastAlike(at);
            }

            if (order < 0)
            {
                best = at;
                low = at + 1;
            }
            else
            {
                high = at - 1;
            }
        }

        return best;
    }

    /// <summary>
    /// The smallest value not below the key in data taken to be in descending order: the match
    /// type -1 of <c>MATCH</c>, which goes from the top until a value falls below the key.
    /// </summary>
    public static int NotBelow(in LookupLine line, in CellValue key, ExcelDateSystem dateSystem)
    {
        int rank = RankOf(key);
        int best = -1;
        for (int i = 0; i < line.Count; i++)
        {
            if (RankOf(line[i]) != rank)
                continue;

            int order = CompareAlike(line[i], key, dateSystem);
            if (order == 0)
                return i;
            if (order < 0)
                break;
            best = line.LastAlike(i);
        }

        return best;
    }

    /// <summary>
    /// An equal value or else the nearest one on the side asked for, wherever it is: the match
    /// modes -1 and 1 of <c>XLOOKUP</c>. Values of all types count, in the order they sort in.
    /// </summary>
    /// <param name="line">The values to search.</param>
    /// <param name="key">What to look for.</param>
    /// <param name="side">Negative for the next smaller value, positive for the next larger one.</param>
    /// <param name="backwards">Whether to prefer the last of equal values to the first.</param>
    /// <param name="dateSystem">The date system of the workbook.</param>
    public static int Nearest(in LookupLine line, in CellValue key, int side, bool backwards, ExcelDateSystem dateSystem)
    {
        int best = -1;
        for (int step = 0; step < line.Count; step++)
        {
            int at = line.PositionAt(step, backwards);
            int order = Compare(line[at], key, dateSystem);
            if (order == 0)
                return at;
            if (order < 0 == side < 0 && (best < 0 || Compare(line[at], line[best], dateSystem) * side < 0))
                best = at;
        }

        return best;
    }

    /// <summary>
    /// The search modes 2 and -2 of <c>XLOOKUP</c>, which take the data to be sorted and find
    /// whatever halving it comes to when it is not.
    /// </summary>
    /// <param name="line">The values to search.</param>
    /// <param name="key">What to look for.</param>
    /// <param name="side">Zero for an equal value only, otherwise as in <see cref="Nearest"/>.</param>
    /// <param name="descending">Whether the data is taken to be in descending order.</param>
    /// <param name="dateSystem">The date system of the workbook.</param>
    public static int Halving(in LookupLine line, in CellValue key, int side, bool descending, ExcelDateSystem dateSystem)
    {
        int low = 0;
        int high = line.Length - 1;
        int equal = -1;
        int below = -1;
        int above = -1;
        while (low <= high)
        {
            int middle = low + ((high - low) >> 1);
            int order = Compare(line[middle], key, dateSystem);
            if (order == 0)
                equal = middle;
            else if (order < 0)
                below = middle;
            else
                above = middle;

            if (descending ? order >= 0 : order < 0)
                low = middle + 1;
            else
                high = middle - 1;
        }

        return equal >= 0 ? equal : side switch { < 0 => below, > 0 => above, _ => -1 };
    }

    /// <summary>
    /// The order <c>SORT</c> puts values in, blank cells aside: numbers, text, logicals, errors.
    /// </summary>
    public static int Compare(in CellValue left, in CellValue right, ExcelDateSystem dateSystem)
    {
        int leftRank = RankOf(left);
        int rightRank = RankOf(right);
        return leftRank != rightRank ? leftRank.CompareTo(rightRank) : CompareAlike(left, right, dateSystem);
    }

    /// <summary>Whether two values are of the same type, dates and times counting as numbers.</summary>
    public static bool AreAlike(in CellValue left, in CellValue right) => RankOf(left) == RankOf(right);

    /// <summary>
    /// Whether two values are of the same type and equal. Text is compared character by character
    /// here, and not the way it is sorted, to which <c>ß</c> and <c>ss</c> are the same.
    /// </summary>
    public static bool AreEqual(in CellValue left, in CellValue right, ExcelDateSystem dateSystem) =>
        AreAlike(left, right) &&
        (left.IsText
            ? string.Equals(left.GetText(), right.GetText(), StringComparison.OrdinalIgnoreCase)
            : CompareAlike(left, right, dateSystem) == 0);

    private static int RankOf(in CellValue value) => value.Kind switch
    {
        CellValueKind.Text => 1,
        CellValueKind.Boolean => 2,
        CellValueKind.Error => 3,
        CellValueKind.Blank => 4,
        _ => 0,
    };

    private static int CompareAlike(in CellValue left, in CellValue right, ExcelDateSystem dateSystem) => left.Kind switch
    {
        CellValueKind.Text => TextOrder.Compare(left.GetText(), right.GetText()),
        CellValueKind.Boolean => left.GetBoolean().CompareTo(right.GetBoolean()),
        CellValueKind.Error => ((int)left.GetError()).CompareTo((int)right.GetError()),
        CellValueKind.Blank => 0,
        _ => left.ToSerialNumber(dateSystem).CompareTo(right.ToSerialNumber(dateSystem)),
    };
}
