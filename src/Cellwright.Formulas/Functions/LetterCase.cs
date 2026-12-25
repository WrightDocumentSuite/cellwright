namespace Cellwright.Formulas.Functions;

/// <summary>
/// What <c>UPPER</c>, <c>LOWER</c> and <c>PROPER</c> make of a text. They go by the invariant
/// mapping of .NET, except for a few letters that Excel treats as those who write with them do.
/// </summary>
/// <remarks>
/// Excel was asked for every letter there is. Its table is older than that of .NET and leaves the
/// letters alone that came to Unicode later, or that only scholars use. Those are mapped here.
/// </remarks>
internal static class LetterCase
{
    // Greek capitals carry no accent, unless one only begins the word.
    private const string Accented = "άέήίόύώΐΰ";
    private const string Bare = "ΑΕΗΙΟΥΩΪΫ";

    // What Excel sees the end of a word in. Brackets, a typographic quote or a dash are not among it.
    private const string WordEnds = "\t\n\r !\"#$%&'+,-./:;<=>?@[\\]_{|}";

    public static string Upper(string text) => string.Create(text.Length, text, static (buffer, source) =>
    {
        for (int i = 0; i < buffer.Length; i++)
        {
            int accent = source[i] < 'ΐ' ? -1 : Accented.IndexOf(source[i], StringComparison.Ordinal);
            buffer[i] = accent >= 0 ? Bare[accent] : Upper(source[i]);
        }
    });

    public static string Lower(string text) => string.Create(text.Length, text, static (buffer, source) =>
    {
        for (int i = 0; i < buffer.Length; i++)
            buffer[i] = Lower(source, i);
    });

    /// <summary>Capitals at the start of each word: behind whatever is not a letter.</summary>
    public static string Proper(string text) => string.Create(text.Length, text, static (buffer, source) =>
    {
        bool startsWord = true;
        for (int i = 0; i < buffer.Length; i++)
        {
            char c = source[i];
            buffer[i] = !startsWord ? Lower(source, i) : c == 'İ' ? 'I' : Upper(c);
            startsWord = !char.IsLetter(c);
        }
    });

    private static char Upper(char c) => c switch
    {
        // The micro sign is no Greek letter, the long s has no capital of its own, and Georgian
        // does without capitals. The Turkish i without a dot is an I.
        'µ' or 'ſ' or (>= 'ა' and <= 'ჿ') => c,
        'ı' => 'I',
        'ΐ' => 'Ϊ',
        'ΰ' => 'Ϋ',
        _ => char.ToUpperInvariant(c),
    };

    private static char Lower(string text, int index) => text[index] switch
    {
        'İ' => 'i',

        // At the end of a word the sigma has another shape.
        'Σ' when index + 1 == text.Length || WordEnds.Contains(text[index + 1], StringComparison.Ordinal) => 'ς',
        char c => char.ToLowerInvariant(c),
    };
}
