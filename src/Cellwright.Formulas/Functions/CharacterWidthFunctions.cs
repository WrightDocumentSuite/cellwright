using System.Globalization;
using System.Text;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>ASC</c> and <c>DBCS</c> (<c>JIS</c> in Japanese), which change characters that take a whole
/// square into ones that take half of it, and back. Excel does so only where the language has both,
/// and leaves the text alone everywhere else. The pairs are those of Windows.
/// </summary>
internal static class CharacterWidthFunctions
{
    private const char WideAscii = '\uFF01';
    private const char HalfKana = '\uFF61';
    private const char HalfVoiced = '\uFF9E';
    private const char HalfSemiVoiced = '\uFF9F';

    /// <summary>The wide forms of U+FF61 to U+FF9F.</summary>
    private const string WideKana =
        "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜";

    /// <summary>The signs outside the runs, each narrow one with its wide one.</summary>
    private const string Signs = " \u3000¢￠£￡¬￢¯￣¦￤¥￥₩￦";

    /// <summary>The runs of narrow Korean letters and the first wide one of each.</summary>
    private static readonly (char First, char Last, char Wide)[] Hangul =
    [
        ('\uFFA0', '\uFFA0', '\u3164'), ('\uFFA1', '\uFFBE', '\u3131'), ('\uFFC2', '\uFFC7', '\u314F'),
        ('\uFFCA', '\uFFCF', '\u3155'), ('\uFFD2', '\uFFD7', '\u315B'), ('\uFFDA', '\uFFDC', '\u3161'),
    ];

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("ASC", 1, 1, (c, a) => Change(c, a, Narrow));
        builder.Add("DBCS", 1, 1, (c, a) => Change(c, a, Widen));
    }

    private static FormulaValue Change(EvalContext context, ReadOnlySpan<FormulaValue> args, Func<string, string> change)
    {
        string text = Args.Text(context, args[0]);
        if (HasBothWidths(context.FormatCulture))
            text = change(text);
        return text.Length > SheetLimits.MaxCellTextLength ? FormulaValue.Error(ExcelError.Value) : FormulaValue.Text(text);
    }

    /// <summary>Whether the character set of a language has characters of two bytes: Chinese, Japanese and Korean have.</summary>
    private static bool HasBothWidths(CultureInfo culture) => culture.TextInfo.ANSICodePage is 932 or 936 or 949 or 950;

    private static string Narrow(string text)
    {
        var narrow = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            int kana = WideKana.IndexOf(c, StringComparison.Ordinal);
            if (kana >= 0)
                narrow.Append((char)(HalfKana + kana));
            else if (c is >= 'ァ' and <= 'ヺ' && c.ToString().Normalize(NormalizationForm.FormD) is { Length: 2 } parts &&
                WideKana.IndexOf(parts[0], StringComparison.Ordinal) is >= 0 and int plain)
            {
                // The marks that voice a syllable are characters of their own here.
                narrow.Append((char)(HalfKana + plain)).Append(parts[1] == '\u3099' ? HalfVoiced : HalfSemiVoiced);
            }
            else
                narrow.Append(NarrowSign(c));
        }

        return narrow.ToString();
    }

    private static char NarrowSign(char c)
    {
        if (c is >= WideAscii and <= '～')
            return (char)(c - WideAscii + '!');
        if (c is '‘' or '’')
            return '\'';
        if (c is '“' or '”')
            return '"';

        int sign = Signs.IndexOf(c, StringComparison.Ordinal);
        if (sign >= 0)
            return Signs[sign & ~1];
        foreach ((char first, char last, char wide) in Hangul)
        {
            if (c >= wide && c - wide <= last - first)
                return (char)(first + (c - wide));
        }

        return c;
    }

    private static string Widen(string text)
    {
        var wide = new StringBuilder(text.Length);
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c is < HalfKana or > HalfSemiVoiced)
            {
                wide.Append(WideSign(c));
                continue;
            }

            char kana = WideKana[c - HalfKana];
            char mark = i + 1 < text.Length ? text[i + 1] : '\0';
            string voiced = mark switch
            {
                HalfVoiced => $"{kana}\u3099".Normalize(NormalizationForm.FormC),
                HalfSemiVoiced => $"{kana}\u309A".Normalize(NormalizationForm.FormC),
                _ => "",
            };
            wide.Append(voiced.Length == 1 ? voiced[0] : kana);
            if (voiced.Length == 1)
                i++;
        }

        return wide.ToString();
    }

    private static char WideSign(char c)
    {
        if (c is >= '!' and <= '~')
            return (char)(c - '!' + WideAscii);

        int sign = Signs.IndexOf(c, StringComparison.Ordinal);
        if (sign >= 0)
            return Signs[sign | 1];
        foreach ((char first, char last, char wide) in Hangul)
        {
            if (c >= first && c <= last)
                return (char)(wide + (c - first));
        }

        return c;
    }
}
