using System.Globalization;
using System.Text;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// <c>CHAR</c> and <c>CODE</c>, which go by the character set of the machine and not by Unicode:
/// <c>CHAR(128)</c> is a euro sign, and <c>CODE</c> of anything outside the set is that of a
/// question mark.
/// </summary>
internal static class CharacterCodes
{
    private const int Western = 1252;

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("CHAR", 1, 1, Char);
        builder.Add("CODE", 1, 1, Code);
    }

    private static FormulaValue Char(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryInteger(context, args[0], out int code, out CellValue error, tooLarge: ExcelError.Value))
            return FormulaValue.Scalar(error);
        return code is < 1 or > 255
            ? FormulaValue.Error(ExcelError.Value)
            : FormulaValue.Text(SetOf(context.FormatCulture).GetString([(byte)code]));
    }

    private static FormulaValue Code(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]);
        if (text.Length == 0)
            return FormulaValue.Error(ExcelError.Value);

        // Two bytes, as the sets of East Asia have them, are one number.
        int code = 0;
        foreach (byte part in SetOf(context.FormatCulture).GetBytes(text, 0, 1))
            code = (code << 8) + part;
        return FormulaValue.Number(code);
    }

    /// <summary>
    /// The set Windows uses where a culture is at home. The provider is asked directly, since
    /// making its sets known to the whole process is not up to a library. A culture without a set
    /// has the page 0, which would be that of the machine.
    /// </summary>
    private static Encoding SetOf(CultureInfo culture)
    {
        int page = culture.TextInfo.ANSICodePage;
        return (page > 0 ? Find(page) : null) ?? Find(Western)!;

        static Encoding? Find(int page) => CodePagesEncodingProvider.Instance.GetEncoding(
            page, new EncoderReplacementFallback("?"), DecoderFallback.ReplacementFallback);
    }
}
