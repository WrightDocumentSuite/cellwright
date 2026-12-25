using System.Globalization;
using System.Text;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// The functions that turn a number into a piece of text with a shape of its own: currency
/// (<c>DOLLAR</c>) and Roman numerals (<c>ROMAN</c>), and those that read such a text again.
/// </summary>
internal static class NumberTextFunctions
{
    /// <summary>Longer text <c>NUMBERVALUE</c> does not look at.</summary>
    private const int LongestNumber = 255;

    private static readonly NumberFormatInfo DollarFormat = new() { CurrencySymbol = "$" };

    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("DOLLAR", 1, 2, Dollar);
        builder.Add("USDOLLAR", 1, 2, Dollar);
        builder.Add("ROMAN", 1, 2, Roman);
        builder.Add("ARABIC", 1, 1, Arabic);
        builder.Add("NUMBERVALUE", 1, 3, NumberValue);
    }

    /// <summary>
    /// <c>NUMBERVALUE(text, [decimal_separator], [group_separator])</c> — reads a number written
    /// with separators of its own, by the rules of <c>VALUE</c> once they are gone. Blanks count
    /// for nothing wherever they stand, every percent sign at the end divides by a hundred, and no
    /// text at all is a zero. A comma as the only separator given leaves the point for the groups.
    /// </summary>
    private static FormulaValue NumberValue(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]);
        string point = args.Length > 1 ? Args.Text(context, args[1]) : ".";
        string comma = args.Length > 2 ? Args.Text(context, args[2]) : point.StartsWith(',') ? "." : ",";
        if (point.Length == 0 || comma.Length == 0 || point[0] == comma[0] || text.Length > LongestNumber)
            return FormulaValue.Error(ExcelError.Value);

        var plain = new StringBuilder(text.Length);
        bool isWhole = true;
        foreach (char c in text)
        {
            if (c is ' ' or '\t' or '\n' or '\r' || (isWhole && c == comma[0]))
                continue;

            isWhole &= c != point[0];
            plain.Append(c == point[0] ? '.' : c);
        }

        int length = plain.Length;
        while (length > 0 && plain[length - 1] == '%')
            length--;
        if (length == 0)
            return FormulaValue.Number(0);

        if (!NumberText.TryRead(plain.ToString(0, length), context.DateSystem, out double number))
            return FormulaValue.Error(ExcelError.Value);
        for (int i = length; i < plain.Length; i++)
            number *= 0.01;
        return FormulaValue.Number(Precision.Settle(number));
    }

    /// <summary>
    /// <c>DOLLAR(number, [decimals])</c> — the number as currency text, negatives in
    /// parentheses. The symbol is the dollar sign regardless of machine locale, like the rest
    /// of the culture-independent rendering.
    /// </summary>
    private static FormulaValue Dollar(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error))
        {
            // An intersected reference can itself contain the text returned by DOLLAR.
            // Accept this function's own currency format without changing VALUE or arithmetic.
            CellValue input = Operators.Dereference(args[0], context);
            if (!input.TryGetText(out string text) || !text.Contains('$') ||
                !double.TryParse(text, NumberStyles.Currency, DollarFormat, out number) || !double.IsFinite(number))
                return FormulaValue.Scalar(error);
        }

        double requested = 2;
        if (Args.IsGiven(args, 1) && !Args.TryNumber(context, args[1], out requested, out error))
            return FormulaValue.Scalar(error);

        int decimals = (int)Math.Truncate(requested);
        if (decimals > TextFunctions.MostDecimals)
            return FormulaValue.Error(ExcelError.Value);

        // Negative decimals round to the left of the point and print none.
        if (decimals < 0)
        {
            number = Args.Round(number, decimals);
            decimals = 0;
        }

        string digits = decimals > 0 ? "." + new string('0', decimals) : "";
        string code = $"$#,##0{digits};($#,##0{digits})";
        string shown = Cellwright.Styles.NumberFormatRenderer.Format(
            CellValue.Number(number), code, CultureInfo.InvariantCulture, context.DateSystem);
        return shown.Length > TextFunctions.LongestFormatted ? FormulaValue.Error(ExcelError.Value) : FormulaValue.Text(shown);
    }

    /// <summary>The letters of each form, largest first, subtractive pairs included.</summary>
    private static readonly (int Value, string Numeral)[][] RomanForms =
    [
        [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")],
        [(1000, "M"), (950, "LM"), (900, "CM"), (500, "D"), (450, "LD"), (400, "CD"), (100, "C"), (95, "VC"), (90, "XC"), (50, "L"), (45, "VL"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")],
        [(1000, "M"), (990, "XM"), (950, "LM"), (900, "CM"), (500, "D"), (490, "XD"), (450, "LD"), (400, "CD"), (100, "C"), (99, "IC"), (95, "VC"), (90, "XC"), (50, "L"), (49, "IL"), (45, "VL"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")],
        [(1000, "M"), (995, "VM"), (990, "XM"), (950, "LM"), (900, "CM"), (500, "D"), (495, "VD"), (490, "XD"), (450, "LD"), (400, "CD"), (100, "C"), (99, "IC"), (95, "VC"), (90, "XC"), (50, "L"), (49, "IL"), (45, "VL"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")],
        [(1000, "M"), (999, "IM"), (995, "VM"), (990, "XM"), (950, "LM"), (900, "CM"), (500, "D"), (499, "ID"), (495, "VD"), (490, "XD"), (450, "LD"), (400, "CD"), (100, "C"), (99, "IC"), (95, "VC"), (90, "XC"), (50, "L"), (49, "IL"), (45, "VL"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")],
    ];

    /// <summary>
    /// <c>ROMAN(number, [form])</c> — forms 0 to 4 allow progressively bolder subtractions:
    /// classic <c>CDXCIX</c> shortens step by step to <c>ID</c>. TRUE means classic and FALSE
    /// simplified, as in Excel. Zero is empty text; anything outside 0..3999 is refused.
    /// </summary>
    private static FormulaValue Roman(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double raw, out CellValue error))
            return FormulaValue.Scalar(error);

        int form = 0;
        if (args.Length > 1 && !args[1].IsBlank)
        {
            CellValue selector = Operators.Dereference(args[1], context);
            if (selector.IsBoolean)
                form = selector.GetBoolean() ? 0 : 4;
            else if (Args.TryInteger(context, args[1], out form, out error) is false)
                return FormulaValue.Scalar(error);
        }

        int number = (int)Math.Truncate(raw);
        if (number is < 0 or > 3999 || form is < 0 or > 4)
            return FormulaValue.Error(ExcelError.Value);

        var text = new StringBuilder();
        foreach ((int value, string numeral) in RomanForms[form])
        {
            while (number >= value)
            {
                text.Append(numeral);
                number -= value;
            }
        }

        return FormulaValue.Text(text.ToString());
    }

    /// <summary>
    /// <c>ARABIC(text)</c> — the inverse, accepting any of the forms ROMAN produces: a letter
    /// standing before a larger one subtracts.
    /// </summary>
    private static FormulaValue Arabic(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string text = Args.Text(context, args[0]).Trim();
        if (text.Length == 0)
            return FormulaValue.Number(0);

        bool negative = text.StartsWith('-');
        if (negative)
            text = text[1..];

        int total = 0;
        int previous = 0;
        for (int i = text.Length - 1; i >= 0; i--)
        {
            int value = char.ToUpperInvariant(text[i]) switch
            {
                'I' => 1,
                'V' => 5,
                'X' => 10,
                'L' => 50,
                'C' => 100,
                'D' => 500,
                'M' => 1000,
                _ => 0,
            };
            if (value == 0)
                return FormulaValue.Error(ExcelError.Value);

            total += value < previous ? -value : value;
            previous = Math.Max(previous, value);
        }

        return FormulaValue.Number(negative ? -total : total);
    }
}
