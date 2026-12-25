namespace Cellwright.Formulas;

/// <summary>
/// A criterion of <c>SUMIF</c> and friends. Text criteria may embed a comparison operator
/// (<c>"&gt;=10"</c>), and plain text may use wildcards; everything else compares for equality.
/// </summary>
/// <remarks>
/// Only values of the operand's own type satisfy a criterion, with one exception that works in
/// one direction: <c>1</c> also finds the text <c>1.0</c>, and yet <c>"&lt;&gt;1"</c> counts it.
/// An empty cell is no number to any of them, so neither <c>0</c> nor <c>"&lt;1"</c> finds one.
/// Numbers are compared as the operators do it, by fifteen digits.
/// </remarks>
internal readonly struct Criterion
{
    private readonly Test _test;
    private readonly CellValue _operand;
    private readonly double _number;
    private readonly bool _isPattern;
    private readonly ExcelDateSystem _dateSystem;

    private Criterion(Test test, CellValue operand, ExcelDateSystem dateSystem)
    {
        _test = test;
        _operand = operand;
        _dateSystem = dateSystem;
        _number = IsNumeric(operand) ? operand.ToSerialNumber(dateSystem) : double.NaN;
        _isPattern = test is Test.Equal or Test.NotEqual && operand.IsText && Wildcard.IsCriterionPattern(operand.GetText());
    }

    private enum Test : byte
    {
        Equal,
        NotEqual,
        Less,
        LessOrEqual,
        Greater,
        GreaterOrEqual,

        /// <summary><c>""</c>: an empty cell or empty text.</summary>
        Empty,

        /// <summary><c>"="</c>: an empty cell, but not one whose formula returned empty text.</summary>
        EmptyCell,

        /// <summary><c>"&lt;&gt;"</c>: anything but an empty cell.</summary>
        NotEmptyCell,

        /// <summary>A comparison with nothing to compare to, such as <c>"&gt;"</c>.</summary>
        Nothing,
    }

    /// <summary>Interprets a criterion value. An empty cell stands for a zero, unlike empty text.</summary>
    /// <param name="value">What was given as the criterion.</param>
    /// <param name="dateSystem">The date system numbers are read under.</param>
    /// <param name="findsBeginnings">
    /// Whether text without an operator also finds longer text that begins with it, the way the
    /// conditions of <c>DSUM</c> and its kin do: <c>Al</c> finds Alpha, and only <c>=Al</c> does not.
    /// </param>
    public static Criterion Parse(in CellValue value, ExcelDateSystem dateSystem, bool findsBeginnings = false)
    {
        if (value.IsBlank)
            return new Criterion(Test.Equal, CellValue.Number(0), dateSystem);
        if (!value.IsText)
            return new Criterion(Test.Equal, value, dateSystem);

        string text = value.GetText();
        (Test test, int skip) = text switch
        {
            "" => (Test.Empty, 0),
            "=" => (Test.EmptyCell, 1),
            "<>" => (Test.NotEmptyCell, 2),
            "<" or ">" or "<=" or ">=" => (Test.Nothing, text.Length),
            ['>', '=', ..] => (Test.GreaterOrEqual, 2),
            ['<', '=', ..] => (Test.LessOrEqual, 2),
            ['<', '>', ..] => (Test.NotEqual, 2),
            ['>', ..] => (Test.Greater, 1),
            ['<', ..] => (Test.Less, 1),
            ['=', ..] => (Test.Equal, 1),
            _ => (Test.Equal, 0),
        };
        CellValue operand = ParseOperand(text[skip..], dateSystem);
        return findsBeginnings && skip == 0 && operand.IsText
            ? new Criterion(Test.Equal, CellValue.Text(text + "*"), dateSystem)
            : new Criterion(test, operand, dateSystem);
    }

    /// <summary>Whether a value satisfies the criterion.</summary>
    public bool Matches(in CellValue value)
    {
        switch (_test)
        {
            case Test.Equal:
                return IsEqual(value) || (value.IsText && !double.IsNaN(_number) &&
                    Coercion.ParseNumber(value.GetText(), _dateSystem) is { IsNumber: true } number &&
                    Coercion.CompareNumbers(number.GetNumber(), _number) == 0);

            case Test.NotEqual:
                return !IsEqual(value);

            case Test.Empty:
                return value.IsBlank || (value.IsText && value.GetText().Length == 0);

            case Test.EmptyCell:
                return value.IsBlank;

            case Test.NotEmptyCell:
                return !value.IsBlank;

            case Test.Nothing:
                return false;
        }

        if (!LookupSearch.AreAlike(value, _operand))
            return false;

        int order = double.IsNaN(_number)
            ? LookupSearch.Compare(value, _operand, _dateSystem)
            : Coercion.CompareNumbers(value.ToSerialNumber(_dateSystem), _number);
        return _test switch
        {
            Test.Less => order < 0,
            Test.LessOrEqual => order <= 0,
            Test.Greater => order > 0,
            _ => order >= 0,
        };
    }

    private bool IsEqual(in CellValue value)
    {
        if (IsNumeric(value))
            return !double.IsNaN(_number) && Coercion.CompareNumbers(value.ToSerialNumber(_dateSystem), _number) == 0;
        if (_isPattern)
            return value.IsText && Wildcard.IsMatch(value.GetText(), _operand.GetText());
        return LookupSearch.AreEqual(value, _operand, _dateSystem);
    }

    private static bool IsNumeric(in CellValue value) => value.IsNumber || value.IsDateTime || value.IsTimeSpan;

    private static CellValue ParseOperand(string text, ExcelDateSystem dateSystem)
    {
        if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
            return CellValue.Boolean(true);
        if (text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
            return CellValue.Boolean(false);
        if (text.StartsWith('#') && ExcelErrorText.TryParse(text, out ExcelError error))
            return CellValue.Error(error);

        // An amount with its currency is found as text only, though arithmetic reads it.
        if (text.AsSpan().ContainsAny('$', '€'))
            return CellValue.Text(text);

        CellValue number = Coercion.ParseNumber(text, dateSystem);
        return number.IsError ? CellValue.Text(text) : number;
    }
}
