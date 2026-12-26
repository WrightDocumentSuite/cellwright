using System.Collections.Frozen;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// How a function takes its arguments and what comes out of it, as Excel answered for every
/// function when asked. The answers themselves are kept with the tests, which hold this table
/// to them.
/// </summary>
/// <remarks>
/// Whether a parameter takes a range as a whole cannot be told from what the function does:
/// <c>IMSUM</c> adds up a range, <c>IMDIV</c> goes through it cell by cell, and <c>EOMONTH</c>
/// refuses it. A handler does not have to care. It is called once per value where its parameter
/// is made for one, and sees a range or an array only where the table says it takes the whole.
/// </remarks>
internal sealed record FunctionSignature
{
    private static readonly FrozenDictionary<string, FunctionSignature> Table = Build();

    private static readonly FunctionSignature Default = new("V", ResultKind.Value);

    /// <summary>The letter of a single value that has to be a number, see <see cref="ReadsNumberAt"/>.</summary>
    private const char Number = 'N';

    /// <summary>The letter of a range in whose place a single value has to be a number.</summary>
    private const char Numbers = 'M';

    private readonly ParameterKind[] _leading;
    private readonly ParameterKind[] _repeated;

    /// <summary>Which of the leading parameters, and of all behind them, have to be numbers.</summary>
    private readonly bool[] _numbers;

    /// <summary>
    /// Reads a pattern: a letter per parameter, the last of which stands for every further
    /// argument; a group in brackets is repeated instead.
    /// </summary>
    private FunctionSignature(string pattern, ResultKind result, bool isModern = false)
    {
        int bracket = pattern.IndexOf('(', StringComparison.Ordinal);
        (string leading, string repeated) = bracket >= 0
            ? (pattern[..bracket], pattern[(bracket + 1)..^1])
            : (pattern[..^1], pattern[^1..]);

        _leading = [.. leading.Select(KindOf)];
        _repeated = [.. repeated.Select(KindOf)];
        _numbers = [.. leading.Append(repeated[0]).Select(static letter => letter is Number or Numbers)];
        Result = result;
        IsModern = isModern;
        HandsOnArguments = Array.IndexOf(_repeated, ParameterKind.Choice) >= 0;
    }

    /// <summary>
    /// Whether some single values are an error to the function before it looks at any of them:
    /// see <see cref="RefusalOf(in FormulaValue, int, int, int)"/>.
    /// </summary>
    public bool ChoosesValues { get; private init; }

    /// <summary>What comes out of the function.</summary>
    public ResultKind Result { get; }

    /// <summary>Whether the function returns arrays and came to Excel together with dynamic arrays or later.</summary>
    public bool IsModern { get; }

    /// <summary>
    /// Whether the function answers with one of its arguments. A blank cell handed on as an
    /// element of an array is a zero, as it is in any other cell a formula shows.
    /// </summary>
    public bool HandsOnArguments { get; }

    /// <summary>
    /// Whether the function answers with another range than the one it was given, so that for
    /// several positions at once it makes an array whose elements are ranges: <c>OFFSET</c>,
    /// <c>INDIRECT</c>, <c>TAKE</c>.
    /// </summary>
    public bool MovesReferences { get; private init; }

    /// <summary>What a function that takes an array as a whole makes of ranges among its elements.</summary>
    public RangeElements RangeElements { get; private init; }

    /// <summary>The references to several areas at once that the function works with.</summary>
    public SeveralAreas Areas { get; private init; }

    /// <summary>
    /// Whether the function came from the Analysis ToolPak. These read their arguments in a way
    /// of their own: a logical value is no number to them, and nothing in the place of an
    /// argument that has to be there is <c>#N/A</c> instead of a zero.
    /// </summary>
    public bool IsFromToolPak { get; private init; }

    /// <summary>
    /// The argument of a function from the ToolPak that has to be there and yet may be empty: the
    /// par value of <c>ACCRINT</c>.
    /// </summary>
    public int? MayBeEmptyAt { get; private init; }

    /// <summary>
    /// Whether the arguments are read strictly one after the other, so that text where a date
    /// belongs comes before an error written behind it: <c>EDATE("x",NA())</c> is <c>#VALUE!</c>.
    /// The handler then sees the errors among its arguments and has to return them. A few read
    /// from the last argument to the first: <c>DELTA("x",NA())</c> is <c>#N/A</c>.
    /// </summary>
    public bool ReadsInOrder { get; private init; }

    /// <summary>
    /// Whether the function computes with arrays of numbers. One cell in the place of an array
    /// is then the value in it, and nothing at all is <c>#VALUE!</c>: <c>SUMPRODUCT(E1)</c> with
    /// an empty <c>E1</c>, where <c>SUMPRODUCT(E1:E2)</c> is a zero.
    /// </summary>
    public bool ComputesWithArrays { get; private init; }

    /// <summary>
    /// Whether text in the place of a range has to read as a number, and is an error before any
    /// that a cell of an argument in front of it holds: <c>SUM(A1,"x")</c>.
    /// </summary>
    public bool ReadsNumbers { get; private init; }

    /// <summary>Whether the last argument holds the conditions of a database function, which stay a range in every call.</summary>
    public bool HasConditions { get; private init; }

    /// <summary>What the function answers when it is given several areas of one sheet and cannot work with them.</summary>
    private ExcelError Refusal { get; init; } = ExcelError.Value;

    /// <summary>
    /// The error that a function named in the place of a value is: <c>LEN(SUM)</c>. It is no value
    /// to look for either, but that only means that it is not found.
    /// </summary>
    public ExcelError RefusalOfFunction =>
        Refusal == ExcelError.NotAvailable ? ExcelError.NotAvailable : ExcelError.Value;

    /// <summary>The signature of a function by its canonical name.</summary>
    public static FunctionSignature Of(string name) => Table.GetValueOrDefault(name, Default);

    /// <summary>How the argument at a position is taken in a call with <paramref name="count"/> arguments.</summary>
    public ParameterKind KindAt(int index, int count)
    {
        if (index < _leading.Length)
            return _leading[index];
        if (_repeated.Length == 1)
            return _repeated[0];

        int place = (index - _leading.Length) % _repeated.Length;

        // SWITCH(x, value, result, …, otherwise): the odd one out at the end is a result.
        if (place == 0 && _leading.Length > 0 && index == count - 1 &&
            _repeated[^1] == ParameterKind.Choice)
        {
            return ParameterKind.Choice;
        }

        return _repeated[place];
    }

    /// <summary>
    /// Whether the argument at a position is read as a number or as a logical value before the
    /// function looks at the next one. Text that is neither is then an error in front of any that
    /// is written behind it: <c>MOD("x",NA())</c> is <c>#VALUE!</c>.
    /// </summary>
    public bool ReadsNumberAt(int index) => _numbers[Math.Min(index, _numbers.Length - 1)];

    /// <summary>
    /// The error that a reference to several areas is to the function, or <see langword="null"/>
    /// when it works with them or only hands them on.
    /// </summary>
    public ExcelError? RefusalOf(ReferenceValue reference, ParameterKind kind)
    {
        if (reference.Next is null || kind is ParameterKind.Choice or ParameterKind.Fallback or ParameterKind.Any)
            return null;
        if (Areas.HasFlag(reference.SpansSheets ? SeveralAreas.AcrossSheets : SeveralAreas.OfOneSheet))
            return null;
        if (!reference.SpansSheets)
            return Refusal;

        // A function made for ranges is given the sheets and refuses them. One that computes with
        // values never gets that far: several sheets are no reference to read a value from.
        return kind.TakesRangesApart() || kind is ParameterKind.Position or ParameterKind.Option or
            ParameterKind.Array or ParameterKind.Table
            ? ExcelError.Reference
            : ExcelError.Value;
    }

    /// <summary>
    /// The error that a single value is to the function in the place of an argument, or
    /// <see langword="null"/> when it is taken for what it is.
    /// </summary>
    /// <param name="value">The value, which a reference to one cell stands for as well.</param>
    /// <param name="index">The place of the argument.</param>
    /// <param name="count">How many arguments there are.</param>
    /// <param name="required">How many there have to be.</param>
    public ExcelError? RefusalOf(in FormulaValue value, int index, int count, int required)
    {
        ParameterKind kind = KindAt(index, count);
        CellValue scalar = value.AsScalar;
        if (IsFromToolPak)
        {
            if (value.IsOmitted)
                return index < required && index != MayBeEmptyAt ? ExcelError.NotAvailable : null;
            return kind == ParameterKind.Strict && scalar.IsBoolean ? ExcelError.Value : null;
        }

        bool isRefused = kind switch
        {
            ParameterKind.Array => ComputesWithArrays && scalar.IsBlank,
            ParameterKind.ArrayOrReference => scalar.IsBlank && !(value.IsOmitted && index >= required),
            ParameterKind.Reference => !value.IsOmitted,

            // One value is a table in which nothing is found, unless it is text that means nothing.
            ParameterKind.LookupTable or ParameterKind.Range =>
                (ReadsNumbers || kind == ParameterKind.LookupTable) && scalar.IsText &&
                Coercion.ParseNumber(scalar.GetText(), ExcelDateSystem.Date1900).IsError,
            _ => false,
        };
        return isRefused ? ExcelError.Value : null;
    }

    /// <summary>Works out once what is asked in every call.</summary>
    private FunctionSignature WithChoice() => this with
    {
        ChoosesValues = IsFromToolPak || ComputesWithArrays || ReadsNumbers ||
            _leading.Concat(_repeated).Any(static kind =>
                kind is ParameterKind.LookupTable or ParameterKind.ArrayOrReference or ParameterKind.Reference),
    };

    private static ParameterKind KindOf(char letter) => letter switch
    {
        'V' or Number => ParameterKind.Value,
        'S' => ParameterKind.Strict,
        'G' => ParameterKind.StrictFlag,
        'L' => ParameterKind.FirstCell,
        '1' => ParameterKind.Single,
        'P' => ParameterKind.Position,
        'O' => ParameterKind.Option,
        'C' => ParameterKind.Condition,
        'H' => ParameterKind.Choice,
        'W' => ParameterKind.Fallback,
        'R' or Numbers => ParameterKind.Range,
        'K' => ParameterKind.LookupTable,
        'A' => ParameterKind.Array,
        'B' => ParameterKind.ArrayOrReference,
        'F' => ParameterKind.Reference,
        'T' => ParameterKind.Table,
        'Y' => ParameterKind.Any,
        _ => throw new ArgumentOutOfRangeException(nameof(letter), letter, "No parameter kind has this letter."),
    };

    private static FrozenDictionary<string, FunctionSignature> Build()
    {
        var table = new Dictionary<string, FunctionSignature>(StringComparer.OrdinalIgnoreCase);

        // Functions not named here take single values throughout. Some of those that are named the
        // library does not compute, but it writes formulas with them to files.
        AddToolPak("S",
            "ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY BIN2DEC BIN2HEX BIN2OCT COMPLEX " +
            "CONVERT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC DEC2BIN DEC2HEX DEC2OCT " +
            "DELTA DISC DOLLARDE DOLLARFR DURATION EDATE EFFECT EOMONTH ERF ERF.PRECISE ERFC ERFC.PRECISE FACTDOUBLE " +
            "GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 " +
            "IMLOG2 IMPOWER IMREAL IMSIN IMSQRT IMSUB IMTAN INTRATE ISEVEN ISODD MDURATION MROUND NOMINAL OCT2BIN " +
            "OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT QUOTIENT RANDBETWEEN " +
            "RECEIVED SQRTPI TBILLEQ TBILLPRICE TBILLYIELD WEEKNUM YEARFRAC YIELD YIELDDISC YIELDMAT");
        AddToolPak("SSSSSSSG", "ACCRINT");
        AddToolPak("SR", "FVSCHEDULE XNPV");
        AddToolPak("SSR", "NETWORKDAYS WORKDAY");
        AddToolPak("SSVR", "NETWORKDAYS.INTL WORKDAY.INTL");
        AddToolPak("SSSR", "SERIESSUM");
        AddToolPak("RRS", "XIRR");
        AddToolPak("R", "GCD IMPRODUCT IMSUM LCM MULTINOMIAL");
        Mark("ACCRINT", static signature => signature with { MayBeEmptyAt = 4 });
        Mark("ACCRINTM", static signature => signature with { MayBeEmptyAt = 3 });

        Add("N", ResultKind.Value,
            "ATAN2 BASE BETA.DIST BETA.INV BETADIST BETAINV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BINOMDIST BITAND " +
            "BITLSHIFT BITOR BITRSHIFT BITXOR CEILING CEILING.MATH COMBINA PDURATION PERMUTATIONA RRI " +
            "CEILING.PRECISE CHIDIST CHIINV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT COMBIN CONFIDENCE " +
            "CONFIDENCE.NORM CONFIDENCE.T CRITBINOM DATE DATEDIF DAYS360 DB DDB DOLLAR EXPON.DIST EXPONDIST F.DIST " +
            "F.DIST.RT F.INV F.INV.RT FDIST FINV FIXED FLOOR FLOOR.MATH FLOOR.PRECISE FV GAMMA.DIST GAMMA.INV " +
            "GAMMADIST GAMMAINV HYPGEOM.DIST HYPGEOMDIST IPMT ISO.CEILING ISPMT LOG LOGINV LOGNORM.DIST LOGNORM.INV " +
            "LOGNORMDIST MOD NEGBINOM.DIST NEGBINOMDIST NORM.DIST NORM.INV NORM.S.DIST NORMDIST NORMINV NPER PERMUT " +
            "PMT POISSON POISSON.DIST POWER PPMT PV RATE ROMAN ROUND ROUNDDOWN ROUNDUP SLN STANDARDIZE SYD T.DIST " +
            "T.DIST.2T T.DIST.RT T.INV T.INV.2T TDIST TIME TINV TRUNC VDB WEEKDAY WEIBULL WEIBULL.DIST");
        Add("NNNNV", ResultKind.Value, "ADDRESS");
        Add("VN", ResultKind.Value, "MID");
        Add("VNNV", ResultKind.Value, "REPLACE");

        Add("S", ResultKind.Value, "IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH");
        Add("SSV", ResultKind.Value, "GETPIVOTDATA");
        Add("R", ResultKind.Value,
            "AND AVEDEV AVERAGE AVERAGEA CONCAT COUNT COUNTA DEVSQ GEOMEAN HARMEAN ISREF KURT MAX MAXA MEDIAN MIN MINA " +
            "OR PERCENTOF PRODUCT SHEET SINGLE SKEW SKEW.P STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA SUM SUMSQ VAR VAR.P VAR.S " +
            "VARA VARP VARPA XOR ISOMITTED");
        Add("RV", ResultKind.Value,
            "LARGE PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC QUARTILE " +
            "QUARTILE.EXC QUARTILE.INC SMALL TRIMMEAN Z.TEST ZTEST");
        Add("VR", ResultKind.Value, "CUBEVALUE");
        Add("NM", ResultKind.Value, "NPV");
        Add("RVR", ResultKind.Value, "TEXTJOIN");
        Add("VRL", ResultKind.Value, "MATCH");
        Add("VRV", ResultKind.Value, "CUBEMEMBER CUBESET TEXTAFTER TEXTBEFORE");

        Add("F", ResultKind.Value, "AREAS COUNTBLANK PHONETIC");
        Add("FV", ResultKind.Value, "COUNTIF");
        Add("(FV)", ResultKind.Value, "COUNTIFS");
        Add("FVF", ResultKind.Value, "AVERAGEIF SUMIF");
        Add("F(FV)", ResultKind.Value, "AVERAGEIFS MAXIFS MINIFS SUMIFS");
        Add("VFV", ResultKind.Value, "RANK RANK.AVG RANK.EQ");
        Add("VF", ResultKind.Value, "SUBTOTAL");
        const string OfDatabases = "DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP";
        Add("FSL", ResultKind.Value, OfDatabases);
        Mark(OfDatabases, static signature => signature with { HasConditions = true });

        Add("A", ResultKind.Value,
            "CHISQ.TEST CHITEST CORREL COVAR COVARIANCE.P COVARIANCE.S F.TEST FTEST INTERCEPT MDETERM MODE MODE.SNGL " +
            "PEARSON RSQ SLOPE STEYX SUMPRODUCT SUMX2MY2 SUMX2PY2 SUMXMY2");
        Add("AV", ResultKind.Value, "ARRAYTOTEXT");
        Add("NA", ResultKind.Value, "FORECAST FORECAST.LINEAR");
        Add("AAV", ResultKind.Value, "PROB T.TEST TTEST");
        Add("B", ResultKind.Value, "COLUMNS ROWS SHEETS");
        Add("BV", ResultKind.Value, "IRR");
        Add("BN", ResultKind.Value, "MIRR");
        Add("BBV", ResultKind.Value, "FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT");
        Add("VBBV", ResultKind.Value, "FORECAST.ETS FORECAST.ETS.CONFINT");
        Add("VB", ResultKind.Value, "LOOKUP");
        Add("VBV", ResultKind.Value, "XMATCH");
        Add("VVBL", ResultKind.Value, "AGGREGATE");
        Add("1KP1", ResultKind.Value, "HLOOKUP VLOOKUP");
        Add("1", ResultKind.Value, "FILTERXML");

        Add("L", ResultKind.Value, "N T");
        Add("Y", ResultKind.Value, "TYPE");

        Add("F", ResultKind.Position, "COLUMN ROW");
        Add("1F", ResultKind.Position, "CELL");
        Add("F", ResultKind.Property, "FORMULATEXT ISFORMULA");
        Add("1T", ResultKind.Property, "HYPERLINK");
        Add("C(H)", ResultKind.Property, "IFERROR IFNA");
        Add("C(H)", ResultKind.Reference, "CHOOSE IF");
        Add("(CH)", ResultKind.Reference, "IFS");
        Add("C(CH)", ResultKind.Reference, "SWITCH");
        Add("B1", ResultKind.Reference, "INDEX");
        Add("FV", ResultKind.Reference, "OFFSET");
        Add("V", ResultKind.Reference, "INDIRECT");
        Add("BVV", ResultKind.Reference, "TRIMRANGE", isModern: true);
        Add("F", ResultKind.Reference, "_TRO_ALL _TRO_LEADING _TRO_TRAILING", isModern: true);

        Add("A", ResultKind.Array, "MINVERSE MMULT MODE.MULT");
        Add("B", ResultKind.Array, "FREQUENCY");
        Add("1", ResultKind.Array, "MUNIT");
        Add("T", ResultKind.Array, "TRANSPOSE");
        Add("BBO", ResultKind.Array, "LINEST LOGEST");
        Add("BBBO", ResultKind.Array, "GROWTH TREND");
        Add("1BBW1", ResultKind.Array, "XLOOKUP");
        Add("R", ResultKind.Array, "FIELDVALUE _FV");

        Add("1", ResultKind.Array, "RANDARRAY SEQUENCE", isModern: true);
        Add("A1", ResultKind.Array, "UNIQUE", isModern: true);
        Add("AAA1", ResultKind.Array, "SORT", isModern: true);
        Add("A(A1)", ResultKind.Array, "SORTBY", isModern: true);
        Add("BBT", ResultKind.Array, "FILTER", isModern: true);
        Add("A", ResultKind.Array, "HSTACK VSTACK", isModern: true);
        Add("AR", ResultKind.Array, "CHOOSECOLS CHOOSEROWS", isModern: true);
        Add("AV", ResultKind.Array, "DROP TAKE TOCOL TOROW WRAPCOLS WRAPROWS", isModern: true);
        Add("AVVR", ResultKind.Array, "EXPAND", isModern: true);
        Add("VRRVVR", ResultKind.Array, "TEXTSPLIT", isModern: true);
        Add("V", ResultKind.Array, "REGEXEXTRACT", isModern: true);
        Add("AARVVAAV", ResultKind.Array, "GROUPBY", isModern: true);
        Add("AAARVVAVAAV", ResultKind.Array, "PIVOTBY", isModern: true);
        Add("R", ResultKind.Array, "MAP", isModern: true);

        // Of several functions each is run by itself and leaves its first value:
        // BYROW(A1:C9,HSTACK(SUM,MAX)) is the sum and the maximum of the first row.
        Add("RV", ResultKind.Array, "BYCOL BYROW", isModern: true);
        Add("RRV", ResultKind.Array, "REDUCE SCAN", isModern: true);
        Add("VVR", ResultKind.Array, "MAKEARRAY", isModern: true);

        Mark("DROP INDIRECT OFFSET TAKE TRIMRANGE", static signature => signature with { MovesReferences = true });
        Mark(
            "CHISQ.TEST CHITEST CORREL COVAR COVARIANCE.P COVARIANCE.S F.TEST FORECAST FORECAST.LINEAR FTEST INTERCEPT " +
            "MDETERM MINVERSE MMULT MODE MODE.MULT MODE.SNGL PEARSON PROB RSQ SLOPE STEYX SUMPRODUCT SUMX2MY2 SUMX2PY2 " +
            "SUMXMY2 T.TEST TTEST",
            static signature => signature with { ComputesWithArrays = true });
        Mark(
            "AVEDEV AVERAGE AVERAGEA DEVSQ GEOMEAN HARMEAN KURT LARGE MATCH MAX MAXA MEDIAN MIN MINA PERCENTILE " +
            "PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC PRODUCT QUARTILE QUARTILE.EXC " +
            "QUARTILE.INC SKEW SKEW.P SMALL STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA SUM SUMSQ TRIMMEAN VAR VAR.P " +
            "VAR.S VARA VARP VARPA Z.TEST ZTEST",
            static signature => signature with { ReadsNumbers = true });

        Mark(
            "AVEDEV AVERAGE AVERAGEA DEVSQ FREQUENCY GEOMEAN MAX MAXA MIN MINA NPV PERCENTOF PRODUCT STDEV STDEV.P STDEV.S " +
            "STDEVA STDEVP STDEVPA SUM SUMSQ VAR VAR.P VAR.S VARA VARP VARPA Z.TEST ZTEST",
            static signature => signature with { RangeElements = RangeElements.FirstCells });
        Mark("SUMPRODUCT", static signature => signature with { RangeElements = RangeElements.Nothing });
        Mark("AND OR XOR", static signature => signature with { RangeElements = RangeElements.NotAvailable });

        Mark(
            "AND AVEDEV AVERAGE AVERAGEA COUNT COUNTA DEVSQ FREQUENCY GEOMEAN HARMEAN KURT LARGE MAX MAXA MEDIAN MIN " +
            "MINA MIRR NPV OR PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC " +
            "PRODUCT QUARTILE QUARTILE.EXC QUARTILE.INC RANK RANK.AVG RANK.EQ SKEW SKEW.P SMALL STDEV STDEV.P STDEV.S " +
            "SHEET SHEETS SINGLE STDEVA STDEVP STDEVPA SUM SUMSQ TRIMMEAN VAR VAR.P VAR.S VARA VARP VARPA XOR Z.TEST ZTEST " +
            "HSTACK TOCOL TOROW VSTACK",
            static signature => signature with { Areas = SeveralAreas.Any });
        Mark(
            "AGGREGATE AREAS CELL FORMULATEXT INDEX IRR ISFORMULA ISREF N SUBTOTAL T",
            static signature => signature with { Areas = SeveralAreas.OfOneSheet });
        Mark("CONCAT TEXTJOIN", static signature => signature with { Areas = SeveralAreas.AcrossSheets });

        Mark(
            "CHOOSECOLS CHOOSEROWS COLUMN COLUMNS DROP FILTER GROWTH LINEST LOGEST ROW ROWS TAKE TREND",
            static signature => signature with { Refusal = ExcelError.Reference });
        Mark(
            "HLOOKUP LOOKUP MATCH VLOOKUP XLOOKUP XMATCH",
            static signature => signature with { Refusal = ExcelError.NotAvailable });
        return table.ToFrozenDictionary(
            static entry => entry.Key, static entry => entry.Value.WithChoice(), StringComparer.OrdinalIgnoreCase);

        void Add(string pattern, ResultKind result, string names, bool isModern = false)
        {
            var signature = new FunctionSignature(pattern, result, isModern);
            foreach (string name in names.Split(' '))
                table.Add(name, signature);
        }

        void AddToolPak(string pattern, string names)
        {
            Add(pattern, ResultKind.Value, names);
            Mark(names, static signature => signature with { IsFromToolPak = true, ReadsInOrder = true });
        }

        void Mark(string names, Func<FunctionSignature, FunctionSignature> mark)
        {
            foreach (string name in names.Split(' '))
                table[name] = mark(table[name]);
        }
    }
}
