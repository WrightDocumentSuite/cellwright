using System.Collections.Frozen;

namespace Cellwright;

/// <summary>
/// The names that mean one of Excel's own functions when they stand in front of a bracket.
/// </summary>
/// <remarks>
/// A <c>LET</c> name or a <c>LAMBDA</c> parameter may share its name with a function, and Excel
/// settles the clash by position: in <c>LET(sum,5,SUM(A1:A3)+sum)</c> the call is the function
/// and the last word is the variable. Telling the two apart takes the list. Macro-sheet
/// commands such as <c>STEP</c>, <c>INPUT</c> and <c>RESULT</c> are left out of it on purpose: a
/// cell cannot call them, so there a variable of that name is the only thing meant.
/// </remarks>
internal static class WorksheetFunctions
{
    /// <summary>Whether a bare name in front of a bracket is a function and not a variable.</summary>
    public static bool Contains(string name) => Contains(name.AsSpan());

    /// <summary>Whether a bare name in front of a bracket is a function and not a variable.</summary>
    public static bool Contains(ReadOnlySpan<char> name) =>
        StandardNames.GetAlternateLookup<ReadOnlySpan<char>>().Contains(name) || FutureFunctions.NeedsPrefix(name);

    /// <summary>
    /// The functions a file names without a prefix: the worksheet part of <c>function-list</c>
    /// in MS-XLSX 2.2.2, and the four later ones that are spelled bare as well.
    /// </summary>
    private static readonly FrozenSet<string> StandardNames = new[]
    {
        "ABS", "ACCRINT", "ACCRINTM", "ACOS", "ACOSH", "ADDRESS", "AMORDEGRC", "AMORLINC", "AND", "AREAS",
        "ASC", "ASIN", "ASINH", "ATAN", "ATAN2", "ATANH", "AVEDEV", "AVERAGE", "AVERAGEA", "AVERAGEIF",
        "AVERAGEIFS", "BAHTTEXT", "BESSELI", "BESSELJ", "BESSELK", "BESSELY", "BETADIST", "BETAINV",
        "BIN2DEC", "BIN2HEX", "BIN2OCT", "BINOMDIST", "CEILING", "CELL", "CHAR", "CHIDIST", "CHIINV",
        "CHITEST", "CHOOSE", "CLEAN", "CODE", "COLUMN", "COLUMNS", "COMBIN", "COMPLEX", "CONCATENATE",
        "CONFIDENCE", "CONVERT", "CORREL", "COS", "COSH", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF",
        "COUNTIFS", "COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "COVAR",
        "CRITBINOM", "CUBEKPIMEMBER", "CUBEMEMBER", "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET",
        "CUBESETCOUNT", "CUBEVALUE", "CUMIPMT", "CUMPRINC", "DATE", "DATEDIF", "DATESTRING", "DATEVALUE",
        "DAVERAGE", "DAY", "DAYS360", "DB", "DBCS", "DCOUNT", "DCOUNTA", "DDB", "DEC2BIN", "DEC2HEX",
        "DEC2OCT", "DEGREES", "DELTA", "DEVSQ", "DGET", "DISC", "DMAX", "DMIN", "DOLLAR", "DOLLARDE",
        "DOLLARFR", "DPRODUCT", "DSTDEV", "DSTDEVP", "DSUM", "DURATION", "DVAR", "DVARP", "ECMA.CEILING",
        "EDATE", "EFFECT", "EOMONTH", "ERF", "ERFC", "ERROR.TYPE", "EVEN", "EXACT", "EXP", "EXPONDIST",
        "FACT", "FACTDOUBLE", "FALSE", "FDIST", "FIND", "FINDB", "FINV", "FISHER", "FISHERINV", "FIXED",
        "FLOOR", "FORECAST", "FREQUENCY", "FTEST", "FV", "FVSCHEDULE", "GAMMADIST", "GAMMAINV", "GAMMALN",
        "GCD", "GEOMEAN", "GESTEP", "GETPIVOTDATA", "GROWTH", "HARMEAN", "HEX2BIN", "HEX2DEC", "HEX2OCT",
        "HLOOKUP", "HOUR", "HYPERLINK", "HYPGEOMDIST", "IF", "IFERROR", "IMABS", "IMAGINARY", "IMARGUMENT",
        "IMCONJUGATE", "IMCOS", "IMDIV", "IMEXP", "IMLN", "IMLOG10", "IMLOG2", "IMPOWER", "IMPRODUCT",
        "IMREAL", "IMSIN", "IMSQRT", "IMSUB", "IMSUM", "INDEX", "INDIRECT", "INFO", "INT", "INTERCEPT",
        "INTRATE", "IPMT", "IRR", "ISBLANK", "ISERR", "ISERROR", "ISEVEN", "ISLOGICAL", "ISNA", "ISNONTEXT",
        "ISNUMBER", "ISO.CEILING", "ISODD", "ISPMT", "ISREF", "ISTEXT", "ISTHAIDIGIT", "KURT", "LARGE",
        "LCM", "LEFT", "LEFTB", "LEN", "LENB", "LINEST", "LN", "LOG", "LOG10", "LOGEST", "LOGINV",
        "LOGNORMDIST", "LOOKUP", "LOWER", "MATCH", "MAX", "MAXA", "MDETERM", "MDURATION", "MEDIAN", "MID",
        "MIDB", "MIN", "MINA", "MINUTE", "MINVERSE", "MIRR", "MMULT", "MOD", "MODE", "MONTH", "MROUND",
        "MULTINOMIAL", "N", "NA", "NEGBINOMDIST", "NETWORKDAYS", "NETWORKDAYS.INTL", "NOMINAL", "NORMDIST",
        "NORMINV", "NORMSDIST", "NORMSINV", "NOT", "NOW", "NPER", "NPV", "NUMBERSTRING", "OCT2BIN",
        "OCT2DEC", "OCT2HEX", "ODD", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD", "OFFSET", "OR",
        "PEARSON", "PERCENTILE", "PERCENTRANK", "PERMUT", "PHONETIC", "PI", "PMT", "POISSON", "POWER",
        "PPMT", "PRICE", "PRICEDISC", "PRICEMAT", "PROB", "PRODUCT", "PROPER", "PV", "QUARTILE", "QUOTIENT",
        "RADIANS", "RAND", "RANDBETWEEN", "RANK", "RATE", "RECEIVED", "REGISTER.ID", "REPLACE", "REPLACEB",
        "REPT", "RIGHT", "RIGHTB", "ROMAN", "ROUND", "ROUNDBAHTDOWN", "ROUNDBAHTUP", "ROUNDDOWN", "ROUNDUP",
        "ROW", "ROWS", "RSQ", "RTD", "SEARCH", "SEARCHB", "SECOND", "SERIESSUM", "SIGN", "SIN", "SINH",
        "SKEW", "SLN", "SLOPE", "SMALL", "SQRT", "SQRTPI", "STANDARDIZE", "STDEV", "STDEVA", "STDEVP",
        "STDEVPA", "STEYX", "SUBSTITUTE", "SUBTOTAL", "SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "SUMSQ",
        "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "SYD", "T", "TAN", "TANH", "TBILLEQ", "TBILLPRICE", "TBILLYIELD",
        "TDIST", "TEXT", "THAIDAYOFWEEK", "THAIDIGIT", "THAIMONTHOFYEAR", "THAINUMSOUND", "THAINUMSTRING",
        "THAISTRINGLENGTH", "THAIYEAR", "TIME", "TIMEVALUE", "TINV", "TODAY", "TRANSPOSE", "TREND", "TRIM",
        "TRIMMEAN", "TRUE", "TRUNC", "TTEST", "TYPE", "UPPER", "USDOLLAR", "VALUE", "VAR", "VARA", "VARP",
        "VARPA", "VDB", "VLOOKUP", "WEEKDAY", "WEEKNUM", "WEIBULL", "WORKDAY", "WORKDAY.INTL", "XIRR",
        "XNPV", "YEAR", "YEARFRAC", "YIELD", "YIELDDISC", "YIELDMAT", "ZTEST",
    }.ToFrozenSet(StringComparer.OrdinalIgnoreCase);
}
