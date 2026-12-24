using System.Collections.Frozen;

namespace Cellwright.Xls.Formulas;

/// <summary>
/// The functions of the Analysis ToolPak by the names a localized Excel stores them under.
/// </summary>
/// <remarks>
/// To the old format these functions belong to an add-in, and a file calls them by name. The name
/// is the one they have in the language of the Excel that saved the file, so a workbook from a
/// Russian Excel says <c>ДАТАМЕС</c> where an English one says <c>EDATE</c>. The Russian names were
/// read out of files Excel had saved. A name that is in none of the lists is left as it is.
/// </remarks>
internal static class AddInFunctions
{
    private static readonly FrozenDictionary<string, string> Names = new (string Local, string English)[]
    {
        ("НАКОПДОХОД", "ACCRINT"), ("НАКОПДОХОДПОГАШ", "ACCRINTM"), ("АМОРУМ", "AMORDEGRC"),
        ("АМОРУВ", "AMORLINC"), ("БЕССЕЛЬ.I", "BESSELI"), ("БЕССЕЛЬ.J", "BESSELJ"), ("БЕССЕЛЬ.K", "BESSELK"),
        ("БЕССЕЛЬ.Y", "BESSELY"), ("ДВ.В.ДЕС", "BIN2DEC"), ("ДВ.В.ШЕСТН", "BIN2HEX"), ("ДВ.В.ВОСЬМ", "BIN2OCT"),
        ("КОМПЛЕКСН", "COMPLEX"), ("ПРЕОБР", "CONVERT"), ("ДНЕЙКУПОНДО", "COUPDAYBS"),
        ("ДНЕЙКУПОН", "COUPDAYS"), ("ДНЕЙКУПОНПОСЛЕ", "COUPDAYSNC"), ("ДАТАКУПОНПОСЛЕ", "COUPNCD"),
        ("ЧИСЛКУПОН", "COUPNUM"), ("ДАТАКУПОНДО", "COUPPCD"), ("ОБЩПЛАТ", "CUMIPMT"), ("ОБЩДОХОД", "CUMPRINC"),
        ("ДЕС.В.ДВ", "DEC2BIN"), ("ДЕС.В.ШЕСТН", "DEC2HEX"), ("ДЕС.В.ВОСЬМ", "DEC2OCT"), ("ДЕЛЬТА", "DELTA"),
        ("СКИДКА", "DISC"), ("РУБЛЬ.ДЕС", "DOLLARDE"), ("РУБЛЬ.ДРОБЬ", "DOLLARFR"), ("ДЛИТ", "DURATION"),
        ("ДАТАМЕС", "EDATE"), ("ЭФФЕКТ", "EFFECT"), ("КОНМЕСЯЦА", "EOMONTH"), ("ФОШ", "ERF"), ("ДФОШ", "ERFC"),
        ("ДВФАКТР", "FACTDOUBLE"), ("БЗРАСПИС", "FVSCHEDULE"), ("НОД", "GCD"), ("ПОРОГ", "GESTEP"),
        ("ШЕСТН.В.ДВ", "HEX2BIN"), ("ШЕСТН.В.ДЕС", "HEX2DEC"), ("ШЕСТН.В.ВОСЬМ", "HEX2OCT"),
        ("МНИМ.ABS", "IMABS"), ("МНИМ.ЧАСТЬ", "IMAGINARY"), ("МНИМ.АРГУМЕНТ", "IMARGUMENT"),
        ("МНИМ.СОПРЯЖ", "IMCONJUGATE"), ("МНИМ.COS", "IMCOS"), ("МНИМ.ДЕЛ", "IMDIV"), ("МНИМ.EXP", "IMEXP"),
        ("МНИМ.LN", "IMLN"), ("МНИМ.LOG10", "IMLOG10"), ("МНИМ.LOG2", "IMLOG2"), ("МНИМ.СТЕПЕНЬ", "IMPOWER"),
        ("МНИМ.ПРОИЗВЕД", "IMPRODUCT"), ("МНИМ.ВЕЩ", "IMREAL"), ("МНИМ.SIN", "IMSIN"),
        ("МНИМ.КОРЕНЬ", "IMSQRT"), ("МНИМ.РАЗН", "IMSUB"), ("МНИМ.СУММ", "IMSUM"), ("ИНОРМА", "INTRATE"),
        ("ЕЧЁТН", "ISEVEN"), ("ЕНЕЧЁТ", "ISODD"), ("НОК", "LCM"), ("МДЛИТ", "MDURATION"), ("ОКРУГЛТ", "MROUND"),
        ("МУЛЬТИНОМ", "MULTINOMIAL"), ("ЧИСТРАБДНИ", "NETWORKDAYS"), ("НОМИНАЛ", "NOMINAL"),
        ("ВОСЬМ.В.ДВ", "OCT2BIN"), ("ВОСЬМ.В.ДЕС", "OCT2DEC"), ("ВОСЬМ.В.ШЕСТН", "OCT2HEX"),
        ("ЦЕНАПЕРВНЕРЕГ", "ODDFPRICE"), ("ДОХОДПЕРВНЕРЕГ", "ODDFYIELD"), ("ЦЕНАПОСЛНЕРЕГ", "ODDLPRICE"),
        ("ДОХОДПОСЛНЕРЕГ", "ODDLYIELD"), ("ЦЕНА", "PRICE"), ("ЦЕНАСКИДКА", "PRICEDISC"),
        ("ЦЕНАПОГАШ", "PRICEMAT"), ("ЧАСТНОЕ", "QUOTIENT"), ("СЛУЧМЕЖДУ", "RANDBETWEEN"),
        ("ПОЛУЧЕНО", "RECEIVED"), ("РЯД.СУММ", "SERIESSUM"), ("КОРЕНЬПИ", "SQRTPI"), ("РАВНОКЧЕК", "TBILLEQ"),
        ("ЦЕНАКЧЕК", "TBILLPRICE"), ("ДОХОДКЧЕК", "TBILLYIELD"), ("НОМНЕДЕЛИ", "WEEKNUM"),
        ("РАБДЕНЬ", "WORKDAY"), ("ЧИСТВНДОХ", "XIRR"), ("ЧИСТНЗ", "XNPV"), ("ДОЛЯГОДА", "YEARFRAC"),
        ("ДОХОД", "YIELD"), ("ДОХОДСКИДКА", "YIELDDISC"), ("ДОХОДПОГАШ", "YIELDMAT"),
    }.ToFrozenDictionary(static pair => Folded(pair.Local), static pair => pair.English, StringComparer.OrdinalIgnoreCase);

    /// <summary>The English name of a function, or the name as it is.</summary>
    public static string Translate(string name) => Names.GetValueOrDefault(Folded(name), name);

    /// <summary>Older editions spell <c>ЕЧЁТН</c> and <c>ЕНЕЧЁТ</c> without the dots.</summary>
    private static string Folded(string name) => name.Replace('Ё', 'Е').Replace('ё', 'е');
}
