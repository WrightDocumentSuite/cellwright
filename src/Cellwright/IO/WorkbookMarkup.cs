namespace Cellwright.IO;

/// <summary>
/// The parts of <c>workbook.xml</c> that the model does not represent, split into the slots
/// the schema defines rather than kept as one blob: the elements we do generate
/// (<c>workbookPr</c>, <c>sheets</c>, <c>definedNames</c>, <c>calcPr</c>) sit between them.
/// </summary>
internal sealed class WorkbookMarkup
{
    /// <summary>Extra attributes of the root element, e.g. <c>mc:Ignorable</c> and namespace declarations.</summary>
    public List<KeyValuePair<string, string>>? RootAttributes { get; set; }

    /// <summary>Attributes of <c>workbookPr</c> other than <c>date1904</c>, which the model owns.</summary>
    public List<KeyValuePair<string, string>>? WorkbookProperties { get; set; }

    /// <summary>Attributes of <c>calcPr</c> other than <c>fullCalcOnLoad</c>, which the model owns.</summary>
    public List<KeyValuePair<string, string>>? CalculationProperties { get; set; }

    /// <summary><c>fileVersion</c>, <c>fileSharing</c> — everything preceding <c>workbookPr</c>.</summary>
    public string? BeforeProperties { get; set; }

    /// <summary>
    /// What follows <c>workbookPr</c> and precedes <c>workbookProtection</c>: the
    /// <c>mc:AlternateContent</c> holding the file's last path and the <c>xr:revisionPtr</c>
    /// every recent Excel writes. Excel refuses a workbook that has them anywhere later.
    /// </summary>
    public string? AfterProperties { get; set; }

    /// <summary><c>bookViews</c> and anything else between the protection and <c>sheets</c>.</summary>
    public string? BeforeSheets { get; set; }

    /// <summary><c>functionGroups</c>, <c>externalReferences</c> — between <c>sheets</c> and <c>definedNames</c>.</summary>
    public string? BeforeDefinedNames { get; set; }

    /// <summary><c>oleSize</c>, <c>customWorkbookViews</c>, <c>pivotCaches</c>, <c>extLst</c> and friends.</summary>
    public string? AfterCalculationProperties { get; set; }
}
