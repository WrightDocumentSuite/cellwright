namespace Cellwright.Xls.Reading;

/// <summary>
/// Reinterprets a number as the date or duration its format says it is. A spreadsheet has no
/// date type: a date is a number with a date format on it, so the format table is the only
/// thing that says one apart from the other.
/// </summary>
internal static class TemporalValue
{
    /// <summary>
    /// Wraps a serial number as a date, or leaves it a number when it does not name one. A file
    /// may perfectly well carry a negative number under a date format, and turning that into an
    /// exception would fail the load over a cell Excel shows as <c>######</c>.
    /// </summary>
    public static CellValue AsDate(double serial, ExcelDateSystem dateSystem) =>
        ExcelSerialDate.TryToDateTime(serial, dateSystem, out DateTime date)
            ? CellValue.DateTime(date, serial, dateSystem)
            : CellValue.Number(serial);

    /// <summary>Wraps a serial number as an elapsed duration, unless it is longer than a <see cref="TimeSpan"/> can be.</summary>
    public static CellValue AsDuration(double serial) =>
        ExcelSerialDate.TryToTimeSpan(serial, out TimeSpan duration)
            ? CellValue.TimeSpan(duration, serial)
            : CellValue.Number(serial);
}
