namespace Cellwright;

/// <summary>
/// How wide columns are on a screen of 96 pixels per inch, from the widths a file states.
/// </summary>
/// <remarks>
/// A file counts a width in digits of the workbook's standard font, with the room at the sides of the
/// cell counted in: the "8.43" Excel shows for a column of 64 pixels stands in the file as 9.14.
/// </remarks>
internal static class ColumnWidths
{
    /// <summary>
    /// How many pixels a digit is wide under Calibri 11 and Arial 10, one of which is the standard font
    /// of nearly every workbook. It serves where there is no font to ask.
    /// </summary>
    public const int UsualDigit = 7;

    /// <summary>The columns of a sheet that says nothing about them, in digits without the room at the sides.</summary>
    private const int UsualCount = 8;

    /// <summary>The width of a column in pixels (ISO/IEC 29500-1 §18.3.1.13).</summary>
    /// <param name="width">The width a file states.</param>
    /// <param name="digit">How wide the standard font draws a digit, in pixels.</param>
    public static int Pixels(double width, int digit) =>
        (int)Math.Truncate(((width * 256) + Math.Truncate(128.0 / digit)) / 256 * digit);

    /// <summary>The width of a column that states none, as a file would state it.</summary>
    /// <param name="sheet">The sheet, which may state one for all its columns.</param>
    /// <param name="digit">How wide the standard font draws a digit, in pixels.</param>
    /// <remarks>
    /// Without one for all it is so many digits and the room at the sides, made up to a multiple of
    /// eight pixels: 64 under Calibri 11.
    /// </remarks>
    public static double Default(Worksheet sheet, int digit)
    {
        if (sheet.DefaultColumnWidth is double stated and >= 0)
            return Math.Min(stated, SheetLimits.MaxColumnWidth);

        int sides = (2 * ((digit + 3) / 4)) + 1;
        int count = Math.Clamp(sheet.BaseColumnWidth ?? UsualCount, 0, (int)SheetLimits.MaxColumnWidth);
        return ((count * digit) + sides + 7) / 8 * 8 / (double)digit;
    }

    /// <summary>The width of a column in pixels under the usual digits.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="column">The column number, 1-based.</param>
    public static int UsualPixels(Worksheet sheet, int column) => Pixels(
        sheet.ColumnTable.GetValueOrDefault(column).Width ?? Default(sheet, UsualDigit), UsualDigit);
}
