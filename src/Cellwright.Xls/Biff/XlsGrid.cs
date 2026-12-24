namespace Cellwright.Xls.Biff;

/// <summary>How far a sheet goes in the old format.</summary>
internal static class XlsGrid
{
    /// <summary>Rows of a sheet.</summary>
    public const int Rows = 65536;

    /// <summary>Columns of a sheet, A to IV.</summary>
    public const int Columns = 256;

    /// <summary>The part of a rectangle that is on the grid, or nothing when none of it is.</summary>
    public static RangeRef? Clip(RangeRef range) => range.Start.Row > Rows || range.Start.Column > Columns
        ? null
        : new RangeRef(range.Start, new CellRef(Math.Min(range.End.Row, Rows), Math.Min(range.End.Column, Columns)));
}
