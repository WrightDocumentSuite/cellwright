namespace Cellwright.Xls.Formulas;

/// <summary>Where an encoded formula stands, which decides what its relative references count from.</summary>
/// <remarks>
/// The sheets of the old format are smaller than today's, and Excel reads what runs off their edge
/// in two ways. It was measured by letting Excel save such formulas and open them again.
/// </remarks>
internal enum FormulaHome : byte
{
    /// <summary>
    /// A cell. References are kept as they are, but for a formula shared by several cells: that
    /// one holds offsets, which run round the edge of the sheet as large as the format has it.
    /// </summary>
    Cell,

    /// <summary>A rule of data validation. It holds offsets like those of a shared formula.</summary>
    Validation,

    /// <summary>
    /// A conditional format. An offset is a number with a sign and runs round the edge of a sheet
    /// of today's size: what an old file calls the 255th column from here is the one to the left.
    /// </summary>
    ConditionalFormat,

    /// <summary>A defined name. All its relative references are such offsets, counted from A1.</summary>
    Name,
}
