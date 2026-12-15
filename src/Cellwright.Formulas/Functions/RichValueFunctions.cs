namespace Cellwright.Formulas.Functions;

/// <summary>
/// Reading the fields of a linked data type: <c>FIELDVALUE</c>, and <c>_FV</c>, which is how a
/// file spells the dot notation — <c>A1.Population</c> is stored as <c>_FV(A1,"Population")</c>.
/// </summary>
/// <remarks>
/// The fields come from the rich values the workbook was saved with. Nothing is fetched: a
/// field Excel had not loaded when the file was written is not there to read, and a workbook
/// built here has no data types at all. Asking anything but a data type for a field is
/// <c>#FIELD!</c>, as in Excel.
/// </remarks>
internal static class RichValueFunctions
{
    public static void Register(FunctionRegistryBuilder builder)
    {
        builder.Add("FIELDVALUE", 2, 2, FieldValue, wantsRawReferences: true, acceptsErrors: true);

        // The third argument records that the name was written in brackets; it changes nothing.
        builder.Add("_FV", 2, 3, FieldValue, wantsRawReferences: true, acceptsErrors: true);
    }

    private static FormulaValue FieldValue(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        CellValue name = Operators.Dereference(args[1], context);
        if (name.IsError)
            return FormulaValue.Scalar(name);

        string field = Coercion.ToText(name, context.DateSystem);
        FormulaValue source = args[0];
        if (source.Kind == FormulaValueKind.Reference && source.AsReference is { Next: null } reference)
        {
            if (reference.IsSingleCell)
                return Read(RichValueAt(context, reference, 0, 0), field);

            // A range of data types answers with the field of each.
            if ((long)reference.RowCount * reference.ColumnCount > ArrayValue.MaxCells)
                return FormulaValue.Error(ExcelError.Value);

            var values = new CellValue[reference.RowCount * reference.ColumnCount];
            for (int row = 0; row < reference.RowCount; row++)
            {
                for (int column = 0; column < reference.ColumnCount; column++)
                {
                    FormulaValue item = Read(RichValueAt(context, reference, row, column), field);
                    values[(row * reference.ColumnCount) + column] = Operators.Dereference(item, context);
                }
            }

            return FormulaValue.Array(new ArrayValue(reference.RowCount, reference.ColumnCount, values));
        }

        return Read(source.Kind == FormulaValueKind.Scalar ? source.RichValue : null, field);
    }

    private static RichValue? RichValueAt(EvalContext context, ReferenceValue reference, int row, int column) =>
        context.Workbook.RichValues is { } store &&
        reference.Sheet.TryGetRichValue(
            new CellRef(reference.FirstRow + row, reference.FirstColumn + column), out int index)
            ? store.Get(index)
            : null;

    private static FormulaValue Read(RichValue? source, string name)
    {
        if (source is not { Kind: RichValueKind.Entity } || !source.TryGetField(name, out RichField field))
            return FormulaValue.Error(ExcelError.Field);

        if (field.RichValue is not { } rich)
            return FormulaValue.Scalar(field.Value);

        if (rich.Kind != RichValueKind.Array)
            return FormulaValue.Rich(rich);

        // A field with several values — the time zones of a country — is an array of them.
        IReadOnlyList<RichField> items = rich.Items;
        if (items.Count == 0)
            return FormulaValue.Error(ExcelError.Field);

        var values = new CellValue[items.Count];
        for (int i = 0; i < values.Length; i++)
            values[i] = items[i].Value;
        return FormulaValue.Array(new ArrayValue(rich.Rows, rich.Columns, values));
    }
}
