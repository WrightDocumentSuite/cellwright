using System.Globalization;
using System.Text;

namespace Cellwright.Formulas.Functions;

/// <summary>What the lines of a table are sorted by.</summary>
/// <param name="Fields">Numbers of fields counted from one, negative for descending order.</param>
/// <param name="Item">Which aggregate to sort by instead, or -1.</param>
/// <param name="Direction">1 or -1, for the aggregate.</param>
/// <param name="IsOfTable">
/// Whether the lines are sorted as they are, and not each field within the ones before it.
/// </param>
internal readonly record struct GroupingOrder(int[] Fields, int Item, int Direction, bool IsOfTable)
{
    /// <summary>The direction of each field when they are sorted one within the other.</summary>
    public int[] DirectionsOf(int fieldCount)
    {
        var directions = new int[fieldCount];
        Array.Fill(directions, 1);
        foreach (int field in IsOfTable ? [] : Fields)
            directions[Math.Abs(field) - 1] = Math.Sign(field);
        return directions;
    }
}

/// <summary>The data <c>GROUPBY</c> and <c>PIVOTBY</c> work on: fields, values and which rows of them count.</summary>
/// <param name="RowFields">The fields for the rows of the table, if there are any.</param>
/// <param name="ColumnFields">The fields for its columns, if there are any.</param>
/// <param name="Values">What is aggregated, if anything is.</param>
/// <param name="Rows">Which rows are data and pass the filter.</param>
/// <param name="HasNames">Whether the first row holds the names of the fields.</param>
internal sealed record GroupingSource(
    ArrayValue? RowFields, ArrayValue? ColumnFields, ArrayValue? Values, int[] Rows, bool HasNames)
{
    public CellValue RowNameAt(int field) => HasNames ? RowFields!.At(0, field) : NameOf("Row Field", field);

    public CellValue ValueNameAt(int value) => HasNames ? Values!.At(0, value) : NameOf("Value", value);

    /// <summary>The names of all the column fields, which have one cell between them.</summary>
    public CellValue JoinColumnNames(ExcelDateSystem dateSystem)
    {
        var names = new StringBuilder();
        for (int field = 0; field < ColumnFields!.FullColumns; field++)
        {
            CellValue name = HasNames ? ColumnFields.At(0, field) : NameOf("Column Field", field);
            if (name.IsError)
                return name;

            string text = Coercion.ToText(name, dateSystem);
            if (text.Length > 0)
                names.Append(names.Length > 0 ? ", " : string.Empty).Append(text);
        }

        return CellValue.Text(names.ToString());
    }

    /// <summary>One column of values, of the rows at some places among those that count.</summary>
    public ArrayValue ValuesAt(List<int> places, int value)
    {
        var values = new CellValue[places.Count];
        for (int i = 0; i < values.Length; i++)
            values[i] = Values!.At(Rows[places[i]], value);

        // The last row of whole columns stands for all those after it.
        int more = Rows[places[^1]] == Values!.Rows - 1 ? Values.FullRows - Values.Rows : 0;
        return new ArrayValue(values.Length, 1, values) { FullRows = values.Length + more };
    }

    private static CellValue NameOf(string what, int number) =>
        CellValue.Text(string.Create(CultureInfo.InvariantCulture, $"{what} {number + 1}"));
}
