using Cellwright.IO;

namespace Cellwright.Model;

/// <summary>
/// All tabs of a workbook from left to right: its worksheets, and between them the chart sheets,
/// dialog sheets and macro sheets that came with the file and are no part of <see cref="Workbook.Sheets"/>.
/// </summary>
internal static class TabOrder
{
    /// <summary>
    /// The names of the tabs, each with its worksheet if it is one. The others keep the place they
    /// had in the file, which is also where the writer puts them.
    /// </summary>
    public static IEnumerable<(string Name, Worksheet? Sheet)> Of(Workbook workbook)
    {
        IReadOnlyList<ForeignSheet> foreign = workbook.Preserved?.ForeignSheets ?? [];
        int position = 0;
        int next = 0;
        foreach (Worksheet sheet in workbook.Sheets)
        {
            for (; next < foreign.Count && foreign[next].Position <= position; next++, position++)
                yield return (foreign[next].Name, null);

            yield return (sheet.Name, sheet);
            position++;
        }

        for (; next < foreign.Count; next++)
            yield return (foreign[next].Name, null);
    }

    /// <summary>The number of a tab counted from one, or zero when there is no such tab.</summary>
    public static int NumberOf(Workbook workbook, Func<string, Worksheet?, bool> isWanted)
    {
        int number = 0;
        foreach ((string name, Worksheet? sheet) in Of(workbook))
        {
            number++;
            if (isWanted(name, sheet))
                return number;
        }

        return 0;
    }
}
