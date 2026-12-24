using System.Buffers.Binary;
using Cellwright.IO;
using Cellwright.Xls.Reading;

namespace Cellwright.Xls.Xlsb;

/// <summary>
/// Reads the part that describes one linked workbook: where it is, what its sheets are called,
/// and the names of it that this workbook uses.
/// </summary>
/// <remarks>
/// A name does not say when it is local to a sheet of that workbook. Excel leaves it out of this
/// format, and cannot open such a file itself once two sheets have a name in common.
/// </remarks>
internal static class XlsbExternalPart
{
    /// <summary>Reads the part.</summary>
    /// <param name="part">Bytes of the part.</param>
    /// <param name="links">The relationships of the part, one of which leads to the workbook.</param>
    public static XlsSupBook Read(byte[] part, IReadOnlyList<OpcRelationship> links)
    {
        string path = "";
        bool isExchange = false;
        var sheets = new List<string>();
        var names = new List<string>();
        var reader = new Biff12Reader(part);
        while (reader.Read())
        {
            ReadOnlySpan<byte> body = reader.Record;
            int offset = 0;
            switch (reader.RecordType)
            {
                // The kind of link, which is 0 for a workbook, and the relationship it goes by.
                case Biff12RecordType.BeginSupBook when body.Length >= 2:
                    isExchange = BinaryPrimitives.ReadUInt16LittleEndian(body) != 0;
                    offset = 2;
                    path = PathOf(links, Biff12Values.ReadNullableString(body, ref offset));
                    break;

                case Biff12RecordType.SupTabs when body.Length >= 4:
                    offset = 4;
                    while (offset < body.Length)
                        sheets.Add(Biff12Values.ReadString(body, ref offset));
                    break;

                case Biff12RecordType.SupNameStart:
                    names.Add(Biff12Values.ReadString(body, ref offset));
                    break;

                default:
                    break;
            }
        }

        var book = new XlsSupBook { Path = path, SheetNames = sheets, IsExchange = isExchange };
        foreach (string name in names)
            book.Names.Add((name, null));
        return book;
    }

    /// <summary>
    /// The path of the workbook as formulas spell it. Relationships state it as an address, so
    /// <c>file:///C:\Books\My%20rates.xlsx</c> is <c>C:\Books\My rates.xlsx</c>.
    /// </summary>
    private static string PathOf(IReadOnlyList<OpcRelationship> links, string? id)
    {
        const string File = "file:///";
        foreach (OpcRelationship link in links)
        {
            if (link.Id != id)
                continue;

            string path = Uri.UnescapeDataString(link.Target);
            if (path.StartsWith(File, StringComparison.OrdinalIgnoreCase))
                path = path[File.Length..];
            return path.Contains("://", StringComparison.Ordinal) ? path : path.Replace('/', '\\');
        }

        return "";
    }
}
