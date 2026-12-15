using System.IO.Compression;
using System.Text;

namespace Cellwright.Tests.Shared;

/// <summary>
/// Hand-built packages for the tests that need markup no producer of ours writes: a workbook
/// whose cells hold rich values, and a workbook part laid out the way Excel lays it out.
/// </summary>
internal static class RichDataFixture
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string RichData = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

    /// <summary>
    /// A workbook the way Excel saves a sheet with a linked data type on it. A1 holds the
    /// country "Ruritania"; B1 a number with a format of its own; C1 a <c>#FIELD!</c> error; D1
    /// a formula that reads a field. Every one of them says <c>#VALUE!</c> or a plain number in
    /// its own <c>v</c> element and points at the real value through <c>vm</c>.
    /// </summary>
    /// <remarks>
    /// The rich values, by index: 0 the country as a cell holds it, 1 its record with the
    /// fields, 2 the population, 3 the capital — a data type nobody loaded the record of — 4 the
    /// error, 5 the languages as an array.
    /// </remarks>
    public static MemoryStream Workbook(string? sheetData = null) => Package(
        sheetData ?? """
            <row r="1">
              <c r="A1" t="e" vm="1"><v>#VALUE!</v></c>
              <c r="B1" vm="2"><v>250000</v></c>
              <c r="C1" t="e" vm="3"><v>#VALUE!</v></c>
              <c r="D1" cm="1" vm="2"><f t="array" ref="D1">_FV(A1,"Population")</f><v>250000</v></c>
              <c r="E1"><v>7</v></c>
            </row>
            """,
        workbookBody: """<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>""",
        richData: true);

    /// <summary>A workbook whose <c>workbook.xml</c> has the given children, in the given order.</summary>
    public static MemoryStream WithWorkbookBody(string workbookBody) => Package(
        """<row r="1"><c r="A1"><v>1</v></c></row>""", workbookBody, richData: false);

    private static MemoryStream Package(string sheetData, string workbookBody, bool richData)
    {
        var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            Write(archive, "[Content_Types].xml",
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                (richData
                    ? "<Override PartName=\"/xl/metadata.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml\"/>" +
                      "<Override PartName=\"/xl/richData/rdrichvalue.xml\" ContentType=\"application/vnd.ms-excel.rdrichvalue+xml\"/>" +
                      "<Override PartName=\"/xl/richData/rdrichvaluestructure.xml\" ContentType=\"application/vnd.ms-excel.rdrichvaluestructure+xml\"/>" +
                      "<Override PartName=\"/xl/richData/rdarray.xml\" ContentType=\"application/vnd.ms-excel.rdarray+xml\"/>"
                    : "") +
                "</Types>");

            Write(archive, "_rels/.rels",
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>");

            Write(archive, "xl/workbook.xml",
                $"<workbook xmlns=\"{Main}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x15 xr\" " +
                "xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\" " +
                "xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\">" +
                workbookBody + "</workbook>");

            Write(archive, "xl/_rels/workbook.xml.rels",
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                (richData
                    ? "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata\" Target=\"metadata.xml\"/>" +
                      "<Relationship Id=\"rId3\" Type=\"http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue\" Target=\"richData/rdrichvalue.xml\"/>" +
                      "<Relationship Id=\"rId4\" Type=\"http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure\" Target=\"richData/rdrichvaluestructure.xml\"/>" +
                      "<Relationship Id=\"rId5\" Type=\"http://schemas.microsoft.com/office/2017/06/relationships/rdArray\" Target=\"richData/rdarray.xml\"/>"
                    : "") +
                "</Relationships>");

            Write(archive, "xl/worksheets/sheet1.xml",
                $"<worksheet xmlns=\"{Main}\"><sheetData>{sheetData}</sheetData></worksheet>");

            if (richData)
                WriteRichData(archive);
        }

        stream.Position = 0;
        return stream;
    }

    private static void WriteRichData(ZipArchive archive)
    {
        const string flags = "minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" " +
            "splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\"";
        static string Block(int richValue) =>
            "<bk><extLst><ext uri=\"{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}\">" +
            $"<xlrd:rvb i=\"{richValue}\"/></ext></extLst></bk>";

        Write(archive, "xl/metadata.xml",
            $"<metadata xmlns=\"{Main}\" xmlns:xlrd=\"{RichData}\" " +
            "xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\">" +
            $"<metadataTypes count=\"2\"><metadataType name=\"XLDAPR\" {flags} cellMeta=\"1\"/>" +
            $"<metadataType name=\"XLRICHVALUE\" {flags}/></metadataTypes>" +
            "<futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst><ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\">" +
            "<xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/></ext></extLst></bk></futureMetadata>" +
            $"<futureMetadata name=\"XLRICHVALUE\" count=\"3\">{Block(0)}{Block(2)}{Block(4)}</futureMetadata>" +
            "<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata>" +
            "<valueMetadata count=\"3\"><bk><rc t=\"2\" v=\"0\"/></bk><bk><rc t=\"2\" v=\"1\"/></bk><bk><rc t=\"2\" v=\"2\"/></bk></valueMetadata>" +
            "</metadata>");

        Write(archive, "xl/richData/rdrichvaluestructure.xml",
            $"<rvStructures xmlns=\"{RichData}\" count=\"5\">" +
            "<s t=\"_linkedentity2\"><k n=\"%EntityServiceId\" t=\"i\"/><k n=\"_DisplayString\" t=\"s\"/><k n=\"%EntityId\" t=\"s\"/></s>" +
            "<s t=\"_linkedentity2core\"><k n=\"%EntityId\" t=\"s\"/><k n=\"_DisplayString\" t=\"s\"/><k n=\"_Format\" t=\"spb\"/>" +
            "<k n=\"Name\" t=\"s\"/><k n=\"Population\" t=\"r\"/><k n=\"Capital\" t=\"r\"/><k n=\"Language(s)\" t=\"r\"/>" +
            "<k n=\"Founded\"/><k n=\"Landlocked\" t=\"b\"/></s>" +
            "<s t=\"_formattednumber\"><k n=\"_Format\" t=\"spb\"/></s>" +
            "<s t=\"_error\"><k n=\"errorType\" t=\"i\"/><k n=\"field\" t=\"s\"/><k n=\"subType\" t=\"i\"/></s>" +
            "<s t=\"_array\"><k n=\"array\" t=\"a\"/></s>" +
            "</rvStructures>");

        Write(archive, "xl/richData/rdrichvalue.xml",
            $"<rvData xmlns=\"{RichData}\" count=\"6\">" +
            "<rv s=\"0\"><v>536870912</v><v>Ruritania</v><v>id-ruritania</v></rv>" +
            "<rv s=\"1\"><v>id-ruritania</v><v>Ruritania</v><v>3</v><v>Ruritania</v><v>2</v><v>3</v><v>5</v><v>1234</v><v>1</v></rv>" +
            "<rv s=\"2\"><fb>250000</fb><v>8</v></rv>" +
            "<rv s=\"0\"><v>536870912</v><v>Strelsau</v><v>id-strelsau</v></rv>" +
            "<rv s=\"3\"><v>12</v><v>Area</v><v>0</v></rv>" +
            "<rv s=\"4\"><v>0</v></rv>" +
            "</rvData>");

        Write(archive, "xl/richData/rdarray.xml",
            "<arrayData xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2\" count=\"1\">" +
            "<a r=\"2\"><v t=\"s\">German</v><v t=\"s\">Ruritanian</v></a></arrayData>");
    }

    /// <summary>The text of the part whose name ends with <paramref name="suffix"/>.</summary>
    public static string ReadPart(Stream package, string suffix)
    {
        package.Position = 0;
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        ZipArchiveEntry entry = archive.Entries.First(e => e.FullName.EndsWith(suffix, StringComparison.OrdinalIgnoreCase));
        using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    /// <summary>Whether the package has a part whose name ends with <paramref name="suffix"/>.</summary>
    public static bool HasPart(Stream package, string suffix)
    {
        package.Position = 0;
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        return archive.Entries.Any(e => e.FullName.EndsWith(suffix, StringComparison.OrdinalIgnoreCase));
    }

    private static void Write(ZipArchive archive, string name, string content)
    {
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        writer.Write(content);
    }
}
