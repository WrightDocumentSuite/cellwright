using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace Cellwright.Formulas.Tests;

public sealed class CalculationParityTests
{
    private static CellValue Evaluate(string formula)
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["B1"] = 2;
        sheet["B2"] = 2;
        sheet["B3"] = "abc";
        sheet["B4"] = true;
        return sheet.Evaluate(formula, "D7");
    }

    [Theory]
    [InlineData("SUMX2MY2(B1:B2,B3:B4)", ExcelError.DivisionByZero)]
    [InlineData("SUMX2PY2(B1:B2,B5:B6)", ExcelError.DivisionByZero)]
    [InlineData("SUMXMY2({1,0},{\"a\",\"b\"})", ExcelError.DivisionByZero)]
    [InlineData("SUMXMY2({1,0},{1})", ExcelError.NotAvailable)]
    [InlineData("MODE(2,2,B7)", ExcelError.Value)]
    [InlineData("MODE(2,\"2\")", ExcelError.NotAvailable)]
    [InlineData("MODE(TRUE,1)", ExcelError.NotAvailable)]
    [InlineData("AVEDEV(B3:B5)", ExcelError.Number)]
    [InlineData("DEVSQ(B3:B5)", ExcelError.Number)]
    [InlineData("AVERAGEA(\"TRUE\",1)", ExcelError.Value)]
    [InlineData("MINA(\"\",1)", ExcelError.Value)]
    [InlineData("LOG(0,1)", ExcelError.Number)]
    [InlineData("LOG(2,1)", ExcelError.DivisionByZero)]
    [InlineData("VLOOKUP(9,B1:B2,0,FALSE)", ExcelError.NotAvailable)]
    [InlineData("VLOOKUP(9,B1:B2,3,FALSE)", ExcelError.NotAvailable)]
    [InlineData("VLOOKUP(2,B1:B2,0,FALSE)", ExcelError.Value)]
    [InlineData("VLOOKUP(2,B1:B2,3,FALSE)", ExcelError.Reference)]
    [InlineData("CHOOSE(2,#N/A,#NULL!)", ExcelError.Null)]
    [InlineData("B1()", ExcelError.Reference)]
    [InlineData("B7(3)", ExcelError.Reference)]
    [InlineData("NO_SUCH_FUNCTION(3)", ExcelError.Name)]
    [InlineData("DATE(1900,1,-1)", ExcelError.Number)]
    [InlineData("DAY(-1)", ExcelError.Number)]
    [InlineData("F.DIST(0,1,7,0)", ExcelError.Number)]
    [InlineData("F.DIST(1,10000000001,2,1)", ExcelError.Number)]
    [InlineData("F.INV(0.5,1E11,2)", ExcelError.Number)]
    [InlineData("ADDRESS(1,16384,4,FALSE)", ExcelError.Value)]
    [InlineData("AGGREGATE(13,0,{77,28,28,77})", ExcelError.Value)]
    public void Errors_FollowExcelPrecedence(string formula, ExcelError expected) =>
        Assert.Equal(expected, Evaluate(formula).GetError());

    [Theory]
    [InlineData("SUMXMY2({1,0},{1,0})", 0)]
    [InlineData("MODE(77,28,28,77)", 77)]
    [InlineData("MODE(2,2,B3:B7)", 2)]
    [InlineData("MODE(2,2,\"abc\")", 2)]
    [InlineData("AGGREGATE(13,0,B1:B4)", 2)]
    [InlineData("AVERAGEA(\"2\",1)", 1.5)]
    [InlineData("AVERAGEA(B3:B4)", 0.5)]
    [InlineData("MINA(\"-23\",B3,4)", -23)]
    [InlineData("MAXA(\"12\",B3)", 12)]
    [InlineData("F.DIST(2,6.6,8,1)", 0.8208)]
    [InlineData("F.DIST(2,6.6,8,0)", 0.165888)]
    [InlineData("F.DIST.RT(2,6.6,8)", 0.1792)]
    [InlineData("F.INV(0.8208,6.6,8)", 2)]
    [InlineData("F.DIST(0,2,8,0)", 1)]
    [InlineData("F.DIST(1,1E10,2,1)", 0.36787944120823)]
    [InlineData("F.DIST(1,2,1E10,1)", 0.63212055879177)]
    [InlineData("CHOOSE(2,#REF!,3)", 3)]
    [InlineData("SEARCH(1,0.00001)", 7)]
    [InlineData("DAY(0.5)", 0)]
    [InlineData("MONTH(0)", 1)]
    [InlineData("YEAR(0)", 1900)]
    [InlineData("DAY(60)", 29)]
    [InlineData("DAY(DATE(1900,3,0))", 29)]
    [InlineData("DATE(1900,2,29)+0", 60)]
    [InlineData("DATE(1900,1,22222)+0", 22222)]
    [InlineData("DATE(1900,3,-1)+0", 59)]
    [InlineData("DATE(1900,2,30)+0", 61)]
    public void Numbers_RespectArgumentKindsAndSerialDates(string formula, double expected) =>
        Assert.Equal(expected, Evaluate(formula).GetNumber(), 10);

    [Theory]
    [InlineData("ADDRESS(2,3,2)", "C$2")]
    [InlineData("ADDRESS(2,3,3,TRUE,\"[Book1]Sheet1\")", "[Book1]Sheet1!$C2")]
    [InlineData("ADDRESS(2,3,2,FALSE,\"Sheet 1\")", "'Sheet 1'!R2C[3]")]
    [InlineData("ADDRESS(2,3,3,FALSE)", "R[2]C3")]
    [InlineData("ADDRESS(-2,-3,4,FALSE)", "R[-2]C[-3]")]
    [InlineData("ADDRESS(0,0,4,FALSE)", "RC")]
    [InlineData("ADDRESS(0,3,3,FALSE)", "RC3")]
    [InlineData("ADDRESS(2,0,2,FALSE)", "R2C")]
    [InlineData("ADDRESS(2,3,4,TRUE,\"[Book 1]Sheet\")", "'[Book 1]Sheet'!C2")]
    [InlineData("ADDRESS(1,2,4,TRUE,\"A.B\")", "A.B!B1")]
    [InlineData("ADDRESS(1,2,4,TRUE,\"[book]A1\")", "[book]A1!B1")]
    [InlineData("ADDRESS(2,3,4,TRUE,\"R1C1\")", "'R1C1'!C2")]
    [InlineData("ADDRESS(2,3,4,TRUE,\"True\")", "'True'!C2")]
    [InlineData("ADDRESS(2,3,4,TRUE,\"Truer\")", "Truer!C2")]
    [InlineData("TEXT(DATE(2025,1,1),\"General\")", "45658")]
    [InlineData("TEXT(TIME(12,0,0),\"General\")", "0.5")]
    [InlineData("TEXT(DATE(1900,2,29),\"yyyy-mm-dd\")", "1900-02-29")]
    [InlineData("1E-18&\"\"", "0.000000000000000001")]
    [InlineData("1E-19&\"\"", "1E-19")]
    [InlineData("1.23456789012345E-5&\"\"", "1.23456789012345E-05")]
    [InlineData("1E19&\"\"", "10000000000000000000")]
    [InlineData("1E20&\"\"", "1E+20")]
    public void Text_UsesCorrectAnchorsAndNumericPrecision(string formula, string expected) =>
        Assert.Equal(expected, Evaluate(formula).GetText());

    [Fact]
    public void The1904Calendar_DoesNotInheritTheTwoFictitiousDays()
    {
        var book = Workbook.Create();
        book.DateSystem = ExcelDateSystem.Date1904;
        book.Sheets.Add("S");
        Assert.Equal(1, book.Evaluate("DAY(0)").GetNumber());
        Assert.Equal("1904-01-01", book.Evaluate("TEXT(0,\"yyyy-mm-dd\")").GetText());
        Assert.Equal("1904-03-01", book.Evaluate("TEXT(60,\"yyyy-mm-dd\")").GetText());
    }

    [Fact]
    public void RelativeNames_UseTheCallerForBothValuesAndInvalidation()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        book.Names.Add("Pair", "S!XFD1048576+S!A1048576");
        book.Names.Add("ThisRow", "S!$A1");
        sheet["A1"] = 1;
        sheet["B1"] = 2;
        sheet["A2"] = 9;
        sheet["C3"] = 5;
        sheet["D3"] = 6;
        sheet.Cell("B2").SetFormula("Pair+ThisRow");
        sheet.Cell("D4").SetFormula("Pair");
        book.Calculate();
        Assert.Equal(12, sheet["B2"].GetNumber());
        Assert.Equal(11, sheet["D4"].GetNumber());
        sheet["A2"] = 10;
        sheet["C3"] = 4;
        book.Calculate();
        Assert.Equal(13, sheet["B2"].GetNumber());
        Assert.Equal(10, sheet["D4"].GetNumber());
    }

    [Fact]
    public void BrokenSheetReference_PropagatesThroughNames()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        book.Names.Add("Broken", "S!#REF!");
        Assert.Equal(ExcelError.Reference, sheet.Evaluate("Broken*2", "B1").GetError());
        Assert.Equal(ExcelError.Reference, sheet.Evaluate("'Old sheet'!#REF!", "B1").GetError());
    }

    [Fact]
    public async Task ImportedLayout_RetainsTableNameDefaultWidthAndFilteredRows()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = "Amount";
        sheet["A2"] = 3;
        sheet["A3"] = 4;
        sheet.Tables.Add("Sales", "A1:A3");
        book.Names.Add("TotalSales", "SUM(Sales[Amount])");
        sheet["B7"] = 7;
        sheet["B8"] = 8;
        sheet.Row(8).Hide();
        sheet.Column(2).Width = 12;

        using var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, TestContext.Current.CancellationToken);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            Edit(zip, "xl/tables/table1.xml", root =>
            {
                XNamespace ns = root.Name.Namespace;
                XNamespace x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
                root.Add(new XElement(ns + "extLst", new XElement(ns + "ext",
                    new XElement(x14 + "table", new XAttribute("altText", "Sales table")))));
                root.Element(ns + "autoFilter")!.Add(new XElement(ns + "filterColumn", new XAttribute("colId", 0),
                    new XElement(ns + "filters", new XElement(ns + "filter", new XAttribute("val", 3)))));
            });
            Edit(zip, "xl/worksheets/sheet1.xml", root =>
            {
                XNamespace ns = root.Name.Namespace;
                root.Element(ns + "sheetFormatPr")?.Remove();
                root.Element(ns + "cols")!.AddBeforeSelf(new XElement(ns + "sheetFormatPr",
                    new XAttribute("baseColWidth", 10), new XAttribute("defaultRowHeight", 15)));
            });
        }
        stream.Position = 0;
        var loaded = await Workbook.LoadAsync(stream, new LoadOptions(), TestContext.Current.CancellationToken);
        Worksheet result = loaded.Sheets["S"];
        Assert.Equal(7, result.Evaluate("TotalSales", "F1").GetNumber());
        Assert.Equal(10, result.Evaluate("CELL(\"width\",A:A)", "F1").GetNumber());
        Assert.Equal(11, result.Evaluate("CELL(\"width\",B:B)", "F1").GetNumber());
        Assert.Equal(7, result.Evaluate("SUBTOTAL(9,B7:B8)", "F1").GetNumber());
        result.Row(8).Hidden = false;
        result.Row(8).Hide();
        Assert.Equal(15, result.Evaluate("SUBTOTAL(9,B7:B8)", "F1").GetNumber());

        static void Edit(ZipArchive zip, string name, Action<XElement> edit)
        {
            using Stream part = zip.GetEntry(name)!.Open();
            XElement root = XElement.Load(part);
            edit(root);
            part.Position = 0;
            part.SetLength(0);
            root.Save(part);
        }
    }
}
