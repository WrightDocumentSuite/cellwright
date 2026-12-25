using System.Globalization;
using Cellwright.Formulas;
using Xunit;

namespace Cellwright.Xls.Tests;

/// <summary>
/// The number under a date. A cell with a date format holds a number like any other, and a
/// <see cref="DateTime"/> does not hold all of it: it is read to the millisecond, and it has no
/// 29 February 1900. The moment is what a program asks for; the number is what a formula counts
/// with and what the next file has to say.
/// </summary>
public sealed class SerialNumberTests
{
    /// <summary>
    /// The first is what a time typed as a formula leaves, the second lies half a millisecond from
    /// one, and 60 is the day only Excel's calendar has.
    /// </summary>
    public static TheoryData<double, string> Numbers => new()
    {
        { 0.123456789, "h:mm:ss" },
        { 46087.600000005, "yyyy-mm-dd h:mm" },
        { 46087 + (1 / 3.0), "yyyy-mm-dd h:mm" },
        { 60, "yyyy-mm-dd" },
        { 59, "yyyy-mm-dd" },
        { 0, "yyyy-mm-dd" },
        { 2958465.999, "yyyy-mm-dd" },
        { 0.000123456789, "h:mm:ss" },
        { 1.123456789, "[h]:mm:ss" },
        { -0.123456789, "[h]:mm:ss" },
    };

    [Theory]
    [MemberData(nameof(Numbers))]
    public async Task ADatedCellKeepsItsNumberThroughFilesAndFormulas(double serial, string format)
    {
        foreach (ExcelDateSystem system in new[] { ExcelDateSystem.Date1900, ExcelDateSystem.Date1904 })
        {
            // Excel 2003's calendar of 1904 ends four years later than a DateTime does.
            if (system == ExcelDateSystem.Date1904 && serial > 2_957_003)
                continue;

            var book = Workbook.Create();
            book.DateSystem = system;
            Worksheet sheet = book.Sheets.Add("S");
            sheet.Cell("A1").SetValue(serial).SetStyle(CellStyle.Default.NumberFormat(format));

            foreach (bool legacy in new[] { false, true })
            {
                // Twice: what the first reading makes of the number, the second file has to hold.
                Workbook read = await ThroughAFileAsync(await ThroughAFileAsync(book, legacy), legacy);
                Worksheet again = read.Sheets[0];

                Assert.NotEqual(CellValueKind.Number, again["A1"].Kind);
                Assert.Equal(serial, again["A1"].ToSerialNumber(system));
                Assert.Equal(serial, again.Evaluate("A1+0", "B1").GetNumber());
                Assert.True(again.Evaluate(string.Create(CultureInfo.InvariantCulture, $"SUM(A1)={serial:R}"), "B1").GetBoolean());
            }
        }
    }

    /// <summary>A sheet is mostly values, and what a date keeps besides its moment costs none of them room.</summary>
    [Fact]
    public void AValueTakesThreeWords() => Assert.Equal(24, System.Runtime.CompilerServices.Unsafe.SizeOf<CellValue>());

    /// <summary>What the program is given stays even: half past eight, not a tick before it.</summary>
    [Fact]
    public async Task TheMomentIsEvenToTheMillisecond()
    {
        var moment = new DateTime(2026, 3, 6, 8, 30, 0);
        double beside = Math.BitIncrement(ExcelSerialDate.FromDateTime(moment));
        var book = Workbook.Create();
        book.Sheets.Add("S").Cell("A1").SetValue(beside).SetStyle(CellStyle.Default.NumberFormat("yyyy-mm-dd h:mm"));

        CellValue read = (await ThroughAFileAsync(book, legacy: false)).Sheets[0]["A1"];

        Assert.Equal(moment, read.GetDateTime());
        Assert.Equal(CellValue.DateTime(moment), read);
        Assert.Equal(beside, read.ToSerialNumber());
    }

    private static async Task<Workbook> ThroughAFileAsync(Workbook book, bool legacy)
    {
        CancellationToken cancellation = TestContext.Current.CancellationToken;
        using var buffer = new MemoryStream();
        if (legacy)
            await XlsWorkbook.SaveAsync(book, buffer, options: null, cancellation);
        else
            await book.SaveAsync(buffer, new SaveOptions { LeaveOpen = true }, cancellation);
        buffer.Position = 0;
        return await Spreadsheet.LoadAsync(buffer, cancellationToken: cancellation);
    }
}
