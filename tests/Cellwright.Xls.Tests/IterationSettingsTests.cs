using System.Buffers.Binary;
using System.Text;
using Cellwright.Xls.Biff;
using Cellwright.Xls.Reading;
using Cellwright.Xls.Writing;
using Cellwright.Xls.Xlsb;
using Xunit;

namespace Cellwright.Xls.Tests;

/// <summary>
/// The iterative-calculation setting in the two binary formats. Where each format keeps it was
/// read off files Excel saved with known settings, and which sheet wins was measured with files
/// patched so that their sheets disagree; the byte layouts below are the ones those files had.
/// </summary>
public sealed class IterationSettingsTests
{
    static IterationSettingsTests() =>
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    [Theory]
    [InlineData(true, 7, 0.25)]
    [InlineData(false, 9, 0.5)]
    [InlineData(true, 0, 0.001)]
    [InlineData(true, 32767, 0)]
    [InlineData(false, 100, 0.001)]
    public void TheSettingSurvivesTheOldFormat(bool enabled, int maxIterations, double maxChange)
    {
        Workbook original = TwoSheets(enabled, maxIterations, maxChange);

        Workbook read = XlsWorkbookReader.Read(
            XlsWorkbookWriter.Write(original, new XlsSaveOptions()),
            new XlsLoadOptions(),
            cancellationToken: TestContext.Current.CancellationToken);

        Assert.Equal(enabled, read.Iteration.Enabled);
        Assert.Equal(maxIterations, read.Iteration.MaxIterations);
        Assert.Equal(maxChange, read.Iteration.MaxChange);
    }

    /// <summary>
    /// Excel does not read these records from the global substream: a file that says "iterate"
    /// only there opens with iteration off. They have to stand at the head of every sheet.
    /// </summary>
    [Fact]
    public void EverySheetStatesTheSettingAndTheGlobalsDoNot()
    {
        byte[] stream = XlsWorkbookWriter.Write(TwoSheets(true, 7, 0.25), new XlsSaveOptions());

        List<(int Substream, ushort Type, int Offset)> records = CalculationRecords(stream);

        ushort[] perSheet =
        [
            BiffRecordType.CalcMode, BiffRecordType.CalcCount, BiffRecordType.CalcRefMode,
            BiffRecordType.CalcIter, BiffRecordType.CalcDelta, BiffRecordType.CalcSaveRecalc,
        ];
        Assert.DoesNotContain(records, static record => record.Substream == 0);
        Assert.Equal(perSheet, records.Where(static record => record.Substream == 1).Select(static record => record.Type));
        Assert.Equal(perSheet, records.Where(static record => record.Substream == 2).Select(static record => record.Type));
    }

    /// <summary>
    /// A file whose sheets disagree is not something Excel writes, but other producers do.
    /// Excel opens it with what the last sheet says, whichever sheet is active.
    /// </summary>
    [Theory]
    [InlineData(1, true)]
    [InlineData(2, false)]
    public void WhenSheetsDisagreeTheLastOneIsBelieved(int sheetTurnedOff, bool expected)
    {
        byte[] stream = XlsWorkbookWriter.Write(TwoSheets(true, 7, 0.25), new XlsSaveOptions());
        foreach ((int substream, ushort type, int offset) in CalculationRecords(stream))
        {
            if (substream != sheetTurnedOff)
                continue;

            // The body starts four bytes in: off, nine rounds, a change of one half.
            Span<byte> body = stream.AsSpan(offset + 4);
            if (type == BiffRecordType.CalcIter)
                BinaryPrimitives.WriteUInt16LittleEndian(body, 0);
            else if (type == BiffRecordType.CalcCount)
                BinaryPrimitives.WriteUInt16LittleEndian(body, 9);
            else if (type == BiffRecordType.CalcDelta)
                BinaryPrimitives.WriteDoubleLittleEndian(body, 0.5);
        }

        Workbook read = XlsWorkbookReader.Read(
            stream, new XlsLoadOptions(), cancellationToken: TestContext.Current.CancellationToken);

        Assert.Equal(expected, read.Iteration.Enabled);
        Assert.Equal(expected ? 7 : 9, read.Iteration.MaxIterations);
        Assert.Equal(expected ? 0.25 : 0.5, read.Iteration.MaxChange);
    }

    /// <summary>
    /// The three BrtCalcProp records are the ones Excel wrote for "on, 7 rounds, 0.25", for
    /// "off, 9 rounds, 0.5" and for its defaults.
    /// </summary>
    [Theory]
    [InlineData("35ea02000100000007000000000000000000d03f0c0000006e00", true, 7, 0.25)]
    [InlineData("35ea02000100000009000000000000000000e03f0c0000006a00", false, 9, 0.5)]
    [InlineData("35ea02000100000064000000fca9f1d24d62503f0c0000006a00", false, 100, 0.001)]
    public void TheBinaryWorkbookStatesTheSettingOnce(string calcProp, bool enabled, int maxIterations, double maxChange)
    {
        byte[] part = new Biff12Builder()
            .Record(Biff12RecordType.BeginBook)
            .Record(Biff12RecordType.CalcProp, Convert.FromHexString(calcProp))
            .Record(Biff12RecordType.EndBook)
            .ToArray();
        var globals = new XlsGlobals { Version = BiffVersion.Biff12 };

        XlsbWorkbookPart.Read(part, globals);

        Assert.Equal(enabled, globals.IterationEnabled);
        Assert.Equal(maxIterations, globals.IterationCount);
        Assert.Equal(maxChange, globals.IterationDelta);
    }

    [Fact]
    public void ATruncatedCalculationRecordLeavesTheDefaults()
    {
        byte[] part = new Biff12Builder()
            .Record(Biff12RecordType.CalcProp, Convert.FromHexString("35ea0200010000000700000000000000"))
            .ToArray();
        var globals = new XlsGlobals { Version = BiffVersion.Biff12 };

        XlsbWorkbookPart.Read(part, globals);

        Assert.False(globals.IterationEnabled);
        Assert.Equal(IterationSettings.DefaultMaxIterations, globals.IterationCount);
        Assert.Equal(IterationSettings.DefaultMaxChange, globals.IterationDelta);
    }

    private static Workbook TwoSheets(bool enabled, int maxIterations, double maxChange)
    {
        Workbook workbook = Workbook.Create();
        workbook.Sheets.Add("First")["A1"] = 5;
        workbook.Sheets.Add("Second").Cell("A1").SetFormula("A1+1");
        workbook.Iteration.Enabled = enabled;
        workbook.Iteration.MaxIterations = maxIterations;
        workbook.Iteration.MaxChange = maxChange;
        return workbook;
    }

    /// <summary>
    /// The calculation records of a workbook stream, each with the substream it stands in: 0 for
    /// the globals, then one per sheet.
    /// </summary>
    private static List<(int Substream, ushort Type, int Offset)> CalculationRecords(byte[] stream)
    {
        var records = new List<(int, ushort, int)>();
        using var reader = new BiffReader(stream);
        int substream = -1;
        while (reader.Read())
        {
            switch (reader.RecordType)
            {
                case BiffRecordType.Bof:
                    substream++;
                    break;

                case BiffRecordType.CalcMode or BiffRecordType.CalcCount or BiffRecordType.CalcRefMode
                    or BiffRecordType.CalcIter or BiffRecordType.CalcDelta or BiffRecordType.CalcSaveRecalc:
                    records.Add((substream, reader.RecordType, reader.RecordOffset));
                    break;

                default:
                    break;
            }
        }

        return records;
    }
}
