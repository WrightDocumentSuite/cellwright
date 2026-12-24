using System.Buffers.Binary;
using Cellwright.Xls.Cfb;

namespace Cellwright.Xls.Tests;

/// <summary>The records of an <c>.xls</c> file, to look at what was written and to make files no writer makes.</summary>
internal static class XlsFileBytes
{
    /// <summary>The records in their order, each with the number of its type.</summary>
    public static List<(int Type, byte[] Data)> RecordsOf(byte[] file)
    {
        byte[] stream = CompoundFile.Parse(file).TryReadStream("Workbook") ?? throw new InvalidDataException("No workbook stream.");
        var records = new List<(int, byte[])>();
        for (int at = 0; at + 4 <= stream.Length;)
        {
            int length = U16(stream, at + 2);
            records.Add((U16(stream, at), stream[(at + 4)..(at + 4 + length)]));
            at += 4 + length;
        }

        return records;
    }

    /// <summary>
    /// A file of these records. The record of a sheet says where the sheet begins, so those are
    /// put right when something in front of it has changed its length.
    /// </summary>
    public static async Task<byte[]> FileOfAsync(IReadOnlyList<(int Type, byte[] Data)> records)
    {
        const int Bof = 0x809, BoundSheet = 0x85;

        // The first substream is that of the workbook; the others are its sheets in their order.
        var starts = new Queue<int>();
        int length = 0;
        foreach ((int type, byte[] data) in records)
        {
            if (type == Bof && length > 0)
                starts.Enqueue(length);
            length += 4 + data.Length;
        }

        var stream = new byte[length];
        int at = 0;
        foreach ((int type, byte[] data) in records)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(stream.AsSpan(at), (ushort)type);
            BinaryPrimitives.WriteUInt16LittleEndian(stream.AsSpan(at + 2), (ushort)data.Length);
            data.CopyTo(stream, at + 4);
            if (type == BoundSheet)
                BinaryPrimitives.WriteInt32LittleEndian(stream.AsSpan(at + 4), starts.Dequeue());
            at += 4 + data.Length;
        }

        using var file = new MemoryStream();
        await CompoundFileWriter.WriteAsync(file, "Workbook", stream, CancellationToken.None);
        return file.ToArray();
    }

    public static int U16(byte[] data, int at) => BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at));
}
