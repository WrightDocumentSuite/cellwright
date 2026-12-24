using System.Buffers.Binary;
using Cellwright.Streaming;

namespace Cellwright.Xls.Xlsb;

/// <summary>
/// Reads the metadata part for the one thing the model needs of it: which numbers of cell
/// metadata mark an array formula as a dynamic one. How the part is built is said at
/// <see cref="CellMetadata"/>, which reads the same of a modern file.
/// </summary>
internal static class XlsbMetadataPart
{
    public static HashSet<int> ReadDynamicArrays(byte[] part)
    {
        var types = new List<string>();
        var blocks = new List<bool>();
        var numbers = new HashSet<int>();
        bool isDynamicType = false;
        bool isDynamicBlock = false;
        bool isOfCells = false;
        int number = 0;

        var reader = new Biff12Reader(part);
        while (reader.Read())
        {
            ReadOnlySpan<byte> body = reader.Record;
            switch (reader.RecordType)
            {
                case Biff12RecordType.Mdtinfo: // Flags and a version, then the name of a type.
                    types.Add(ReadName(body, 8));
                    break;

                case Biff12RecordType.BeginEsfmd: // The blocks of one type: their count, then its name.
                    isDynamicType = ReadName(body, 4) == CellMetadata.DynamicArrayType;
                    break;
                case Biff12RecordType.EndEsfmd:
                    isDynamicType = false;
                    break;

                case Biff12RecordType.BeginFmd:
                    isDynamicBlock = false;
                    break;
                case Biff12RecordType.DynamicArrayPr:
                    isDynamicBlock = body.Length > 0 && (body[0] & 0x01) != 0;
                    break;
                case Biff12RecordType.EndFmd when isDynamicType:
                    blocks.Add(isDynamicBlock);
                    break;

                case Biff12RecordType.BeginEsmdb: // Metadata of cells, or of values.
                    isOfCells = body.Length >= 8 && BinaryPrimitives.ReadUInt32LittleEndian(body[4..]) != 0;
                    break;
                case Biff12RecordType.EndEsmdb:
                    isOfCells = false;
                    break;
                case Biff12RecordType.Mdb when isOfCells:
                    number++;
                    if (HasDynamicBlock(body, types, blocks))
                        numbers.Add(number);
                    break;

                default:
                    break;
            }
        }

        return numbers;
    }

    /// <summary>
    /// Whether one of the entries under a number is a block that says "dynamic": each is a type,
    /// counted from one, and a block of that type, counted from zero.
    /// </summary>
    private static bool HasDynamicBlock(ReadOnlySpan<byte> body, List<string> types, List<bool> blocks)
    {
        for (int offset = 4; offset + 8 <= body.Length; offset += 8)
        {
            uint type = BinaryPrimitives.ReadUInt32LittleEndian(body[offset..]) - 1;
            uint block = BinaryPrimitives.ReadUInt32LittleEndian(body[(offset + 4)..]);
            if (type < types.Count && types[(int)type] == CellMetadata.DynamicArrayType &&
                block < blocks.Count && blocks[(int)block])
            {
                return true;
            }
        }

        return false;
    }

    private static string ReadName(ReadOnlySpan<byte> body, int offset) => Biff12Values.ReadString(body, ref offset);
}
