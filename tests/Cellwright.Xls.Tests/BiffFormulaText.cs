using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using Cellwright.Xls.Cfb;
using Cellwright.Xls.Formulas;

namespace Cellwright.Xls.Tests;

/// <summary>
/// The formulas of an <c>.xls</c> file as text, one word for every token, so that what this
/// library writes can be held against what Excel writes.
/// </summary>
/// <remarks>
/// A letter in front of an operand is the class Excel computes it under: R hands a reference on,
/// V takes one value and A an array. A formula with a wrong letter opens and shows another
/// number, or <c>#VALUE!</c>, as soon as Excel computes it. This is a reader of its own. It shares
/// nothing with the library's but the container and the tables of function names, as a mistake
/// the two had in common would not show here. Spaces are left out, and so is the size of the
/// caches that stand in front of a union.
/// </remarks>
internal sealed class BiffFormulaText
{
    private static readonly string[] Operators =
        ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", "isect", "union", "range", "u+", "u-", "%", "()", "miss"];

    private readonly List<string> _sheets = [];
    private readonly List<string> _names = [];
    private readonly List<bool> _booksAreOwn = [];
    private readonly List<List<string>> _externalNames = [];
    private readonly List<(int Book, int First, int Last)> _links = [];

    /// <summary>The formula of every cell: <c>plain: …</c>, or <c>array: …</c> for one entered with Ctrl+Shift+Enter.</summary>
    public Dictionary<(string Sheet, CellRef Cell), string> Formulas { get; } = [];

    public static BiffFormulaText Read(byte[] file)
    {
        var text = new BiffFormulaText();
        text.ReadWorkbook(CompoundFile.Parse(file).TryReadStream("Workbook") ?? throw new InvalidDataException("No workbook stream."));
        return text;
    }

    private void ReadWorkbook(byte[] stream)
    {
        var starts = new Dictionary<int, string>();
        string sheet = "";
        (string, CellRef) last = default;
        for (int at = 0; at + 4 <= stream.Length;)
        {
            int start = at;
            int type = U16(stream, at);
            byte[] data = Take(stream, ref at);
            while (type is 0x06 or 0x221 or 0x18 && at + 4 <= stream.Length && U16(stream, at) == 0x3C)
                data = [.. data, .. Take(stream, ref at)];

            switch (type)
            {
                case 0x85: // BOUNDSHEET
                    int name = 7;
                    _sheets.Add(Characters(data, ref name, data[6]));
                    starts[(int)BinaryPrimitives.ReadUInt32LittleEndian(data)] = _sheets[^1];
                    break;
                case 0x1AE: // SUPBOOK
                    _booksAreOwn.Add(U16(data, 2) == 0x0401);
                    _externalNames.Add([]);
                    break;
                case 0x23: // EXTERNNAME
                    name = 7;
                    _externalNames[^1].Add(Characters(data, ref name, data[6]));
                    break;
                case 0x17: // EXTERNSHEET
                    for (int i = 0; i < U16(data, 0); i++)
                        _links.Add((U16(data, 2 + (6 * i)), (short)U16(data, 4 + (6 * i)), (short)U16(data, 6 + (6 * i))));
                    break;
                case 0x18: // NAME
                    name = 14;
                    _names.Add(Characters(data, ref name, data[3]));
                    break;
                case 0x809: // BOF
                    sheet = starts.GetValueOrDefault(start, sheet);
                    break;
                case 0x06: // FORMULA
                    last = (sheet, new CellRef(U16(data, 0) + 1, U16(data, 2) + 1));
                    Formulas[last] = "plain: " + Tokens(data, 22, U16(data, 20));
                    break;
                case 0x221: // ARRAY
                    Formulas[last] = "array: " + Tokens(data, 14, U16(data, 12));
                    break;
            }
        }
    }

    private string Tokens(byte[] data, int at, int length)
    {
        var words = new List<string>();
        var behind = new List<int?>();
        int end = at + length;
        while (at < end)
        {
            int token = data[at++];
            string of = token < 0x20 ? "" : (token >> 5) switch { 1 => "R:", 2 => "V:", 3 => "A:", _ => "?:" };
            int kind = token < 0x20 ? token : (token & 0x1F) | 0x20;
            switch (kind)
            {
                case 0x01: // the formula stands in the ARRAY record behind this one
                    at += 4;
                    break;
                case >= 0x03 and <= 0x16:
                    words.Add(Operators[kind - 3]);
                    break;
                case 0x17:
                    int count = data[at++];
                    words.Add($"\"{Characters(data, ref at, count)}\"");
                    break;
                case 0x19:
                    Attribute(data, ref at, words);
                    break;
                case 0x1C:
                    words.Add(Error(data[at++]));
                    break;
                case 0x1D:
                    words.Add(data[at++] == 0 ? "FALSE" : "TRUE");
                    break;
                case 0x1E:
                    words.Add(U16(data, at).ToString(CultureInfo.InvariantCulture));
                    at += 2;
                    break;
                case 0x1F:
                    words.Add(Number(data, at));
                    at += 8;
                    break;
                case 0x20:
                    behind.Add(words.Count);
                    words.Add(of);
                    at += 7;
                    break;
                case 0x21:
                    words.Add(of + PtgFunctions.GetName((ushort)U16(data, at)));
                    at += 2;
                    break;
                case 0x22:
                    int index = U16(data, at + 1);
                    words.Add($"{of}{(index == 255 ? "call" : PtgFunctions.GetName((ushort)index))}/{data[at]}");
                    at += 3;
                    break;
                case 0x23:
                    words.Add(of + Name(_names[U16(data, at) - 1]));
                    at += 4;
                    break;
                case 0x24:
                    words.Add(of + Cell(data, at, at + 2));
                    at += 4;
                    break;
                case 0x25:
                    words.Add($"{of}{Cell(data, at, at + 4)}:{Cell(data, at + 2, at + 6)}");
                    at += 8;
                    break;
                case 0x26 or 0x27:
                    if (kind == 0x26)
                        behind.Add(null);
                    words.Add(of + "mem");
                    at += 6;
                    break;
                case 0x29:
                    words.Add(of + "mem");
                    at += 2;
                    break;
                case 0x2A or 0x2B:
                    words.Add(of + "#REF!");
                    at += kind == 0x2A ? 4 : 8;
                    break;
                case 0x39:
                    (int book, _, _) = _links[U16(data, at)];
                    words.Add(of + (_booksAreOwn[book] ? "own!" + _names[U16(data, at + 2) - 1] : Name("_xlfn." + AddInFunctions.Translate(_externalNames[book][U16(data, at + 2) - 1]))));
                    at += 6;
                    break;
                case 0x3A:
                    words.Add($"{of}{Sheets(U16(data, at))}!{Cell(data, at + 2, at + 4)}");
                    at += 6;
                    break;
                case 0x3B:
                    words.Add($"{of}{Sheets(U16(data, at))}!{Cell(data, at + 2, at + 6)}:{Cell(data, at + 4, at + 8)}");
                    at += 10;
                    break;
                case 0x3C or 0x3D:
                    words.Add(of + Sheets(U16(data, at)) + "!#REF!");
                    at += kind == 0x3C ? 6 : 10;
                    break;
                default:
                    throw new InvalidDataException($"Token {token:X2} behind {string.Join(' ', words)}.");
            }
        }

        // The values of the constants and the rectangles of the unions follow in their order.
        foreach (int? constant in behind)
        {
            if (constant is { } word)
                words[word] += Constant(data, ref at);
            else
                at += 2 + (8 * U16(data, at));
        }

        return string.Join(' ', words);
    }

    /// <summary>A jump is written with the number of bytes it goes over: a wrong one is a wrong answer too.</summary>
    private static void Attribute(byte[] data, ref int at, List<string> words)
    {
        int flags = data[at];
        int value = U16(data, at + 1);
        at += 3;
        if ((flags & 0x04) != 0)
        {
            var jumps = new List<int>();
            for (int i = 0; i <= value; i++, at += 2)
                jumps.Add(U16(data, at));
            words.Add("choose>" + string.Join(',', jumps));
        }
        else if ((flags & 0x40) == 0)
        {
            words.Add((flags & 0x02) != 0 ? $"if>{value}" : (flags & 0x08) != 0 ? $"goto>{value}" : (flags & 0x10) != 0 ? "SUM" : "volatile");
        }
    }

    private static string Constant(byte[] data, ref int at)
    {
        int columns = data[at] + 1;
        int rows = U16(data, at + 1) + 1;
        at += 3;
        var text = new StringBuilder("{");
        for (int i = 0; i < rows * columns; i++)
        {
            if (i > 0)
                text.Append(i % columns == 0 ? ';' : ',');
            int type = data[at++];
            if (type == 2)
            {
                int count = U16(data, at);
                at += 2;
                text.Append('"').Append(Characters(data, ref at, count)).Append('"');
                continue;
            }

            text.Append(type switch { 1 => Number(data, at), 4 => data[at] == 0 ? "FALSE" : "TRUE", 16 => Error(data[at]), _ => "?" });
            at += 8;
        }

        return text.Append('}').ToString();
    }

    /// <summary>
    /// Functions younger than the format are called by name. So are those of the Analysis ToolPak,
    /// which Excel looks up in an add-in under the name of its own language.
    /// </summary>
    private static string Name(string name) =>
        name.StartsWith("_xlfn.", StringComparison.Ordinal) ? "function " + name["_xlfn.".Length..] : "name " + name;

    private string Sheets(int link)
    {
        (int book, int first, int last) = _links[link];
        if (!_booksAreOwn[book])
            return "other";
        string start = first < 0 ? "#REF" : _sheets[first];
        return first == last ? start : start + ":" + _sheets[last];
    }

    private static string Cell(byte[] data, int row, int column)
    {
        int marked = U16(data, column);
        string letters = new CellRef(1, (marked & 0x3FFF) + 1).ToString()[..^1];
        return ((marked & 0x4000) != 0 ? "" : "$") + letters +
            ((marked & 0x8000) != 0 ? "" : "$") + (U16(data, row) + 1).ToString(CultureInfo.InvariantCulture);
    }

    private static string Error(int code) => code switch
    {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        _ => $"error {code}",
    };

    private static string Number(byte[] data, int at) =>
        BinaryPrimitives.ReadDoubleLittleEndian(data.AsSpan(at)).ToString("R", CultureInfo.InvariantCulture);

    private static string Characters(byte[] data, ref int at, int count)
    {
        bool isWide = (data[at++] & 1) != 0;
        int bytes = isWide ? count * 2 : count;
        string text = (isWide ? Encoding.Unicode : Encoding.Latin1).GetString(data, at, bytes);
        at += bytes;
        return text;
    }

    private static byte[] Take(byte[] stream, ref int at)
    {
        int length = U16(stream, at + 2);
        byte[] data = stream[(at + 4)..(at + 4 + length)];
        at += 4 + length;
        return data;
    }

    private static int U16(byte[] data, int at) => BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at));
}
