"""Packs the Unicode tables of PCRE2 into the resource that the regular expressions of
Cellwright.Formulas read.

    python -I eng/unicode/generate.py <pcre2>/src src/Cellwright.Formulas/Patterns/UnicodeData.bin

Excel matches with PCRE2 and therefore with the edition of Unicode that PCRE2 was built with. The
tables of .NET change with the runtime, so they cannot stand in for it. Take the sources of the
release that Excel uses; docs/formulas.md names it.

The resource is one Deflate stream of little-endian numbers, in the order of the calls at the end.
"""
import re
import struct
import sys
import zlib
from pathlib import Path


def enums(text):
    """The values of the names in the enumerations of pcre2_ucp.h."""
    values = {}
    for body in re.findall(r"enum \{(.*?)\};", text, re.S):
        names = re.findall(r"\bucp_\w+", re.sub(r"/\*.*?\*/", "", body, flags=re.S))
        values.update({name: number for number, name in enumerate(names)})
    return values


def table(text, name):
    """The body of the array of that name."""
    body = re.search(r"PRIV\(" + name + r"\)\[\] = \{(.*?)\n\};", text, re.S).group(1)
    return re.sub(r"/\*.*?\*/", "", body, flags=re.S)


def numbers(text, name):
    body = table(text, name).replace("NOTACHAR", "0xffffffff")
    return [int(value.rstrip("u"), 0) for value in re.findall(r"-?\w+", body)]


def main(source, target):
    source = Path(source)
    data = (source / "pcre2_ucd.c").read_text("ascii")
    data = data[data.index("PRIV(unicode_version)"):]  # what is in front stands in for a build without Unicode
    names = (source / "pcre2_ucptables.c").read_text("ascii")
    known = enums((source / "pcre2_ucp.h").read_text("ascii"))
    kinds = dict(re.findall(r"#define (PT_\w+)\s+(\d+)", (source / "pcre2_internal.h").read_text("ascii")))

    out = bytearray()

    def number(value):
        out.extend(struct.pack("<I", value))

    def write(values, code):
        number(len(values))
        out.extend(struct.pack(f"<{len(values)}{code}", *values))

    records = numbers(data, "ucd_records")
    assert len(records) % 7 == 0
    fields = [records[start::7] for start in range(7)]
    for field, code in zip(fields[:4], "BBBB"):
        write(field, code)
    write(fields[4], "i")
    write([value & 0x3FF for value in fields[5]], "H")
    write([value >> 11 for value in fields[5]], "B")
    write([value & 0xFFF for value in fields[6]], "H")
    write(numbers(data, "ucd_stage1"), "H")
    write(numbers(data, "ucd_stage2"), "H")
    write(numbers(data, "ucd_caseless_sets"), "I")
    number(int(re.search(r"ucd_turkish_dotted_i_caseset\) = (\d+)", data).group(1)))
    write(numbers(data, "ucd_digit_sets")[1:], "I")
    write(numbers(data, "ucd_script_sets"), "I")
    write(numbers(data, "ucd_boolprop_sets"), "I")

    words = [word.replace("_AMPERSAND", "&").removesuffix("0")
             for word in re.findall(r"STRING_(\w+)", names[names.index("PRIV(utt_names)[]"):names.index("PRIV(utt)[] =")])]
    entries = re.findall(r"\{\s*(\d+), (PT_\w+), (\w+) \}", table(names, "utt"))
    assert len(words) == len(entries)
    offset = 0
    number(len(words))
    for word, (at, kind, value) in zip(words, entries):
        assert int(at) == offset, word
        offset += len(word) + 1
        out.extend(word.encode("ascii") + b"\0")
        out.extend(struct.pack("<BB", int(kinds[kind]), known.get(value, 0)))

    pack = zlib.compressobj(9, zlib.DEFLATED, -15)
    packed = pack.compress(bytes(out)) + pack.flush()
    Path(target).write_bytes(packed)
    print(f"{len(entries)} names, {len(records) // 7} records, {len(out)} bytes packed into {len(packed)}")


if __name__ == "__main__":
    main(*sys.argv[1:])
