# Specification conformance

The library is written against normative documents, not by observing files in the wild. This page
lists which documents apply, what has been verified line by line, and where Excel diverges from the
standard — because in those places the correct answer is Excel's, not the standard's.

## Reference documents

| Document | What we implement from it |
| --- | --- |
| ISO/IEC 29500-1 (ECMA-376 Part 1) | SpreadsheetML: workbook, sheet, style, and formula markup; external links and their cache (§18.14); functions §18.17.7 — 354 of 356 |
| ISO/IEC 29500-1, DrawingML | Pictures and anchors (§20.5), theme schema (§20.1.6.2), tint (§18.8.3) |
| ECMA-376 Part 2 | OPC: part names, content types, relationships |
| ISO/IEC 29500-3 | Markup Compatibility: `Ignorable`/`mc:AlternateContent` passthrough, `MustUnderstand` diagnostics; `Choice`/`Fallback` branch selection is not performed |
| MS-XLSX | Office extensions on top of 29500 (`x14`, `x15`) |
| MS-XLS | Binary `.xls`: BIFF8 records, Ptg tokens |
| MS-XLSB | Binary `.xlsb`: BIFF12 records, Ptg tokens, data validation, comments, conditional formats, tables |
| MS-OFFCRYPTO | Five read schemes (XOR, RC4, RC4 CryptoAPI, standard, agile); password-protected package write — agile |
| MS-CFB | Compound-file container: read v3/v4, write v3, FAT/DIFAT/miniFAT and chain-cycle protection |
| MS-ODRAW | Office Art layer in `.xls`: BLIP store, picture shapes, anchors |
| MS-OSHARED | `.xls` hyperlinks: OLE monikers |
| MS-OLEPS | `.xls` document properties: property set streams |
| MS-OVBA | VBA source extraction |
| GitHub Flavored Markdown Spec | Markdown export: tables and separator row (§4.10) |
| CommonMark (within GFM) | Backslash escaping (§6.1), links and images (§6.6, §6.7) |
| MS-OI29500 | Office deviations from the standard — section below |

Open Microsoft specification revisions are tracked: last review — MS-XLSB 21.1 (2025-11-13) and
MS-OFFCRYPTO 14.0 (2026-02-17). MS-XLSB major release 21.0 added only pivot-table records
(`BrtSxvdSubtotal*`, `BrtPivotRuleFilterSubtotal*`, `BrtPivotCacheDataSource`) — the reader skips
them like any unrecognized record number; MS-OFFCRYPTO 14.0 added OneNote sections. Neither affects
implemented areas.

## Where Excel diverges from the standard

MS-OI29500 documents 203 functions whose Office behavior differs from 29500. One hundred seven are
implemented here. Each deviation is checked in
[ConformanceTests.cs](../tests/Cellwright.Formulas.Tests/ConformanceTests.cs); of thirty tested
assertions, twenty-one already passed before the review and nine required fixes.

The library follows Excel everywhere, not the standard: the file was written by Excel and opened
by someone who expects Excel's answer. Where the two disagree, reading by the standard gives a
defensible result, but not the one in the cell.

| Function | Standard | Excel (and us) | Section |
| --- | --- | --- | --- |
| `CEILING`, `FLOOR` | Rounds toward zero when signs differ | `#NUM!` for a positive number with a negative step; a negative number with a positive step is calculated | 2.1.895, 2.1.954 |
| `LOG` | Does not specify base 1 | `#DIV/0!` | 2.1.986 |
| `POWER(0,0)` | `#DIV/0!` | `#NUM!` | 2.1.1018 |
| `PMT` when `nper=0` | Unspecified | `#NUM!`; the notes say `#DIV/0!`, Excel 16.0 does not | 2.1.1016 |
| `XNPV` when `rate<=0` | Unspecified | `#NUM!` | 2.1.1071 |
| `INDIRECT` longer than 255 characters | Unspecified | `#VALUE!` | 2.1.974 |
| `PERCENTILE` of an empty array | Undefined | `#NUM!` | 2.1.1014 |
| `DAYS360`, end of February | Moves only the 31st | Moves end of February too | 2.1.923 |
| `ADDRESS` when row or column < 1 | `#NUM!` | `#VALUE!` | 2.1.877 |
| `MATCH` with no match | `#NUM!` | `#N/A` | 2.1.990 |
| `SUMPRODUCT` of mismatched shapes | `#NUM!` | `#VALUE!` | 2.1.1049 |
| `MID`, `FIND`, `SEARCH`, `REPLACE` | Zero-based positions | One-based | 2.1.992, 2.1.950, 2.1.1037, 2.1.1029 |
| `STDEV`, `VAR` with one value | Unspecified | `#DIV/0!` | 2.1.1042, 2.1.1062 |
| `HOUR` | Range 0–59 | Range 0–23 | 2.1.962 |
| `POISSON` with mean 0 | `#NUM!` | Calculates | 2.1.1017 |
| `CLEAN` | Removes U+0000–001F | Also removes U+0080–009F | 2.1.898 |
| Text longer than 32,767 characters | Unspecified | `#VALUE!` | 2.1.868 |
| `#GETTING_DATA` | Not an error value | Is an error value | 2.1.869 |

The remaining deviations among the 107 are editorial: the standard does not name the angle unit, or
says "count" where it means "sum", or requires an iterative method where Office may calculate
differently. Behavior does not depend on them.

## What only Excel could say

Some behaviour is in no document: the schema allows a file that Excel rejects, or two documents
are silent on the order something happens in. These facts were established by handing Excel
16.0 (build 20326) purpose-built files and reading back what it did, and each is held by a test.
They are listed here because nothing short of repeating the experiment would rediscover them.

| Fact | Consequence here |
| --- | --- |
| A cell may spell only `#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!`, `#N/A`, `#GETTING_DATA` and `#BUSY!` in `<v>`. A file with `<v>#SPILL!</v>`, `#CALC!`, `#FIELD!`, `#CONNECT!`, `#BLOCKED!` or `#UNKNOWN!` is refused outright, though `ST_CellType` `e` puts no limit on the text | Those errors are written as `#VALUE!` plus an `_error` rich value — [rich-data.md](rich-data.md) |
| An `_error` rich value names its error by `errorType`: 8 `#SPILL!` through 13 `#CALC!`, not the numbers `ERROR.TYPE` gives. Types 7 and 21 make the file unreadable; several others fall back to the cell's own `#VALUE!` | Only 8–13 are written. On read 3, 4, 6 and 8–13 are resolved; any other type keeps the cell's fallback and its rich value |
| `mc:AlternateContent` and `xr:revisionPtr` in `workbook.xml` must stay right after `workbookPr`. After `calcPr` the file is refused | Unknown workbook markup returns to the gap it came from — [worksheet.md](worksheet.md#preserving-foreign-files) |
| A spilled cell stored as a shared string (`t="s"`) shows `#VALUE!` until recalculated | Spilled text is written `t="str"` |
| Whether a formula is a dynamic array is decided when it is entered, from its shape, not from its result | A one-cell dynamic formula is still written `t="array"` with `cm` — [formulas.md](formulas.md#what-happens-to-the-file) |
| With iteration on, cells are evaluated sheet by sheet in alphabetical order of sheet names, then row by row; tab order and `calcChain` play no part. With it off, a cycle and everything downstream of it keep their previous values | [formulas.md](formulas.md#circular-references-and-iteration) |
| In `.xls` the calculation settings are read from the sheet substreams, never from the globals, and the last sheet wins | [xls.md](xls.md#what-is-written) |
| Saved as `.xls`, every error newer than the format becomes `#VALUE!` | Same mapping on write |
| A formula loaded from `.xls` is computed by its tokens alone, down to the class of each operand. One asked for as a value where Excel stores an array opens without complaint and shows another number | The classes are written as Excel writes them — [xls.md](xls.md#how-formulas-are-stored) |
| A `NAME` or `ARRAY` record continued in a `CONTINUE` record makes the `.xls` unreadable, and a text constant torn between two records crashes Excel | Such a name is left out and such a formula kept as its value, with a warning |
| A defined name that calls a table by its bare name, `ROWS(Sales)`, makes the `.xlsx` unreadable, while a cell shows `#NAME?` for it | Written `Sales[]` — [formulas.md](formulas.md#what-happens-to-the-file) |
| A conditional format or a validation with a reference to a table makes the `.xlsx` unreadable, however it is spelled | Nothing is changed on write; use a defined name — [worksheet.md](worksheet.md#data-validation) |
| The rules over several ranges count from the top-left cell of the rectangle around all of them, not from the first range | The same in evaluation and PDF export |
| A sheet name that looks like a reference or a logical value (`R2D2`, `c5x`, `TRUE`), or holds a character such as `€` or a no-break space, makes the file unreadable without apostrophes | They are added to formulas on write |
| `HOUR`, `MINUTE` and `SECOND` add half a second to the number, then take off the day, the hours, the minutes and the seconds one after another. A single product with 86,400 rounds other halves up: `SECOND(1777.5/86400)` is 37, `SECOND(39094.5/86400)` is 35 | The same steps in the same order |
| The addition or subtraction a formula ends with is 0 when its result lies 50 binary places below what stood on its left. `=0.1+0.2-0.3` is 0, `=(0.1+0.2-0.3)` is not. `SUM` and `AVERAGE` do so at their last number, `SUMIF` and `SUMPRODUCT` never | The same — [formulas.md](formulas.md#excel-semantics-implemented-deliberately) |
| `ACCRINT` counts from the coupon date before the first interest date, both ways, and not in the quasi-coupon periods of 29500 | The same — [formulas.md](formulas.md#securities) |
| In a 1904 workbook the functions of the Analysis ToolPak get the day after the one given, so 31 August is no end of a month to them | The same, because amounts depend on it |
| `INDIRECT` takes a defined name only when the name stands for a reference that is written out, a spill or a table, not for a formula that returns one | `#REF!` for the others |
| `[$-419]mmmm` shows the same names on every machine, `Март` by itself; `[$-FC19]d mmmm` shows them as they stand beside a day, `6 марта` | A table of the names of 107 languages — [styles.md](styles.md#languages-of-months-and-days) |
| In a `TEXT` format typed under a locale that groups with a space, a space after a digit placeholder scales by a thousand like any group separator | [styles.md](styles.md#localized-formats-in-text) |

## Where we deliberately depart from the letter of the standard

- **Packages are always written transitional.** Strict files are read, but on save unrecognized
  parts are dropped: mixing two conformance classes in one package is forbidden (29500-1 §2.2).
- **Part names are compared ASCII case-insensitively**, as 29500-2 §6.2.2.3 requires, not via the
  platform's `OrdinalIgnoreCase`. The difference is not academic: a shared folding rule maps Kelvin
  sign U+212A to K, and two different package parts become one.
- **`calcChain.xml` is ignored and not created**: our own dependency graph is built from formulas,
  not from Excel's calculation-order cache.
- **Markdown escaping does not escape every punctuation character**, although §6.1 allows it —
  only what breaks structure: pipe, backslash, and line break. A source where every asterisk is
  backslash-escaped is unreadable, and Markdown is chosen for its source — see
  [markdown.md](markdown.md).

## How conformance is verified

The specification says what to expect; a corpus says what actually appears. Neither alone is
enough — files diverge from the spec, and the corpus does not cover corners that simply are not in
it.

- **Line-by-line verification** where a mistake does not throw: all cryptography, BIFF12 record
  framing, moniker structure. Such code "works" on the corpus and silently lies on a file outside it.
- **Corpus oracles**: cell values against ExcelDataReader (49.8 million comparisons for `.xls`,
  296 thousand for `.xlsb`), formula text against NPOI, hyperlinks against NPOI, document properties
  against NPOI (2,199 comparisons), images against NPOI (337 placements in `.xls`, 151 in xlsx),
  theme colors against NPOI (1,428 slots), our encrypted package — against NPOI and ExcelDataReader
  together.
- **Synthetic fixtures** where the corpus is silent: hyperlink flag combinations nobody saved,
  encryption descriptors with foreign algorithms, packages with part names at the edge of the rules.

## Encrypted-package mutation checks

The encrypted-write integrity test checks for `PackageIntegrityFailed` after a
ciphertext mutation. Fresh salts and keys make the downstream damage vary: a
mutation may break ZIP framing or XML inside an otherwise readable ZIP entry.
The test accepts either parsing failure while still requiring the integrity
diagnostic; the particular parser exception is not the integrity assertion.

## Holding the formula oracle to a baseline

`ExcelOracleTests` recalculates real workbooks and compares the result with the values Excel cached.
An agreement percentage alone can hide a regression: it improves if comparable formulas simply
disappear. On the pinned corpus the test therefore compares its exact result with
`tests/Cellwright.Formulas.Tests/oracle-baseline.txt`: the file count, skipped files, the total number
of formulas considered, and every mismatch and unsupported function by file, sheet and cell.

Any difference fails, better or worse, so a new failure cannot hide behind a fix. When a change is
intended, review the diff and refresh the baseline:

```bash
CELLWRIGHT_CORPUS_ROOT=/path/to/corpus CELLWRIGHT_TEST_CULTURE=ru-RU CELLWRIGHT_UPDATE_ORACLE_BASELINE=1 \
  dotnet test tests/Cellwright.Formulas.Tests -c Release --filter "FullyQualifiedName~ExcelOracleTests"
```

Without `CELLWRIGHT_CORPUS_ROOT` the baseline is not applied, because sibling-repository discovery
finds whatever happens to be unpacked. The percentage check still applies.
