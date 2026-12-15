# Rich values: data types, in-cell images and the newer errors

Some cells hold more than a number or a string: a stock or a place from Excel's linked data
types, a picture placed *in* a cell, an error with a cause attached — and every error Excel has
added since dynamic arrays. The file format has no cell type for any of them. Each is stored
twice:

- the cell itself carries a **fallback** for readers that predate the feature — `#VALUE!` for a
  data type or an image, the bare error for an error;
- a `vm` attribute on the cell points, through `xl/metadata.xml`, into `xl/richData/`, where the
  real value lives as a typed record with named fields.

Cellwright reads that second half, shows it through `Cell.RichValue`, lets formulas reach the
fields, and writes it back intact.

## Reading

```csharp
Workbook book = await Workbook.LoadAsync("portfolio.xlsx");
Cell cell = book.Sheets[0].Cell("A2");

cell.Value;                 // #VALUE! — the fallback, what a plain reader sees
RichValue? rich = cell.RichValue;
rich?.Kind;                 // RichValueKind.Entity
rich?.Text;                 // "MICROSOFT CORPORATION (XNAS:MSFT)"
rich?.FieldNames;           // "Price", "Change", "52 week high", …

if (rich is not null && rich.TryGetField("Price", out RichField price))
    Console.WriteLine(price.Value.GetNumber());
```

| `Kind` | What it is | Where to look |
| --- | --- | --- |
| `Entity` | A linked data type | `Text`, `FieldNames`, `TryGetField` |
| `Error` | An error with detail, or one newer than the format | `Value` is the error |
| `FormattedNumber` | A number that carries its own format | `Value` is the number |
| `Image` | A picture held as the cell's value | `Text` (alternative text), `Address` for a web image |
| `Hyperlink` | A link held as a value | `Text`, `Address` |
| `Array` | A rectangle of values inside another rich value | `Rows`, `Columns`, `Items` |
| `Other` | A shape with no name here | `TypeName` and the fields |

A field is a `RichField`: a plain `Value`, or another `RichValue` nested inside — a data type's
field may itself be a data type, an image or an array.

`Cell.RichValue` is `null` for an ordinary cell, and becomes `null` again as soon as the cell is
given another value: the rich value belonged to what the cell held, not to its address. Moving
the cell with inserted or deleted rows keeps it; copying a sheet within the workbook copies it.

## The newer errors

`#SPILL!`, `#CALC!`, `#FIELD!`, `#CONNECT!`, `#BLOCKED!` and `#UNKNOWN!` are rich values too, and
this is the part that matters to every workbook with a dynamic array, not only to ones with data
types. **Excel refuses to open a file whose cell spells one of them as text.** It accepts
`<v>#DIV/0!</v>` and the other seven classic literals, and for anything newer expects what it
writes itself:

```xml
<c r="C1" t="e" vm="1"><v>#VALUE!</v></c>
```

with value metadata leading to an `_error` rich value whose `errorType` names the real error.

Both directions are handled without the caller doing anything:

- On load, a cell whose rich value is an error shows that error. `cell.Value` is `#SPILL!`, not
  the `#VALUE!` written in the cell.
- On save, a cell holding one of these errors — computed by the engine or assigned with
  `CellValue.Error(ExcelError.Calc)` — gets the fallback, the `vm` index and the rich value. The
  streaming `XlsxWriter` does the same. The parts are created when the workbook has none and
  appended to when it has.

Versions before this wrote the literal. A workbook saved by them with a blocked spill or an empty
`FILTER` in it does not open in Excel at all.

The file numbers these errors differently from `ERROR.TYPE`: `errorType` 8 is `#SPILL!`, 9
`#CONNECT!`, 10 `#BLOCKED!`, 11 `#UNKNOWN!`, 12 `#FIELD!`, 13 `#CALC!`, while `ERROR.TYPE` answers
one higher for each. Excel has further types this library has no name for — `#BUSY!`,
`#TIMEOUT!`, the Python errors. Such a cell shows its fallback here and keeps its rich value, so
it is written back as it arrived.

## In formulas

`FIELDVALUE(A2,"Price")` and the dot notation `A2.Price` — which Excel stores as
`_FV(A2,"Price")` — read a field of a data type:

```csharp
sheet.Cell("B2").SetFormula("FIELDVALUE(A2,\"Price\")");
book.Calculate();
```

- A field the record does not have is `#FIELD!`, as is asking a cell that is not a data type.
- A field that is an array spills; a field that is another data type can be asked again:
  `FIELDVALUE(FIELDVALUE(A2,"Headquarters"),"Population")`.
- A range as the first argument answers cell by cell.
- Field names compare without regard to case.

Everywhere else a data type behaves as its fallback: `A2+1` is `#VALUE!`, which is also what
Excel answers.

**Nothing is fetched.** The fields are the ones Excel saved into the file the last time it
refreshed the data. A field Excel would download on demand is not there and answers `#FIELD!`;
a price is as old as the file. For the same reason a recalculated result can differ from the
cached one: a cell cached as `#CONNECT!` — the author's Excel could not reach the service at
that moment — is computed here from the record that was saved.

## Writing

The rich data of a loaded workbook is read-only: there is no API to build a data type or put
an image into a cell's value, and `RichValue` has no setters. What save guarantees is that
nothing is lost:

- The `xl/richData/` parts travel byte for byte, with every record Excel wrote, including the
  ones this library has no name for.
- Each cell that still holds the value it was loaded with is written with a `vm` pointing at
  the same rich value. The index is worked out again at save time, so it stays right when
  errors were added to the same parts.
- A cell that was overwritten loses its `vm`; its record stays in the part, unreferenced, which
  Excel tolerates.

This needs the original package, so it applies with `LoadOptions.PreserveUnknownParts` left on
(the default). With it off, the model still answers `Cell.RichValue` and `FIELDVALUE` for the
session, but a saved file carries only the fallbacks — except errors, which are always written
properly.

A workbook whose rich data cannot be parsed loads with a `BadRichData` warning. Its cells keep
their fallbacks and their original `vm` attributes, and the parts are written back untouched.

## What is not covered

- Rich values are not read from `.xls` — the format predates them — or from `.xlsb`.
- Saving to `.xls` writes the fallback. The old format has no code for the newer errors
  either; they become `#VALUE!` there, which is what Excel itself writes when asked to save
  them as `.xls`.
- Images in cells are exposed as values (`Kind`, alternative text, address), not as pictures:
  `Worksheet.Pictures` lists floating pictures only.
- Converting a workbook with data types to PDF, CSV or Markdown renders the fallback.
