# Formulas (Cellwright.Formulas)

The `Cellwright.Formulas` package adds formula evaluation to the document model: a parser,
an executor, and incremental recalculation over the dependency graph. The core knows nothing
about the engine — referencing the package does not change behavior for callers that do not
use it.

## Quick start

```csharp
using Cellwright;
using Cellwright.Formulas;

var book = Workbook.Create();
Worksheet sheet = book.Sheets.Add("Report");
sheet["A1"] = 10;
sheet["A2"] = 20;
sheet.Cell("A3").SetFormula("SUM(A1:A2)*1.2");

CalculationSummary summary = book.Calculate();
Console.WriteLine(sheet["A3"].GetNumber());  // 36
Console.WriteLine(summary);                  // 1 cell(s) in 0.3 ms, 0 error(s), 0 circular
```

Calculation is explicit: you call `Calculate()`, as in EPPlus and ClosedXML. The first call
computes everything; later calls recompute only what changed, plus volatile formulas and
everything that depends on them.

```csharp
sheet["A1"] = 100;
book.Calculate();                                   // only A3 is recalculated
book.Calculate(new CalculateOptions { Force = true }); // force a full recalculation
```

Additionally:

```csharp
// One-off evaluation of an expression that is not stored anywhere
CellValue total = book.Evaluate("SUM(Report!A1:A2)*1.2");
CellValue local = sheet.Evaluate("A1+1", originCell: "B5"); // relative refs from B5
CellValue copied = sheet.EvaluateCopied(                 // formula copied B1 -> B500
    "$A1>0", new CellRef(1, 2), new CellRef(500, 2));

// Value with lazy recalculation
double value = sheet.Cell("A3").CalculatedValue.GetNumber();

// Diagnostics and cancellation
book.Calculate(new CalculateOptions
{
    OnWarning = w => log.Warn(w),      // cycles, broken formulas, refs to deleted sheets
    CancellationToken = token,
});
```

`Calculate` is synchronous: the work is entirely CPU-bound, and wrapping it in `Task` would
be misleading. `Workbook` is not thread-safe; the engine is single-threaded.

`EvaluateCopied` keeps the original formula text as the compiled-program cache key and applies the
row/column copy offset only while executing it. This is the intended callback for conditional
formatting over a large range: mixed references retain their `$` axes without creating one
translated formula string and one cached program per target. Each public call is an independent
calculation pass; volatile `NOW()`/`TODAY()` values are therefore frozen within a call, not across a
caller-managed loop of calls.

## Table references and local names

```csharp
sheet.Tables.Add(new ExcelTable
{
    Name = "Sales",
    Range = RangeRef.Parse("A1:D100"),
    Columns = ["Item", "Qty", "Price", "Amount"],
    HasTotalsRow = true,                                    // row 100
});

sheet.Cell("D5").SetFormula("[@Qty]*[@Price]");             // current row, inside the table
sheet.Cell("D100").SetFormula("SUBTOTAL(109,Sales[Amount])");

sheet.Cell("F1").SetFormula("SUM(Sales[Amount])");          // column body
sheet.Cell("F2").SetFormula("Sales[[#Totals],[Amount]]");   // totals row, here D100
sheet.Cell("F3").SetFormula("SUM(Sales[[Qty]:[Amount]])");  // several adjacent columns

// LET evaluates an expression once and gives it a name
sheet.Cell("F4").SetFormula("LET(total,SUM(Sales[Amount]),IF(total>0,total,\"no data\"))");

// TEXT renders a value with a number format
sheet.Cell("F5").SetFormula("\"Total: \"&TEXT(F1,\"#,##0.00\")");
```

Inserting a row leaves the structured reference text intact. Adding, removing or resizing
a table rebuilds its dependencies on the next `Calculate()`. Editing a text header also
retargets references to that column. Replacing a shared formula or one of its members
separates the group into independent formulas first, so a later calculation or save keeps
your edit and the other members still calculate relative to their own addresses.

## How a formula reads a range

A function made for one value is run once for every value of a range or an array it is given, and
answers with an array, as in Excel since dynamic arrays:

```csharp
sheet.Cell("E1").SetFormula("SUM(IF(A1:A9>0,A1:A9*B1:B9))"); // one number out of nine rows
sheet.Cell("F1").SetFormula("LEN(A1:A9)");                   // fills F1:F9
sheet.Cell("G1").SetFormula("A1:A9");                        // a bare range fills cells too
sheet.Cell("H1").SetFormula("@A1:A9");                       // one value, the one of row 1
```

Before dynamic arrays the same text meant something else: where a function takes one value, a range
gave the cell in the formula's own row or column. Old workbooks are full of formulas that rely on
it, so a formula is read according to where it comes from:

| A formula | is read |
| --- | --- |
| entered with `SetFormula` | as Excel takes what is typed today |
| of a file, stored there as a dynamic array | the same way |
| of a file, stored as an array formula (Ctrl+Shift+Enter) | over whole ranges; the result fills the cells the formula was entered over, no more and no fewer |
| of a file, stored as neither | the old way, one value where one belongs |
| given to `Evaluate`, or of a conditional format | over whole ranges; the answer is the first value |

`.xls` has no dynamic arrays: Excel saves them there as array formulas, and as such they come back.
A plain formula of a file that shows the array of `FILTER`, `SORT` or another function older
versions did not have is read as a dynamic one. Excel never writes one like that, other programs do.

What to look out for:

- `cell.Formula` does not say how it is read. Excel opens an old formula with an `@` in every
  place where it takes one value; here the text stays as it is in the file. So
  `cell.SetFormula(cell.Formula)` can change the result: the formula is entered anew, and a range
  in it now counts as a whole. Write the `@` to keep the old meaning.
- An array fills the cells below and beside its formula. `Cell.SpillRange` names the rectangle and
  `Cell.IsSpilled` tells a filled cell from others. Anything in the way makes the whole formula
  `#SPILL!`, since a truncated array would read as the answer: an occupied cell, a merge, another
  array, the end of the sheet. Once the way is free, the next calculation fills it. A reference
  `A1#` covers the rectangle and follows it.
- Writing into a filled cell keeps what was written: the formula answers `#SPILL!` at the next
  calculation and the other cells are cleared.
- Excel refuses to change a part of an array formula entered with Ctrl+Shift+Enter. Here an edit of
  its first cell ends it, an edit of any other cell leaves it only the first one. Rows and columns
  inserted into it are filled as well. `SetFormula` cannot enter such a formula, and nothing needs
  it: the same text computes the same without.
- A whole column is computed as far as the sheet is in use, and the blank rest still counts:
  `SUM((A:A="")*1)` is over a million. A result as long as the sheet fits only into row 1. It is
  shown there down to the last row in use, without a million cells after it.

## Functions passed by name

```csharp
sheet.Cell("F1").SetFormula("BYROW(A1:C9,SUM)");             // the same as LAMBDA(r,SUM(r))
sheet.Cell("G1").SetFormula("LET(f,MAX,f(A1:C9))");
sheet.Cell("H1").SetFormula("GROUPBY(A1:A9,C1:C9,HSTACK(SUM,COUNT))");
```

A word is a function where one is of use: as the last argument of `BYROW`, `BYCOL`, `MAP`, `REDUCE`,
`SCAN` and `MAKEARRAY`, as the function of `GROUPBY` and `PIVOTBY`, as a value in `LET`, and handed to a
`LAMBDA` or a name. It may stand inside of `HSTACK`, `VSTACK`, `IF` and `CHOOSE` there. A name or a
table of the workbook with the same letters comes first. Anywhere else the word is a name, and
`#NAME?` if there is none. `_xleta.SUM` means the function wherever it stands. That is also how to
pass `LOG10`, which would be a cell. A [streaming writer](streaming.md) does not know the names of the
workbook yet, so it leaves a word in `LET` or behind a `LAMBDA` alone: write `LET(f,_xleta.MAX,…)` there.

A cell cannot show a function. One that is left as the result is `#CALC!`.

## Trimmed ranges

A point beside the colon leaves out the empty rows and columns at that end: `A1:.C99` those below and
to the right, `A1.:C99` those above and to the left, `A1.:.C99` both. `SUM(A:.A)` works on whole
columns. `TRIMRANGE(A1:C99,3,0)` says rows and columns apart. The result is a reference, so `ROW`,
`OFFSET` and `SUMIF` take it, and it moves with inserted rows like any other.

Empty is a cell with nothing in it. One with a formula that shows `""` is not. A range with nothing
in it is `#REF!`. The points belong to the range as it is written: `INDEX(…):.C99` is refused, as in
Excel.

## Tables by group

```csharp
sheet.Cell("F1").SetFormula("GROUPBY(A1:B99,D1:D99,SUM,3,2)");             // headings, subtotals
sheet.Cell("K1").SetFormula("PIVOTBY(A1:A99,B1:B99,D1:D99,PERCENTOF,,,,,,,1)");
```

`GROUPBY` and `PIVOTBY` follow Excel in all their arguments: 3,048 calls were compared, over
a thousand of them with data and arguments drawn at random. What Microsoft's description leaves out:

- **Headings** are found by the first column of values when the argument is left out: its first cell
  is a text and no other is. A column of texts has none. One that is mixed in any other way is
  `#VALUE!`. Headings found like this are shown only beside those of several functions, as in
  `HSTACK(SUM,COUNT)`; otherwise ask for them with 3.
- **Groups are equal** as `=` has it, so `North` and `NORTH` are one. The label is the one that comes
  first. Blank keys come last.
- **A sort by a column of values** goes by the total of the group. The number is the place among the
  columns of keys and values together, negative for the other direction. It also brings the subtotals
  of every level with it, unless the argument for totals says how many there should be. With
  `field_relationship` 1 groups with equal totals are not in alphabetical order: the first part of
  every group comes first, then the second ones.
- **A filter** may leave out the row of headings or have anything there, its own heading as well:
  `GROUPBY(A1:A9,B1:B9,SUM,3,,,C1:C9)`. Elsewhere a text or an error is `#VALUE!`.
- **`LAMBDA(a,b,…)`** gets the values of the group in `a` and those it is compared to in `b`: all of
  them in `GROUPBY`, and in `PIVOTBY` the column, the row, everything, or the group above in either
  direction, as the last argument says. `PERCENTOF` is such a function.
- **Several columns of values and one function**: `PIVOTBY` leaves the columns of totals empty, as in
  Excel, but sorts the rows by what belongs there. `HSTACK(SUM,SUM)` fills them.
- **The words** are in English: `Total`, `Grand Total`, `Row Field 1`, `Value 1`, `CUSTOM` for a
  `LAMBDA`, and the names of functions. Excel writes them in the language of its interface, so a
  formula that looks for `"Total"` in the result finds it only in an English one.

Whole columns cost what is in use. A hundred thousand rows take about a tenth of a second.

## Regular expressions

`REGEXTEST`, `REGEXEXTRACT` and `REGEXREPLACE`, and `XLOOKUP` and `XMATCH` with match mode 3, are PCRE2
in Excel, version 10.46 by its answers. The expressions of .NET differ from it in what is a
mistake, in what the classes contain and in what is matched. They have no recursion, no `\K`, no
possessive quantifiers and no verbs such as `(*SKIP)`, and write `[[a-z]--[aeiou]]` in another way.
So the engine has a matcher of its own that goes the way of PCRE2 step by step:

```csharp
sheet.Cell("B1").SetFormula("REGEXEXTRACT(A1,\"\\d{4}-\\d{2}\")");            // the first match
sheet.Cell("B2").SetFormula("REGEXEXTRACT(A1,\"(\\w+)@(\\w+)\",2)");          // its groups, side by side
sheet.Cell("B3").SetFormula("REGEXREPLACE(A1,\"(\\w+) (\\w+)\",\"\\U$2\\E $1\")"); // \U, \L, \u, \l
sheet.Cell("B4").SetFormula("XLOOKUP(\"^INV-\\d+$\",A1:A99,B1:B99,,3)");
```

- Letters, digits and `\b` go by Unicode 16: `\w` finds `я`, and `\d` finds `٣`. `(?aD)` turns that off
  for digits.
- A line ends with CR, LF or both. Without `(?m)`, `^` is the start of the text and `$` its end, or
  the place before a line end that closes it.
- In the replacement `$1`, `${1}`, `$<name>` and `\1` are groups, `$0` and `$&` the match, `$_` the
  whole text. `${1:+yes:no}` asks whether a group took part. A mistake in it is `#VALUE!`.
- `REGEXEXTRACT` answers with text. `VALUE` makes a number of it.
- **A search is given up** after a million steps from one place of the text, and the answer is
  `#VALUE!`, as in Excel. The steps are counted as PCRE2 counts them, so it happens to the same
  patterns and texts. This stops `(a+)+$`, but a pattern can stay just below the limit in every
  place of a long text and take minutes. Where patterns come from strangers, pass a
  `CancellationToken` to `Calculate`; the search looks at it all the time.

The tables of Unicode are in `Patterns/UnicodeData.bin`. `eng/unicode/generate.py` makes the file out
of the sources of PCRE2, whose terms are in [THIRD-PARTY-NOTICES.md](../THIRD-PARTY-NOTICES.md). A newer
version of Excel can bring a newer PCRE2 with it: compare
[the pinned answers](#how-correctness-is-verified) before going along.

## 3-D ranges and other workbooks

```csharp
sheet.Cell("B1").SetFormula("SUM('Q1:Q4'!A1)");      // one rectangle across four sheets
sheet.Cell("B2").SetFormula("SUM('S 1:S 3'!A1:C9)"); // names with spaces — in single quotes
sheet.Cell("B3").SetFormula("[1]Price!B2*C3");       // closed workbook — from link cache
```

A 3-D range (§18.17.2.3) reads one rectangle from every sheet between the endpoints in tab
order, including endpoints written in reverse order; each sheet is subscribed separately in the
dependency graph, so editing a middle sheet recalculates the total. Renaming an endpoint sheet
updates the formula text; inserting rows does not move a 3-D range — one shift cannot be correct
for all sheets with their different geometry.

Quote the names of sheets that look like cells, as `'Q1:Q4'!A1` does. The engine accepts
`Q1:Q4!A1` too, but Excel reads that as a range from cell Q1 of this sheet to a cell of sheet Q4
and answers `#VALUE!`.

A 3-D range and a reference to several areas, `(A1:A9,C1:C9)`, work in the functions Excel lets them
work in: `SUM`, `COUNT`, `MAX`, `LARGE`, `RANK` and their kin. Anywhere else the answer is Excel's
error. An operator between them is one of those other places: `(A1:A2,C1:C2)*2` is `#VALUE!`.

A reference to another workbook (`[1]Sheet1!A1`) answers from values the file cached in
`externalLink` parts (§18.14) at the last link refresh — exactly as Excel does while the source
is closed. The foreign file itself is never opened. The cache is also available from code:
`book.ExternalBooks[0].GetCachedValue("Sheet1", 1, 1)`. A workbook without a cache yields `#REF!`.

Only this numbered form finds its way to the cache. A formula that names the workbook by its path,
`'C:\Reports\[Last Year.xlsx]Sheet1'!A1` or `'Last Year.xlsx'!Rate`, shows the value from the file
until it is calculated and `#REF!` or `#NAME?` from then on. That is how `.xls` and `.xlsb` books
come in, where Excel keeps links by path. Excel itself accepts these spellings in an `.xlsx`. It
looks for a relative path in its own current folder, not in the folder of the file.

## What happens to the file

- **Shared formulas** (`<f t="shared" si="…"/>`) are preserved as a group on load, and the first
  `Calculate()` expands them into ordinary formulas with shifted relative references. Without
  `Cellwright.Formulas`, group members remain without formula text — the core warns about this.
- **Array formulas** keep their range and are written back as `t="array"`. Dynamic ones are stored
  the same way over the cells they fill, with a mark (`cm`) in front.
- **A dynamic formula with one result** is still stored as a dynamic array over its own cell
  (`t="array" ref="B1" cm="1"`). Excel decides this when the formula is entered, not from the
  result: `SUM(A1:A3*2)`, `SEQUENCE(1)` and a `FILTER` that ended in `#CALC!` are all stored this
  way, while `SUM(A1:A3)` is plain. Written as a plain formula, the first would open with an `@`
  in front and compute a different number. A formula read from a file keeps what the file said.
  One entered with `SetFormula` is marked where evaluation went on with several values in a place
  that takes one, or could have. The mark comes from the calculation: **call `Calculate()` before
  saving**, or Excel reads the new formula the old way. Of 282 formulas whose storage Excel was
  asked about, 281 come out as Excel stores them. A formula that means the same either way, such as
  `SUMPRODUCT(A1:A3*2)`, stays plain here where Excel marks it. `REGEXEXTRACT` is always marked, as in
  Excel, since it can answer with several values.
- **Text spilled from an array** is written inline (`t="str"`), not through the shared string
  table. Excel shows `#VALUE!` for a spilled cell holding a shared string until it recalculates.
- **Errors newer than the file format** — `#SPILL!`, `#CALC!`, `#FIELD!`, `#CONNECT!`, `#BLOCKED!`,
  `#UNKNOWN!` — are not written as their own text. Excel accepts only the eight classic error
  literals (and `#BUSY!`) in a cell and refuses to open a file that says `<v>#SPILL!</v>`. Such a
  cell goes out the way Excel writes it: `<c t="e" vm="…"><v>#VALUE!</v></c>` plus an `_error`
  rich value that names the real error. See [rich-data.md](rich-data.md).
- **`fullCalcOnLoad`**: after a successful recalculation with no cycles, the flag is not written,
  and Excel opens the file with our values. An uncalculated workbook keeps the flag. A workbook
  with a circular reference and iteration off keeps it too; with iteration on, a pass that ran at
  least one round counts as calculated.
- **`calcChain.xml`** is ignored on read and not created on write: our own graph is more reliable,
  and Excel rebuilds the chain itself.
- **Spelling in the file**: a file does not hold every formula the way it is typed (MS-XLSX
  2.2.2, 2.2.3). Excel answers a bare `XLOOKUP(` with `#NAME?` even though it knows the
  function, and refuses the whole workbook over a `LET` name or an `A1#` stored as typed. This
  is a quirk of the format, not of formulas, so reading and writing translate: `cell.Formula`
  shows what a person would type, and `SetFormula` takes it. That covers cells, defined names,
  validations and conditional formats.

  | Typed | In the file |
  | --- | --- |
  | `XLOOKUP(…)` and every other function absent from ISO/IEC 29500 | `_xlfn.XLOOKUP(…)` |
  | `FILTER`, `SORT`, `PY`, which work only on a sheet | `_xlfn._xlws.FILTER(…)` |
  | `LET(x,A1,x+1)`, `LAMBDA(x,x+1)` | `_xlfn.LET(_xlpm.x,A1,_xlpm.x+1)`: each mention of a name is marked |
  | `LAMBDA(x,[y],…)` | `_xlop.y` where the optional parameter is declared, `_xlpm.y` where it is read |
  | `A1#` | `_xlfn.ANCHORARRAY(A1)` |
  | `BYROW(A1:C3,SUM)` | `_xlfn.BYROW(A1:C3,_xleta.SUM)` |
  | `A1:.A9`, `A1.:A9`, `A1.:.A9` | `_xlfn._TRO_TRAILING(A1:A9)`, `_xlfn._TRO_LEADING(A1:A9)`, `_xlfn._TRO_ALL(A1:A9)` |
  | `[@Qty]`, `Sales[@Qty]` | `[[#This Row],[Qty]]`, `Sales[[#This Row],[Qty]]` |
  | `Sales`, the table as a whole | `Sales[]` |

  The last two rows go one way: a formula read from a file keeps the long form, which means the
  same. A prefixed function name this library does not know is left alone entirely: it comes
  from a newer Excel, and stripping its prefix would break the file.

## Circular references and iteration

A circular reference does not throw. What happens to it depends on `Workbook.Iteration`, the
"Enable iterative calculation" setting the file carries in `calcPr` (`iterate`, `iterateCount`,
`iterateDelta`). Both modes below were measured against Excel, cell by cell, on purpose-built
workbooks; the rules are Excel's, including the ones that look arbitrary.

```csharp
book.Iteration.Enabled = true;         // off by default, as in Excel
book.Iteration.MaxIterations = 100;    // 0..32767
book.Iteration.MaxChange = 0.001;

CalculationSummary summary = book.Calculate();
// summary.CircularCells      — the cells that form the cycles
// summary.SkippedCells       — formulas left alone because iteration is off
// summary.Iterations         — rounds this pass ran
// summary.IterationConverged — false when the rounds ran out first
```

**Iteration off.** A cell in a cycle is not calculated, and neither is any formula that depends
on one, however far downstream. Each keeps the value it had — the cached value from the file, or
0 if it never had one. Everything else calculates normally. `OnWarning` receives a
`CircularReference` for each cell of a cycle and one `CircularDependents` for all the formulas
stalled behind them. Earlier versions wrote 0 into the cycle and calculated its dependents from
that zero; Excel does neither, and a file opened and saved without touching the cycle now keeps
the numbers Excel showed.

**Iteration on.** Formulas outside the cycles' reach are calculated first, once. Then the cycle
members *and all their dependents* are evaluated in rounds:

- Within a round the order is positional, not by dependency: sheets in alphabetical order of
  their names, and within a sheet row by row, left to right. Each formula reads the newest
  values available, so a cell above its precedent lags a round behind.
- Sheet names are compared the way Excel sorts them: case-insensitive, hyphens and apostrophes
  ignored (`ab` comes before `a-b`), digits compared as characters (`a10` before `a9`). Tab
  order and `calcChain` play no part.
- A round's change is the largest absolute difference among results that are numbers; a
  previous value that was not a number counts as 0. Iteration stops after the first round whose
  change is strictly below `MaxChange`, or after `MaxIterations` rounds. The test is global:
  one slow cycle keeps every other cycle iterating.
- Every `Calculate()` runs at least one round and starts from the current values, so calling it
  again moves a counter such as `A1 = A1 + 1` further — as pressing F9 does.
- `MaxIterations = 0` evaluates nothing at all.

A pass that runs out of rounds reports `IterationDidNotConverge`. The values are still the ones
Excel would show after the same number of rounds.

The alphabetical order is the one all texts are compared in, see
[below](#excel-semantics-implemented-deliberately). It is the same on every machine, while Excel
sorts by the user's regional format. The two part only where a language gives a letter a place of
its own, as Swedish does with `å`: a workbook whose result depends on the order of two such sheet
names can iterate in another order.

The setting is read from `.xls` and `.xlsb` as well and written to `.xls`, so a model built
around a cycle converts between the formats with its behaviour intact. Where the old format
keeps it is a trap of its own — see [xls.md](xls.md#what-is-written).

## Errors and volatile functions

- A range containing the formula's own cell is circular, as a direct reference is: `SUM(A1:A2)` in
  A1 reports a cycle. A formula using a function that only inspects an address (`ROW`, `COLUMN`,
  `ROWS`, `COLUMNS`, `AREAS`, `ISREF`, `ISFORMULA`, `FORMULATEXT`, `INDEX`, `OFFSET`, `CELL`) can
  name its own cell without being treated as circular. The check is per formula, so `ROW(A1)+A1`
  in A1 goes unreported.
- Defined names are part of the formulas that use them: their references take part in ordering
  and recalculation, and a name using a volatile function makes its users volatile. Adding,
  removing or redirecting a name recalculates the workbook. Adding, removing, moving or renaming
  a sheet recompiles formulas, so a reference to a sheet added later starts working.
- A cancelled or failed `Calculate` leaves the workbook marked as not calculated. The next call
  repeats the work, and a save in that state asks Excel to recalculate on load.
- An unparseable formula yields `#NAME?` and a `BadFormula` warning; a reference to a
  nonexistent sheet yields `#REF!`.
- No argument stops a calculation. Dates past the year 9999, counts in the billions and texts too
  long to build end in the error Excel has for them, and the formulas around are calculated.
- Volatile functions (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `OFFSET`, `INDIRECT`) recalculate
  every pass. `NOW()` and `TODAY()` are identical within one pass.
- A range whose corners are not written out is recalculated every pass too: `First:Last` between
  two names, `A1:INDEX(B:B,n)`, `S!A1:S!B5`, `(A1):(B5)`. Which cells lie between the corners
  is known only once the corners are evaluated, so the dependency graph cannot subscribe to
  them. Before this was so, an edit inside such a range left the formula showing its old result
  until a forced recalculation. A defined name built this way — the usual growing range
  `Sheet1!$A$1:INDEX(Sheet1!$A:$A,COUNTA(Sheet1!$A:$A))` — makes its users volatile.

## Excel semantics implemented deliberately

These rules are easy to miss, so each has its own test group.

Separately, there is a family of rules where Excel diverges from ISO/IEC 29500: `POWER(0,0)`
yields `#NUM!`, not `#DIV/0!`; `CEILING(4.2,-2)` refuses to compute rather than rounding toward
zero; `LOG(10,1)` yields `#DIV/0!`; `MATCH` with no match yields `#N/A`, not `#NUM!`. The engine
follows Excel. The full list of eighteen divergences, with MS-OI29500 section references, is in
[conformance.md](conformance.md).

- **Empty cell**: 0 in arithmetic, `""` in concatenation; for an empty cell both `A1=0` and
  `A1=""` yield TRUE, but `ISBLANK` distinguishes them. A formula that returns a reference to an
  empty cell yields 0. A formula returning `""` produces text. For example, `COS(A1)` returns
  1 when A1 is empty and `#VALUE!` when A1 contains `=""`. The same distinction applies to
  `VALUE(A1)` and arithmetic. An empty cell given for an optional argument is 0
  and not an argument left out: `FLOOR.MATH(7,A1)` is 0, `FLOOR.MATH(7)` is 7.
- **Text that reads as a number** is one in arithmetic, in `VALUE` and wherever a function wants a
  number, [by one set of rules](#numbers-in-text): `"1:30"*24` is 1.5.
- **Type order**: number < text < FALSE < TRUE. Text compares case-insensitively; `EXACT` is
  case-sensitive.
- **Text order** is that of words, not of character codes: punctuation, digits, then one alphabet
  after the other. An accent decides only between texts with the same letters, and a hyphen or an
  apostrophe only after that, so `co-op` stands between `coop` and `cop`. Comparisons, `SORT` and
  every lookup that goes by order share it. It was read off Excel and is built in: the order the
  operating system offers differs between platforms and versions.
- **Text that looks the same** is the same to `=`, `SWITCH`, `XMATCH`, `XLOOKUP`, `UNIQUE` and
  everything that sorts: `ß` and `ss`, `ﬁ` and `fi`, `é` as one character and as `e` with an accent
  behind it, the way a Mac writes names of files. Soft hyphens, zero width joiners, marks of
  direction and variation selectors, which come along from web pages, are passed over; the zero width
  *space* is not. One of them at the very end of plain Latin text does count, in Excel as well.
  `MATCH`, `VLOOKUP`, `SEARCH`, `EXACT` and criteria go character by character, so `XLOOKUP` can
  find what `VLOOKUP` does not.
- **Comparisons** look at 15 significant digits: `0.1+0.2=0.3` is TRUE.
- **What cancelling leaves over is cleared at the very end.** `0.1+0.2-0.3` is 0 and not 5.6E-17,
  because the addition or subtraction the formula ends with gives 0 when its result lies 50
  binary places or more below what stood on the left. Only that one: `(0.1+0.2-0.3)` in brackets
  and `(0.1+0.2-0.3)*1` keep 5.6E-17, in Excel as well. `SUM`, `AVERAGE`, `SUBTOTAL` and
  `AGGREGATE` clear it at their last number, wherever they stand; `SUMIF`, `SUMPRODUCT`, `DSUM`
  and `NPV` do not. Numbers are added in the order of the cells, so another order can leave
  another remainder. A result never is a negative zero.
- **Every step is rounded twice.** Excel adds, subtracts, multiplies and divides with 64 binary digits
  and rounds the result again to the 53 a number holds. In about one product of four thousand this ends at
  the other neighbour than the arithmetic of .NET does, and an `=` or a `ROUND` further on can turn
  on it: `1/SIN(PI()/6)` is 2 and not 2.0000000000000004. `SUM`, `PRODUCT`, `SUMPRODUCT`, averages and
  the financial functions count the same way. A program that repeats a formula with `double` can
  therefore be off by the last bit.
- **The smallest numbers** are lost where Excel loses them: a product, a quotient or a whole power
  below 2.2E-308 is 0. What other functions answer is kept, so `EXP(-710)>0` is TRUE.
- **The first wrong argument decides** which error a function answers with. Arguments are made into
  numbers from left to right, so `MOD("x",NA())` and `"x"+NA()` are `#VALUE!`, and `MOD(NA(),"x")` is
  `#N/A`.
- **Powers**: `^` and `POWER` are the same. `0^0` is `#NUM!`, zero to a negative power `#DIV/0!`.
  A negative number has a root when one over the exponent is an odd whole number: `(-8)^(1/3)`
  is −2. A whole exponent is multiplied out by squaring, and a negative one is one divided by that.
  Both lose digits when the exponent is large, here as in Excel, and so do `FV`, `PV` and `EFFECT`,
  which contain such a power. `Math.Pow` would be more exact and would not agree.
- **Logarithms**: `LOG(1000)` is 3, and `LOG(1000,10)` is 2.9999999999999996, because with a base given
  one logarithm is divided by another.
- **Hyperbolic functions** and their inverses go by the formulas of a textbook, as in Excel, and lose
  digits next to zero: `ASINH(1E-10)` is 1.00000008269037E-10. `ASINH(1E300)` is `#NUM!`, because the
  square of the number is out of range.
- **Trigonometric functions** answer `#NUM!` for an angle of 2²⁷ or more either way. They take
  whole quarter turns off an angle with a π of 64 binary digits, as Excel does: `SIN(PI())` is
  1.22515E-16, where the sine of the number `PI()` is 1.22465E-16. Far from a multiple of π nothing
  of this shows. They are computed here and not by the platform, whose sines differ in the last bit
  from one system to another.
- **Reference operators** bind tighter than arithmetic: `:` first, then the space that intersects,
  then the comma that joins areas.
- **Rounding**: `ROUND` rounds halves away from zero (not banker's rounding) and works on the
  15-digit representation of the number, so `ROUND(1.005,2)` = 1.01, as in Excel.
  When rounding to a multiple, a binary division can put the quotient just below a whole
  step. For example, `FLOOR(3.8,0.2)` returns 3.8. `ROUNDUP`, `ROUNDDOWN` and `TRUNC` go by the
  same 15 digits. With a zero step, classic
  `FLOOR` returns `#DIV/0!` for a nonzero number. `FLOOR(0,0)`, `CEILING` and the
  `.MATH` and `.PRECISE` variants return zero. `INT(4.35*100)` is 435 by the same rule, and
  `MROUND` takes a quotient for a half a little before it is one: `MROUND(0.15,0.1)` is 0.2.
- **A number that lies exactly between two of 15 digits** is taken down to the lower one. This is
  so in a cell, in `TEXT`, `FIXED` and `&`, and before `ROUND` looks at it: with 100000000000001.5 in
  A1, `A1&""` and `ROUND(A1,0)` are 100000000000001. `ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `INT`, `CEILING`
  and `FLOOR` take it up instead, so `INT(A1)` is 100000000000002. .NET goes to the even neighbour, and
  a program that formats such a number itself may show another last digit.
- **Numeric literals** in formulas and array constants keep the first 15 significant digits.
  This happens before evaluation. For instance, Excel reads the literal
  `8.4454801128564974` as `8.44548011285649`. A stored numeric value read from a cell
  retains additional digits, which can change the result of `ROUND(...,12)`.
- **Statistical results near a rounding boundary** depend on the input to `ROUND`.
  The variance functions follow Excel's order of operations for sample and population
  variance. When subtracting the squared mean would cancel nearly all of the sum of
  squares, they instead sum squared distances from the mean. Inverse distributions
  keep an exact probability match and otherwise refine the interval to adjacent doubles.
- **Nearly singular matrices** have an inverse. `MINVERSE` and `MDETERM` go through the operations
  in Excel's order, and only a pivot of exactly zero is `#NUM!`: the inverse of
  `{1,2,3;4,5,6;7,8,9}` is made of numbers near 10¹⁶, here and there.
- **`MOD`** takes the sign of the divisor: `MOD(-3,2)` = 1.
- **Aggregates**: text and logical values inside a range are skipped, but those written directly
  in the formula are coerced. `SUM(TRUE)` = 1; `SUM(range with TRUE)` ignores it.
- **`SUBTOTAL`/`AGGREGATE`** ignore cells whose formula calls SUBTOTAL or AGGREGATE, wherever in it
  and even in a branch not taken — otherwise a total would double-count intermediate totals. Codes
  101–111 and options 1/3/5/7 additionally skip hidden rows; changing row visibility marks such
  formulas for recalculation even though no cell changed.
- **Filter-hidden rows** are skipped by every SUBTOTAL code. When the file contains active
  criteria on a sheet or table, Excel also excludes rows already hidden outside the filter
  rectangle on load. The model remembers those rows. Showing a row and hiding it again by
  hand clears its imported status. Moving the sheet filter clears its active criteria.
  AGGREGATE skips hidden rows only with options 1, 3, 5 and 7.
- **Defined names** use A1 as the origin of relative references. In a name, `S!$A1`
  means column A at the caller's row and `S!XFD1048576` means one cell up and left.
  Use `S!$A$1` for one fixed cell. The same offsets apply during incremental recalculation.
  A deleted target such as `S!#REF!` retains its error through a name.
- **Aggregates and statistics.** AVERAGEA, MINA and MAXA parse a numeric string passed
  directly and count text in a referenced cell as zero. MODE breaks ties by first
  occurrence and reports `#VALUE!` for a single blank reference. SUMX2MY2, SUMX2PY2 and
  SUMXMY2 need at least one numeric pair, even when the expected sum is zero.
  F.DIST and its inverse discard fractional parts of the degrees of freedom.
- **Date serials.** The 1900 system has two special days. YEAR, MONTH and DAY read
  serial 0 as January 0, 1900 and serial 60 as February 29, 1900. DATE counts overflow
  days on that timeline. These two results stay numeric so a DateTime conversion
  cannot merge them with a real calendar date. The 1904 system uses its own epoch.
  A dated cell read from a file gives the program a `DateTime` even to the millisecond, but
  formulas count with the number the file holds, to the last digit, and it is saved again as it was.
- **The functions of securities see 1904 dates a day late.** In a workbook with the 1904 system
  Excel hands `YEARFRAC`, `COUPDAYS`, `PRICE` and their kin the day after the one given, so 30
  August ends a month for them and 31 August does not. The number of days between two dates stays
  what it is. The rule is kept because the amounts in such workbooks depend on it.
- **Argument errors.** CHOOSE propagates errors from the index and selected argument.
  VLOOKUP and HLOOKUP return `#N/A` for a missing key before checking whether a numeric
  return index would point outside the table. ADDRESS uses type 2 for a fixed row
  and type 3 for a fixed column. Its fourth argument selects A1 or R1C1 output.
- **`INDIRECT` reads a reference, not a formula.** It takes one cell or range, whole rows or
  columns, a defined name, or a table with or without its columns, in A1 or, with FALSE for the
  second argument, in R1C1 notation: `R3C2`, `R[-1]C`, `R2C1:R9C1`, `C5`. A relative part goes
  round the edge of the sheet. Everything else is `#REF!`: functions, several areas, two operators
  (`A1:B2:C3`), brackets, another workbook, a blank in front, and a sheet name without the
  apostrophes it needs. A name has to stand for a reference that is written out; one made with
  `OFFSET` or `INDEX`, or one that stands for another name, is `#REF!`, as in Excel. Relative
  parts of a name count from A1. R1C1 is read here only: a formula is always written in A1.
- **`SHEET` and `SHEETS`** count all tabs, hidden ones and chart sheets included, although the model has
  no API for the latter. `SHEET("Jan")` takes the name of a sheet, `SHEETS(Jan:Mar!A1)` counts those
  between the two.
- **`CELL("address")`** names the sheet when the reference is on another one: `'Data 1'!$A$1`.
  Excel puts the name of the file in front as well, which a workbook here does not know.
- **An error as a lookup key** is the answer: `VLOOKUP`, `HLOOKUP`, `MATCH`, `XLOOKUP` and `XMATCH`
  return the key's own error without searching, even when the same error is in the table.
- **`ERROR.TYPE`** numbers the newer errors as Excel does: 9 `#SPILL!`, 10 `#CONNECT!`,
  11 `#BLOCKED!`, 12 `#UNKNOWN!`, 13 `#FIELD!`, 14 `#CALC!`. These are not the numbers the file
  uses for the same errors, which run one lower.
- **Code range**: SUBTOTAL accepts 1–11 and 101–111; anything else is `#VALUE!`. Codes 12–19
  (MEDIAN, MODE, LARGE, SMALL, PERCENTILE.INC, QUARTILE.INC, PERCENTILE.EXC, QUARTILE.EXC) exist
  only in AGGREGATE.
- **Whole-column references** `A:A` are trimmed to the sheet used range: without that, one
  `SUM(A:A)` would walk a million rows. The trimming is for reading only. `ROWS(A:A)` is
  1,048,576 and `COLUMNS(1:1)` is 16,384, and `INDEX(A:A,500)` on a sheet with ten used rows is
  the empty cell A500, not `#REF!`. Where blank cells count, the ones trimmed off do too:
  `COUNTBLANK(A:A)` and `SUM((A:A=0)*1)` are over a million on a small sheet.
- **Functions of the Analysis ToolPak** (`EDATE`, `EOMONTH`, `WORKDAY`, `YEARFRAC`, `QUOTIENT`,
  `DEC2BIN` and their kin) refuse a range where one value belongs, and logical values too:
  `EDATE(A1:A3,1)` is `#VALUE!`. An array computed from the range is taken value by value, so
  `EDATE(A1:A3+0,1)` gives three dates.
- **`INDEX` over a range returns a reference**, not a value. That is why `A1:INDEX(A:A,n)` is a
  range, `SUMIF(INDEX(t,0,1),…,INDEX(t,0,3))` takes two columns, `ROW(INDEX(…))` and
  `CELL("address",INDEX(…))` say where the cell is, and `SUM(INDEX(A:A,3))` skips a number
  stored as text exactly as `SUM(A3)` does. Over an array constant it returns the element.
  A zero or omitted index means the whole row or column: `INDEX(t,0,2)` is the second column,
  `INDEX(t,,)` all of `t`. One index is enough for a single row or column; into a rectangle
  it is `#REF!` for a range and a whole row for an array. A negative index is `#VALUE!`, one
  past the end `#REF!`.
- **Structured references** `Table[Column]` resolve to the table's current shape at evaluation time,
  not to coordinates at parse time: a table that grew by one row moves every formula that reads it,
  while the formulas themselves stay unchanged. Supported areas: `#All`, `#Data`, `#Headers`,
  `#Totals`, `#This Row`, the `[@Column]` form, column ranges `[[First]:[Last]]`, and apostrophes
  escaping brackets in names. Column names compare character by character, including spaces: column
  `"Amount "` exists, and `Table[Amount]` will not match it — as in Excel. An unknown table or column
  is `#REF!`, and so is `Table[[#Totals],[Column]]` of a table without a totals row. `Table[@Column]`
  is `#VALUE!` in a row that holds no data of the table, the rows of its headings and totals included.
- **`LET`** binds names for one formula: `LET(x,A1*2,y,x+1,x*y)`. Each value sees names declared
  before it, but not itself; nested `LET` shadows outer names; outside its call the name is an
  ordinary defined name again. A name wins over a column of the same letters: after
  `LET(a,A1,b,A3,` the text `a:b` runs between the two cells, and columns A to B have to be
  written `$A:$B`. A built-in function wins over a name where it is called, so
  `LET(sum,5,SUM(A1:A3)+sum)` works. A value left out, as in `LET(x,,x+1)`, is blank.
- **`LAMBDA` and higher-order functions**: `LAMBDA([param1, ...], body)` creates a first-class
  closure that captures outer `LET`/`LAMBDA` lexical bindings, can be stored in a workbook or
  sheet Defined Name (`book.Names.Add("AddTax", "LAMBDA(x, rate, x*(1+rate))")`), invoked
  directly (`LAMBDA(x, x+1)(5)`), or passed to `MAP`, `REDUCE`, `SCAN`, `MAKEARRAY`, `BYROW`, and
  `BYCOL`. A parameter in square brackets is optional, `LAMBDA(x,[y],…)`, and
  `ISOMITTED(y)` tells whether the call supplied it. The engine does not insist on the others: a
  call with too few arguments is evaluated, where Excel answers `#VALUE!`.
- **Implicit intersection** is how an old formula takes one value of a range, and what `@` asks
  for. In B2 the expression `A1:A3*10` picks A2 before multiplying. In B5 there is no
  intersection, so the result is `#VALUE!`. Of an array it is the first value. Which places take
  one value depends on the function, the argument and what surrounds the call: `SUM(A1:A3*2)`
  took one cell, `SUMPRODUCT(A1:A3*2)` all three, and `VLOOKUP(A1:A3,…)` one key even inside
  `SUMPRODUCT`. Unary `+` preserves text and logical values. For the formulas read this way see
  [How a formula reads a range](#how-a-formula-reads-a-range).
- **Criteria** for `SUMIF`/`COUNTIF` understand `">10"`, `"<>"`, `"apple*"`, and escaping with `~*`.
  A criterion finds only values of its own type, except that a number also finds text reading as
  that number. A blank cell meets `""`, `"="` and `"<>x"`, never `0` or `"<1"`. Empty text meets
  `""` but not `"="`. An error used as a criterion matches the same error in the range. In
  `SUMIF(A1:A5,criterion,B1)`, B1 is the start of the sum range B1:B5. The same rule
  applies to `AVERAGEIF`.
- **Currency text** produced by `DOLLAR` can be passed back to `DOLLAR` or `USDOLLAR`
  through a cell reference. This includes negative amounts in parentheses.
- **Approximate lookup does not cross type boundaries.** `VLOOKUP`, `HLOOKUP`, and `MATCH` without
  an exact match take the nearest value not above the key, but search only among values of the same
  type. Text sorts above any number, so `VLOOKUP("7",A1:A4,1)` over a column of numbers answers
  `#N/A`, not the last number in the column. Data that is not sorted gives whatever the search
  comes to, and formulas such as `LOOKUP(2,1/(A1:A9="x"),B1:B9)` count on that. So the search
  halves the range and steps over other types and errors just as Excel's does.
- **An error at the end of a range propagates outward**: `SUM(#REF!:B4)` is `#REF!`, not a type
  mismatch. A range whose corner was deleted should say so.
- **`AND` and `OR` read range contents, not its size**: empty cells and text inside are skipped, so
  a range padded with empties answers the same as the values in it. A range with nothing to read at
  all yields `#VALUE!`.
- **Text holds 32,767 characters.** `&` and `CONCATENATE` cut off what is more. `REPT`, `REPLACE` and
  `SUBSTITUTE` answer `#VALUE!`, `CONCAT` and `TEXTJOIN` `#CALC!`.
- **A number as text**, `A1&""`, has up to 15 digits and, once that takes more than 20 characters, an
  exponent. With an exponent of 99 or more either way it has 14 digits.
- **An emoji counts as two characters** in `LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE`. `LEFT` and
  `RIGHT` count it as one and never cut it in half. Excel can count it as one everywhere in a workbook
  that asks for it (compatibility version 2); this mark is kept in the file but not followed.
- **`CHAR` and `CODE`** go by the character set of the machine in Excel, and here by that of
  `CalculateOptions.FormatCulture`: the Western one (code page 1252) unless you set another.
  `CHAR(128)` is `€`; for `ru-RU` it is `Ђ`, and `€` is `CHAR(136)`. `CODE` of a character outside the
  set is 63, the code of a question mark.
- **Capitals**: `UPPER` takes the accents off Greek letters, `LOWER` writes `ς` where a sigma ends the
  word, and `µ` stays what it is.
- Formula parsing is culture-independent: in xlsx the argument separator is always `,`, and the
  decimal separator is always `.`.

### Numbers in text

Arithmetic, `VALUE`, the criteria of `COUNTIF` and every argument that wants a number read text in
the same way. The rules were measured on some 7,000 texts. In Excel the separators and the order of
day and month are those of the machine; here they are always those of the United States, so a
workbook gives the same numbers everywhere.

| Text | Number |
| --- | --- |
| `" 12.5 "`, `"1E3"`, `"-5"`, `"(5)"`, `"12.5%"`, `"$1,000"`, `"5 €"` | 12.5, 1000, −5, −5, 0.125, 1000, 5 |
| `"1,5"`: a comma needs three digits or more behind it | `#VALUE!` |
| `"1 1/2"`, `"0 3/4"` | 1.5, 0.75 |
| `"1/2"`, `"5-5"`: a day of this year | 2 January, 5 May |
| `"2/30"`: no such day, so the year | 1 February 1930 |
| `"2024-02"`, `"2024年1月2日"` | 1 February, 2 January 2024 |
| `"1/15/2020"`, `"2020-01-15"`, `"15 Jan 2020"`, `"January 15, 2020"` | 43845 |
| `"1/15/29"`, `"1/15/30"`: two digits are 2000 to 2029 or 1930 to 1999 | 2029, 1930 |
| `"8:30"`, `"8:30 PM"`, `"36:00"`, `"0:90"`: one part may be past its limit | 0.354…, 0.854…, 1.5, 0.0625 |
| `"1:30:15.5"`, `"1:30.5"`: with two parts these are minutes and seconds | 0.0626…, 0.00104… |
| `"2020-01-15 8:30"`, `"8:30 2020-01-15"` | 43845.354… |
| `"2020-01-15T08:30"`, `"Wed 1/15/2020"`, a tab or a no-break space around it | `#VALUE!` |

Digits after the fifteenth count as zeros, and seconds are rounded to milliseconds. Text of more than
255 characters is no number, blanks included, nor is one with an exponent above 307 or below −309.
The digits of other scripts are not read; Excel reads some of them. Criteria take no currency: `COUNTIF(A1:A9,"$5")` looks for that text.

## Registered functions (520)

The registry includes 354 of the 356 names in §18.17.7 ISO/IEC 29500, plus modern names
and dynamic-array functions. The count includes functions that require external state.
For example, without a pivot model `GETPIVOTDATA` returns `#REF!`. The CUBE functions and
RTD return `#N/A` without a data connection. Of the other two names, `JIS` is here as `DBCS`,
which is what Excel writes into the file, and `PHONETIC` is left out: it reads the hints for the
pronunciation that are kept beside a Japanese text, and the model does not have them.

- **Math**: SUM, PRODUCT, ABS, SIGN, SQRT, SQRTPI, POWER, EXP, LN, LOG, LOG10, MOD, QUOTIENT,
  INT, TRUNC, ROUND, ROUNDUP, ROUNDDOWN, CEILING, FLOOR, CEILING.MATH, FLOOR.MATH, CEILING.PRECISE,
  FLOOR.PRECISE, ISO.CEILING (=ECMA.CEILING), MROUND, PI, RAND, RANDBETWEEN, trigonometry with
  hyperbolic and inverse branches (SIN…ACOTH, SEC/CSC/COT), DEGREES, RADIANS, EVEN, ODD, FACT,
  FACTDOUBLE, COMBIN, COMBINA, PERMUT, PERMUTATIONA, MULTINOMIAL, SERIESSUM, GCD, LCM, SUMSQ,
  SUMX2MY2, SUMX2PY2, SUMXMY2, BASE, DECIMAL, PERCENTOF.
- **Matrix**: MMULT, MINVERSE, MDETERM, MUNIT.
- **Logic & Lambda**: IF, IFS, IFERROR, IFNA, AND, OR, XOR, NOT, TRUE, FALSE, SWITCH, LET, LAMBDA,
  ISOMITTED, MAP, REDUCE, SCAN, MAKEARRAY, BYROW, BYCOL.
- **Text**: CONCAT, CONCATENATE, TEXTJOIN, TEXTBEFORE, TEXTAFTER, TEXTSPLIT, LEN, LEFT, RIGHT,
  MID, TRIM, CLEAN, UPPER, LOWER, PROPER, SUBSTITUTE, REPLACE, FIND, SEARCH, REPT, EXACT, CHAR,
  CODE, UNICHAR, UNICODE, VALUE, NUMBERVALUE, T, TEXT, FIXED, DOLLAR, USDOLLAR, ROMAN (all five
  forms), ARABIC, ARRAYTOTEXT, VALUETOTEXT, ENCODEURL, FILTERXML ([XML](#xml)),
  REGEXTEST, REGEXEXTRACT, REGEXREPLACE ([regular expressions](#regular-expressions)), and the
  [functions of Thai and Japanese text](#thai-and-japanese) BAHTTEXT, NUMBERSTRING, ASC, DBCS. Byte doubles
  (`LEFTB` and kin) are synonyms of character-wise functions: in single-byte text they match
  Excel too.
- **Date and time**: TODAY, NOW, DATE, TIME, YEAR, MONTH, DAY, HOUR, MINUTE, SECOND, WEEKDAY,
  WEEKNUM, ISOWEEKNUM, EDATE, EOMONTH, DAYS, DAYS360, DATEDIF, DATEVALUE, TIMEVALUE, WORKDAY,
  NETWORKDAYS, WORKDAY.INTL, NETWORKDAYS.INTL, YEARFRAC (all five bases),
  [DATESTRING](#thai-and-japanese).
- **Information**: ISBLANK, ISNUMBER, ISTEXT, ISNONTEXT, ISLOGICAL, ISERROR, ISERR, ISNA, ISEVEN,
  ISODD, ISREF, ISFORMULA, FORMULATEXT, N, NA, TYPE, ERROR.TYPE, CELL (address, col, row,
  contents, type, format, protect, width, prefix, color, parentheses), INFO (numfile, recalc,
  system; machine answers are honest `#N/A`).
- **Lookup**: VLOOKUP, HLOOKUP, LOOKUP (vector and array forms), INDEX, MATCH, XLOOKUP, XMATCH,
  CHOOSE, OFFSET, INDIRECT, ROW, COLUMN, ROWS, COLUMNS, AREAS, SHEET, SHEETS, ADDRESS, HYPERLINK.
- **Data types**: FIELDVALUE, and `_FV`, the function Excel stores the dot notation `A1.Price` as.
  They read the fields a linked data type was saved with — see [rich-data.md](rich-data.md).
- **Conditional aggregates**: SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVERAGEIF, AVERAGEIFS, MAXIFS,
  MINIFS, COUNTBLANK, SUMPRODUCT.
- **Statistics**: COUNT, COUNTA, AVERAGE, AVERAGEA, MIN, MINA, MAX, MAXA, MEDIAN, MODE
  (=MODE.SNGL), MODE.MULT, LARGE, SMALL, RANK (=RANK.EQ), RANK.AVG, STDEV (=STDEV.S), STDEVP
  (=STDEV.P), VAR (=VAR.S), VARP (=VAR.P), STDEVA, STDEVPA, VARA, VARPA, PERCENTILE, QUARTILE
  and their .INC/.EXC variants, PERCENTRANK(.INC/.EXC), FREQUENCY, PROB, TRIMMEAN, AVEDEV,
  DEVSQ, GEOMEAN, HARMEAN, KURT, SKEW, SKEW.P, FISHER, FISHERINV, SUBTOTAL, AGGREGATE.
- **Correlation and regression**: CORREL, PEARSON, RSQ, COVAR (=COVARIANCE.P), COVARIANCE.S,
  SLOPE, INTERCEPT, STEYX, FORECAST (=FORECAST.LINEAR), LINEST, LOGEST, TREND, GROWTH.
- **Forecasts by [exponential smoothing](#forecasts)**: FORECAST.ETS, FORECAST.ETS.CONFINT,
  FORECAST.ETS.SEASONALITY, FORECAST.ETS.STAT.
- **Hypothesis tests**: TTEST (=T.TEST), FTEST (=F.TEST), CHITEST (=CHISQ.TEST), ZTEST (=Z.TEST).
- **Engineering**: BIN2DEC/HEX/OCT, DEC2…, HEX2…, OCT2… (ten digits, two's complement),
  BITAND, BITOR, BITXOR, BITLSHIFT, BITRSHIFT, DELTA, GESTEP, CONVERT (weight, length, time, pressure, force, energy, power, magnetism,
  temperature, volume, area, speed, bits and bytes — every unit of Excel, with the prefixes it takes:
  a `km2` is a million `m2`), complex COMPLEX
  and IM-family (24 functions; `i`/`j` suffixes are not mixed, and each part is
  [read like other text](#numbers-in-text): `"5%-(3)i"`), Bessel BESSELJ/Y/I/K (true values:
  Excel's own are off in the seventh or eighth digit).
- **Finance**: PMT, PV, FV, NPER, IPMT, PPMT, RATE, NPV, IRR, XNPV, XIRR, MIRR, SLN, SYD, DDB,
  DB, VDB, EFFECT, NOMINAL, RRI, PDURATION, CUMIPMT, CUMPRINC, ISPMT, FVSCHEDULE, DOLLARDE, DOLLARFR,
  AMORLINC, AMORDEGRC.
- **Securities**: COUPPCD, COUPNCD, COUPNUM, COUPDAYS, COUPDAYBS, COUPDAYSNC, PRICE, YIELD,
  DURATION, MDURATION, DISC, PRICEDISC, YIELDDISC, INTRATE, RECEIVED, PRICEMAT, YIELDMAT,
  TBILLPRICE, TBILLYIELD, TBILLEQ, ACCRINT, ACCRINTM, ODDFPRICE, ODDFYIELD, ODDLPRICE, ODDLYIELD,
  [as Excel counts them](#securities).
- **Database**: DSUM, DAVERAGE, DCOUNT, DCOUNTA, DMAX, DMIN, DPRODUCT, DGET, DSTDEV, DSTDEVP, DVAR,
  DVARP.
- **Arrays**: SORT, SORTBY, FILTER, UNIQUE, SEQUENCE, RANDARRAY, TRANSPOSE, SINGLE (`@`), VSTACK,
  HSTACK, TOCOL, TOROW, TAKE, DROP, CHOOSEROWS, CHOOSECOLS, WRAPROWS, WRAPCOLS, EXPAND,
  [GROUPBY, PIVOTBY](#tables-by-group), [TRIMRANGE](#trimmed-ranges) and the three functions `_TRO_…`
  that a file has for its points.
- **Distributions**: NORM.DIST/INV, NORM.S.DIST/INV, LOGNORM.DIST/INV, T.DIST/.2T/.RT, T.INV/.2T,
  CHISQ.DIST/.RT, CHISQ.INV/.RT, F.DIST/.RT, F.INV/.RT, BETA.DIST/INV, GAMMA.DIST/INV, EXPON.DIST,
  WEIBULL.DIST, POISSON.DIST, BINOM.DIST, BINOM.DIST.RANGE, BINOM.INV, NEGBINOM.DIST, HYPGEOM.DIST, plus GAMMA,
  GAMMALN(.PRECISE), ERF(.PRECISE), ERFC(.PRECISE), PHI, GAUSS, STANDARDIZE, CONFIDENCE(.NORM/.T).
  Pre-2010 names — `NORMDIST`, `TDIST`, `CHIINV`, `FINV`, `CRITBINOM`, and the other two dozen —
  are accepted alongside new ones: thirty-year-old files are full of them.
- **Honest stubs**: functions whose answer lives outside the file — the CUBE family and RTD without
  a data connection, GETPIVOTDATA without a pivot model — are registered and answer `#N/A`
  (GETPIVOTDATA — `#REF!`), as Excel does with a disconnected source; they do not yield `#NAME?`
  because the function is known. WEBSERVICE answers `#VALUE!`, which is what Excel says without a
  network. The engine never asks one.

An unknown function yields `#NAME?`, not an exception, so a file with exotic functions still opens
and recalculates everywhere else.

## Finance and database

Seven annuity functions are one identity rewritten for different unknowns:

```
pv·(1+r)ⁿ + pmt·(1+r·type)·((1+r)ⁿ − 1)/r + fv = 0
```

`PMT`, `PV`, `FV`, and `NPER` solve it algebraically; `IPMT` and `PPMT` split one payment into
interest and principal; `RATE` and `IRR` search for the rate numerically: Newton's method from a
hint (default 0.1) first, then bisection if it diverges. A rate at which cash flows converge may
not exist at all; then the answer is `#NUM!`, not a silent zero. `NPV` discounts from the first
period, `IRR` from zero, so initial outlays are written before the function in the first case and
included in the range in the second.

Any `type` other than zero means payments at the start of the period. Only `CUMIPMT` and
`CUMPRINC` insist on 0 or 1. They count the whole periods inside their span: from 1.5 to 3.5 those
are periods 2 and 3, from 1.5 to 1.9 there is none and the answer is 0.

Database functions select records with a criteria table: criteria on one row must all match;
criteria on different rows are alternatives. There is no other way to express AND/OR to them. A
criteria column with nothing written is not checked at all — so one criteria range can be reused
for several queries. A field is named by column header or by 1-based column number; for `DCOUNT`
and `DCOUNTA` it may be omitted, and then records themselves are counted. A field of 0 is
`#VALUE!`. `DGET` requires exactly one value: none — `#VALUE!`; several — `#NUM!`. A matching record
with nothing in the field does not count.

The records end with the last row the sheet uses, however far the range goes on, so
`DCOUNTA(A1:B1000,,E1:E2)` does not count the unused rest. Something written further down on the
sheet, in any column, moves that end: blank rows above it are records and meet a criterion such as
`"<>x"`.

A text criterion finds everything that begins with it: `Al` finds Alpha and Albert, `="=Al"` only
Al. `COUNTIF` and its kin want the whole text, or `Al*`.

Computed criteria (a formula under an empty or foreign header) are not supported: Excel evaluates
such a formula once per record, here the query answers `#VALUE!`. A constant in the same place
works. It is a condition by itself, true or false for every record.

`XNPV` and `XIRR` work on dates, not equal periods: a year is exactly 365 days, and everything is
measured from the first date in the list, so an earlier date is `#NUM!`. `MIRR` is the only member
of this family that needs no search: ordinary internal rate silently assumes withdrawn amounts are
reinvested at the same rate, while modified IRR asks separately what borrowed money costs and what
proceeds earn, and is solved by formula.

Of four depreciation methods, two declining ones (`DDB` and `DB`) are defined by period — each
charge is taken from what the previous one left — but are computed here by closed form, not by
walking years: the balance falls geometrically until it hits salvage and stops. Otherwise
`DDB(cost, salvage, 10*365, 1)` with life in days would cost three and a half thousand steps for
one number. A period need not be whole: the balance is taken that far along the curve. The `DB` rate
is additionally rounded to three digits, so `DB` and `DDB` diverge even where their rates would
otherwise match.

`AMORLINC` and `AMORDEGRC` follow the French accounting rules, and no document describes them in a
form that could be calculated from. The rules here were worked out from 5,882 answers of Excel and
reproduce all of them. Three are easily missed. A purchase on the very day the first period ends
gets a whole first year. `AMORDEGRC` refuses an asset that lives two years or less, and it charges
half of the rest in the last period but one and all that is left in the last.

### Securities

The standard gives formulas for these functions, and Excel does not follow them in the details that
decide the last digits of an amount. The rules here were worked out from some 100 thousand answers of
Excel over the ends of months, leap years, all five bases and both date systems. What surprises most:

- **`ACCRINT`** counts days from the coupon date before the first interest date, not from the last one
  before the settlement, and from there back to the issue by whole coupons and what is left of one.
  Under basis 1 the days left over are measured against the coupon period that ends on the first
  interest date. FALSE for the last argument leaves only the whole coupons before that date out, and
  the result can be below zero.
- **Basis 2 (actual/360)** gives a coupon period of 180 days in `PRICE`, `YIELD` and `DURATION`. What
  is still to come is what is missing from those 180, while `COUPDAYSNC` counts the days of the
  calendar, 181 to 184. So `COUPDAYS` is not the sum of `COUPDAYBS` and `COUPDAYSNC`.
- **`YIELD` within the last coupon period** counts real days under bases 2 and 3, `PRICE` does not.
  The two are not each other's inverse there.
- **`PRICEMAT` and `YIELDMAT` under basis 1** take every span in years as long as those between issue
  and settlement, so `YEARFRAC` does not give their fractions.
- **A blank cell for a date** is day 0 and ends in `#NUM!`.

`YIELD` and `ODDFYIELD` are found by bisection to the last digit. Excel stops at six to ten right
digits, and at a yield far from the usual ones it gives up with `#NUM!` where there is an answer here.
[What is known to differ](#v1-limitations) otherwise is listed with the other differences.

## Forecasts

`FORECAST.ETS` smooths a series exponentially, with an additive error, trend and season (AAA). That
name is all Microsoft says about it. The rest was worked out from the answers of Excel for some
12,000 series and 20,000 timelines:

- **The timeline** may be in any order. Its step is the one that explains most of the gaps between
  the dates; one, three and six months and whole years are steps by the calendar. A date that is not
  a whole number of steps from the last one gets a value in between.
- **Gaps** are filled along a straight line, or with zeros when the argument for completion is 0. Up to
  30% of the values may be missing; more is `#NUM!`. Several values with one date are averaged, or
  taken together as the last argument says: 1 average, 2 count, 3 count of all, 4 largest, 5 median,
  6 smallest, 7 sum.
- **The weights** are not searched for but chosen from a fixed list, whichever forecasts the end of
  the series best. `FORECAST.ETS.STAT` shows them (1 to 3), then the errors MASE, SMAPE, MAE and RMSE
  (4 to 7) and the step (8).
- **The season** is found when its length is not given or is 1; 0 is none. It is at most 8,784 long.
- **`FORECAST.ETS.CONFINT`** gives half the width of the interval, for 95% unless told otherwise.
- **Errors**: `#N/A` when the two ranges differ in size, `#VALUE!` when one is missing, `#DIV/0!` for
  fewer than two values, `#NUM!` for a wrong option and for dates without a common step.

Finding a season is the least certain part. The answer is Excel's for all but two of 6,000 ordinary
series, and for about 96 of 100 long and noisy ones made to be difficult. Give the length of the season
when you know it. The step is certain wherever the single steps differ by no more than 16%, as those
of any calendar do.

## XML

`FILTERXML(xml, xpath)` gives what the elements or attributes found hold, one below the other, each
read as if it had been typed into a cell. It answers `#VALUE!` when nothing is found, when the
XPath is not one, and when it ends in a number or a text instead of nodes: `count(//b)`.

- A name without a prefix means the namespace of the outermost element. By XPath alone it would mean
  none, and nothing would be found in most documents with an `xmlns`.
- Every prefix the document declares can be used, wherever it is declared. One that stands for two
  namespaces is `#VALUE!`.
- A document with a `<!DOCTYPE>` is refused. Nothing is ever loaded from elsewhere.
- XPath is run by .NET over a tree of its own, which can be cancelled and takes no longer for deeply
  nested documents.

## Thai and Japanese

- **`BAHTTEXT`** writes an amount in Thai words, with satang, in every culture.
- **`NUMBERSTRING(number, form)`** writes a whole number in Japanese characters: `千二百三十四`,
  `壱阡弐百参拾四` or `一二三四`. **`DATESTRING`** gives a date by the years of the emperors:
  `DATESTRING(45000)` is `令和05年03月15日`. An Excel in another language answers `#N/A` to both. Here
  they answer everywhere, and the rules come from workbooks a Japanese Excel has saved.
- **`ASC`** and **`DBCS`** turn characters of full width into those of half the width and back. They do so
  when `CalculateOptions.FormatCulture` is Japanese, Chinese or Korean, and leave the text alone
  otherwise. The pairs are those of Windows; they have not been compared with an East Asian Excel.

## Distributions

Each distribution is a thin read of one of four mathematical functions: incomplete gamma (normal
via error function, chi-square, Poisson), incomplete beta (Student, F, binomial, negative binomial),
log-gamma, and rational approximation for the normal quantile. Accuracy of the whole catalog rests
on them, so incomplete functions use a convergent expansion nearby: series where it converges fast,
continued fraction beyond.

The upper tail is computed with its own expansion, not by subtracting the lower tail from one. The
difference shows immediately: `CHISQ.DIST.RT(60,10)` is 3.6·10⁻⁹, and subtracting two numbers
near one would leave no correct digits. Inverse functions without a closed form are found by
bisection and checked in tests against their own forward function.

The factor in front of these expansions is not made of logarithms of gamma functions, which for
thousands of degrees of freedom are large numbers that nearly cancel. It is written with the distance
of the point from the middle (C. Loader, *Fast and Accurate Computation of Binomial Probabilities*,
2000), so `POISSON.DIST(100000,100000,TRUE)` and `BINOM.DIST(5E8,1E9,0.5,TRUE)` have all their digits.

Some 15 thousand answers were compared with Excel, and where the two differ in more than the last
digits, with a calculation in 45 digits. The largest error found here is 2·10⁻¹³ of the value. Excel is
the one that is off there: from a million degrees of freedom on in the sixth to tenth digit, below a
probability of about 10⁻¹⁵⁰ altogether, and it answers `#NUM!` for `CHISQ.INV` beyond 10¹⁰ degrees of
freedom. The functions here do not follow it into these. They do follow its limits and its choice of
error: up to 10¹⁰ degrees of freedom, `#NUM!` for a probability outside 0 to 1, and a quantile too
large or too small for a double is `#NUM!`.

Excel renamed this catalog in 2010 — `NORMDIST` became `NORM.DIST`, and so on — but old names
still work, and both spellings register to one implementation. One trap is worth remembering:
`CHIDIST` and `CHISQ.DIST` are not the same function. The old name gives the right tail; the new
one gives the left.

## What makes recalculation fast

Changing `Workbook.DateSystem` or passing a different `CalculateOptions.FormatCulture`
requires a fresh pass, even when no cell changed. Reuse a read-only culture from
`CultureInfo.GetCultureInfo` for incremental runs. A mutable culture can change its
separators between calls, so each pass using one recalculates the workbook.

Three things worth knowing if the engine is used on large workbooks:

- **Read-range cache.** Formulas reading the same rectangle share one materialized copy: a column
  of 50,000 `VLOOKUP` against one table materializes it once, not per row. The cache lives between
  `Calculate` calls and is invalidated precisely when anything is written inside the rectangle —
  whether by the engine or by editing through the model. So a lookup table can live on the same
  sheet where results are written.
- **Range subscription index.** Editing a cell must find formulas that read it through a range.
  Identical ranges are merged into one subscription; the rest are laid out by column with an
  interval tree on rows, so lookup does not depend on the number of formulas in the workbook.
- **Lookups do not scan.** From 64 rows on, `VLOOKUP`, `MATCH` and `XLOOKUP` with exact match ask a
  hash table built once per range, and approximate ones halve the range. What still goes through it
  row by row are `*`/`?` patterns, `MATCH(…,-1)` and the next smaller or larger item of `XLOOKUP`
  without a binary search mode. Keep the formulas out of the table they look into: every result
  written into a table makes the next formula read it anew.

## v1 limitations

- **Spills settle by repetition.** Which cells an array fills is known only once it is computed, so
  a formula reading a spill may need another pass. The engine goes over the readers of whatever
  changed until nothing does, up to 32 rounds per `Calculate` call, and warns with
  `SpillDidNotSettle` if arrays still have not settled.
- **Arrays of more than 4,000,000 cells** are not built; the formula answers `#VALUE!`. The blank
  rest of a whole column does not count.
- A workbook that arrived with its own metadata part gets the mark of a dynamic array added to that
  part. When the part cannot be read, a new spill is written as an array formula of the old kind,
  with a `DynamicArrayAsLegacy` warning.
- **`#` works behind one cell**, `A1#` or `Other!A1#`. Behind a name, a variable or a function
  (`Rate#`, `LET(x,A1,SUM(x#))`, `OFFSET(A1,0,0)#`) the formula is saved correctly and Excel
  calculates it, but here it is `#NAME?`.
- **Functions of Excel the engine does not have** are kept and saved as they should be, and answer
  `#NAME?`:
  - what asks a service or reads a file: `IMAGE`, `STOCKHISTORY`, `TRANSLATE`, `DETECTLANGUAGE`,
    `IMPORTTEXT`, `IMPORTCSV`, `COPILOT`, `PY`;
  - `PHONETIC`, and the functions of a Thai Excel other than `BAHTTEXT`: `THAIDIGIT`, `THAIYEAR` and
    the like.

  Excel calculates them when it opens the workbook.
- `CELL("address")` without a reference is `#VALUE!`: there is no active cell to ask about.
- `FORMULATEXT` shows an old formula without the `@` Excel would put into it.
- No R1C1 input except in the text of `INDIRECT`.
- **`INDIRECT` knows only English words** in a table reference, `Sales[#All]`, and `TRUE` or `FALSE`
  for its second argument. An Excel in another language reads its own. `INDIRECT("total#")` behind a
  name is `#REF!`; Excel passes over the `#`.
- `TEXT` uses invariant format codes by default. Set `CalculateOptions.FormatCulture` to the
  locale the format was typed in to read localized separators and, for Russian, localized date
  letters. See [localized formats](styles.md#localized-formats-in-text) for the rules and
  [number formats](styles.md#number-formats) for precision, fractions, elapsed times and
  conditions. Date letters of other languages are not translated. `CHAR` and `CODE` go by the
  character set of the same culture.
- `CELL("width",…)` reports rounded characters. For a stored XLSX column width the
  conversion assumes a seven-pixel digit and five pixels of padding. A different default
  font, zoom or display environment can change the width shown by desktop Excel.
- The file records filtered and manually hidden rows with the same flag. Active criteria
  are inferred from `filterColumn`. A manual hide inside a filtered range counts as
  filtered. Criteria stored only in `extLst` (x14) remain outside this check.
- Arguments are evaluated eagerly: `IF` chooses a ready branch. The result matches Excel because
  functions are pure, but the unused branch is still computed.
- Dynamic dependencies from `INDIRECT`, `OFFSET` and ranges with computed corners do not enter
  the graph: such formulas are always volatile and read current values. Order may lag by one
  pass in rare cases.
- No user-defined functions.
- A linked data type answers `FIELDVALUE` from the fields saved in the file and is `#VALUE!` in
  any other computation. Nothing is fetched: a field Excel would download is `#FIELD!`.
- A reference to another workbook is evaluated from the `externalLink` cache only,
  [see above](#3-d-ranges-and-other-workbooks).

Where the answer is known to differ from Excel's:

| Formula | Excel | Here |
| --- | --- | --- |
| `COUPDAYS` under basis 1, coupons on the ends of months: `COUPDAYS(38596,39872,4,1)` | 92, up to three days off | 91, the days between the two coupons |
| `COUPDAYSNC` under basis 0 at the end of February: `COUPDAYSNC(39872,40785,4,0)` | 90 | 92 |
| `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD` when the odd period ends with the last day of a month: `ODDFPRICE(39411,46022,38904,39447,0.03,0.065,105,1,0)` | 60.74, by no rule that could be found | 64.95, by the definition |
| `YIELD`, `ODDFYIELD` | right to six to ten digits; `#NUM!` for a yield far from the usual ones | right to the last digit |
| `ACCRINT`, `PRICE` and the coupon functions over the first months of 1900 | counts 29 February 1900 in some of them | the calendar as it was |
| securities that end on 31 December 9999 | `#NUM!`, or digits that differ | the value |
| functions of the Analysis ToolPak, securities among them, in a 1904 workbook with a date written as text: `EDATE("1/1/2009",1)` | moves the date by four years twice | takes it as it stands |
| distributions [far out](#distributions): `T.INV(1E-300,1E10)` | −77.9 | −37.0, which is right |
| `POISSON.DIST(0.5,-2,TRUE)` | 7.39 | `#NUM!` |
| `BINOM.INV` when the share is met exactly: `BINOM.INV(23,0.5,5546382/8388608)` | 13 | 12, by the definition |
| `GAUSS`, `ACOS`, `ACOTH` next to zero or one: `GAUSS(1E-10)` | 3.98943E-11, right to a few digits | 3.98942E-11, right to the last |
| `ASIN`, `ACOS`, `ACOTH`, `GAMMALN`, `PMT`, `IPMT`, `PPMT`, `NPV`, and `SINH`, `TANH`, `CSCH`, `COTH` below one | by formulas that could not be found | the last binary digit can be another one |
| `ROUND` and its kin with 2³¹ digits or more | 0, or the next whole number | the number |
| `NETWORKDAYS.INTL` with one number for the holidays: `NETWORKDAYS.INTL(46032,46032,"0000000",46032)`, a Saturday | 1, a holiday counts from Monday to Friday, whatever days are off | 0, a holiday counts on every working day |
| `UPPER("ⅰ")`, `LOWER("Ა")`: circled letters, Roman numerals, accents of ancient Greek, letters new in Unicode | leaves them alone | changes them |
| `SUBTOTAL` where the file no longer describes the filter that hid the rows | leaves the rows out | counts them |
| `FORECAST.ETS` and its kin for a long noisy series without the length of its season | another season in some four of a hundred | the season found |
| `FORECAST.ETS` over dates whose steps differ by more than 16% | sometimes another step | the step that explains most of them |
| `IMCOT`, `IMCSC` and their kin next to a pole: `IMCOT("1E-10i")` | `#NUM!`, or loses the last digits | −10000000000i |
| `ROUNDUP(-107/13,12)` and `ROUND(287316825/1024,11)`, two of some 6,400 | one of two neighbouring numbers | the other one |
| `FILTERXML` of an attribute with a line break in it | keeps the line break | a blank, by the rules of XML |
| the micro sign and the Greek letter: `MATCH("µ",{"μ"},0)` | `#N/A` | 1 |
| what `GROUPBY` and `PIVOTBY` write themselves: `INDEX(GROUPBY(A1:A9,B1:B9,SUM),9,1)` | `Total` in the language of the interface | `Total` |
| `GROUPBY` with several columns of values and one function beside its name: `GROUPBY(A1:A9,B1:C9,HSTACK(SUM,"s"))` | the numbers of other groups, then empty cells | a row for each group and column |
| the empty totals of `PIVOTBY` with several columns of values and one function | numbers of other cells in some of them, or `#VALUE!` for the whole table if a total is an error | empty |
| `GROUPBY` with functions one below the other, `field_relationship` 1 and an order of the fields: `GROUPBY(A1:A9,B1:B9,VSTACK(SUM,MAX),,,-1,,1)` | the total of `MAX` stands at the other end of the table than that of `SUM` | both are where the argument for totals says |
| a logical value to a regular expression: `REGEXTEST(TRUE,"TRUE")` | the word in the language of the interface | `TRUE` |
| `REGEXREPLACE` with a result of more than 32,767 characters: `LEN(REGEXREPLACE(REPT("a",20000),"a","bb"))` | 40000; `#CALC!` from 65,536 on | `#CALC!` |
| `CELL` passed by name: `MAP({"row","col"},CELL)` | 1, 1 | `#VALUE!` |
| a function passed on while the workbook has a name of the same letters for a `LAMBDA`: `BYROW(A1:B9,Max)` | the function | the name, as anywhere else |
| Hebrew and Hindi letters written with their marks apart, compared with `=` | the same as in one character | not the same |

A workbook that iterates is compared against a cache that is one recalculation behind. `57535.xlsx`
stores 1.33333326 in `E5`; Excel recalculates it on opening and shows 1.333333326, which is also
what the engine gives. The oracle below compares with the stored number and counts the cell as a
mismatch.

## How correctness is verified

- **Oracle on real files.** The [pinned XLSX baseline](../tests/Cellwright.Formulas.Tests/oracle-baseline.txt)
  covers the first 400 files in corpus order. The test read 399 and skipped one. Of 1,852
  candidate results, 1,574 were comparable and 1,561 matched (99.2%). The other candidates
  comprise 2 unsupported functions, 164 out-of-scope results and 112 uncomparable results.
  The check compares cached values from the original files, which may be stale.
  For instance, Excel recalculates `SubtotalFilters.xlsx` at `Sheet1!N26` to 3 while
  the two copies in this sample store 6. Both addresses stay in the baseline. A file saved by
  LibreOffice has its answers, and the only `DCOUNT` in the list is one Excel would refuse. The
  test only snapshots cells already carrying formula text before calculation, so shared members
  without their own formula text fall outside this sample. The percentage describes this
  sample and cannot measure full Excel compatibility.
  The same check over `.xls` files covers 43 thousand formulas, 99.96% of which agree, and is
  described in [xls.md](xls.md#how-it-is-verified) together with formula-text comparison against
  NPOI.
- **Excel's own answers** were collected by entering formulas into a running Excel 16.0 with a
  Russian regional format. They lie beside the tests and are held on every run. Where the engine
  knowingly answers something else, the line says so in `cellwright` and gives the reason in
  `why`, and the test asserts that as well: a difference that disappears has to be struck from the
  file on purpose. Nothing in the files depends on the machine the tests run on, or on the year.

  | File | What Excel was asked |
  | --- | --- |
  | [excel-array-formulas](../tests/Cellwright.Formulas.Tests/excel-array-formulas.jsonl) | 6,307 formulas, each typed as today, as before dynamic arrays and with Ctrl+Shift+Enter, and whether Excel puts an `@` into it; 91 differ somewhere |
  | [excel-array-places](../tests/Cellwright.Formulas.Tests/excel-array-places.jsonl) | 125 formulas once more in five other rows, 1,023 answers: where one value of a range is taken, it depends on the row |
  | [excel-array-arguments](../tests/Cellwright.Formulas.Tests/excel-array-arguments.jsonl) | what each of 1,087 arguments makes of a range, an array, text, a logical value or nothing: 15,201 answers |
  | [excel-array-areas](../tests/Cellwright.Formulas.Tests/excel-array-areas.jsonl) | 153 array formulas over areas of another size than their result |
  | [excel-lookup-searches](../tests/Cellwright.Formulas.Tests/excel-lookup-searches.jsonl) | 17,703 searches in 800 unsorted columns, which is where approximate lookups show how they search |
  | [excel-text-order](../tests/Cellwright.Formulas.Tests/excel-text-order.jsonl) | the order of 2,468 texts |
  | [excel-text-survey](../tests/Cellwright.Formulas.Tests/excel-text-survey.jsonl) | 2,446 `TEXT`, `ARRAYTOTEXT` and `VALUETOTEXT` calls under six separator settings; 165 differ, most of them formats with English letters, which Excel rejects under a Russian locale and the engine reads on purpose |
  | [excel-securities](../tests/Cellwright.Formulas.Tests/excel-securities.jsonl) | 4,516 calls of the functions of securities and of `YEARFRAC`, a third of them under the 1904 system; 143 differ for the reasons above |
  | [excel-functions](../tests/Cellwright.Formulas.Tests/excel-functions.jsonl) | 5,646 calls of some 250 functions at the limits of their arguments and with more than one error; all units of `CONVERT`, complex numbers, letters, formats that begin with the point; 35 differ for the reasons above |
  | [excel-newer-functions](../tests/Cellwright.Formulas.Tests/excel-newer-functions.jsonl) | 2,495 calls of the functions Excel 2013 brought, of trigonometry near multiples of π, `BAHTTEXT` and `FILTERXML`; 8 differ |
  | [excel-smoothing](../tests/Cellwright.Formulas.Tests/excel-smoothing.jsonl) | 2,152 forecasts by exponential smoothing: weights, seasons, steps, gaps; 18 differ |
  | [excel-rounding](../tests/Cellwright.Formulas.Tests/excel-rounding.jsonl) | 2,092 numbers whose sixteenth digit decides, rounded and written as text, compared to the last bit; 2 differ |
  | [excel-same-texts](../tests/Cellwright.Formulas.Tests/excel-same-texts.jsonl) | 1,122 comparisons and lookups of texts that look the same; 34 differ |
  | [excel-sheet-numbers](../tests/Cellwright.Formulas.Tests/excel-sheet-numbers.jsonl) | 75 uses of `SHEET` and `SHEETS` in a workbook with chart sheets and hidden ones |
  | [excel-number-rules](../tests/Cellwright.Formulas.Tests/excel-number-rules.jsonl) | 3,511 formulas about rounding, powers, whole steps, depreciation and what cancelling leaves over; 2 differ |
  | [excel-last-bit](../tests/Cellwright.Formulas.Tests/excel-last-bit.jsonl) | 2,211 sums, products, quotients, whole powers, sines and future values, compared to the last bit |
  | [excel-elementary](../tests/Cellwright.Formulas.Tests/excel-elementary.jsonl) | 2,156 logarithms, broken powers, hyperbolic functions and their inverses, compared to within two bits, because the logarithm and the exponential are those of the platform |
  | [excel-sums](../tests/Cellwright.Formulas.Tests/excel-sums.jsonl) | 550 sums over cells that should come to nothing, with the cells |
  | [excel-number-texts](../tests/Cellwright.Formulas.Tests/excel-number-texts.jsonl) | 1,007 texts as numbers, in arithmetic, functions and criteria; 3 differ, digits of other scripts |
  | [excel-distributions](../tests/Cellwright.Formulas.Tests/excel-distributions.jsonl) | 2,762 distributions and inverses out to 1E-300; 143 differ where Excel is off |
  | [excel-matrices](../tests/Cellwright.Formulas.Tests/excel-matrices.jsonl) | 368 elements of inverses and determinants, nearly singular matrices among them; 2 differ in the last digit |
  | [excel-indirect](../tests/Cellwright.Formulas.Tests/excel-indirect.jsonl) | 982 texts for `INDIRECT` in both notations; 26 differ, words of Excel's own language and `#` behind a name |
  | [excel-depreciation](../tests/Cellwright.Formulas.Tests/excel-depreciation.jsonl) | 234 assets under `AMORLINC` and `AMORDEGRC`, with the amounts of all their periods |
  | [excel-dynamic-formulas](../tests/Cellwright.Formulas.Tests/excel-dynamic-formulas.jsonl) | which of 282 formulas the file marks as dynamic arrays |
  | [excel-grouping](../tests/Cellwright.Formulas.Tests/excel-grouping.jsonl) | 3,048 tables of `GROUPBY` and `PIVOTBY`; 71 differ, nearly all for the reasons above |
  | [excel-regular-expressions](../tests/Cellwright.Formulas.Tests/excel-regular-expressions.jsonl) | 1,480 uses of regular expressions; 39 differ: results over 32,767 characters, `TRUE` as text, and patterns whose match ends before it begins |
  | [excel-trimmed-references](../tests/Cellwright.Formulas.Tests/excel-trimmed-references.jsonl) | 475 ranges with points and calls of `TRIMRANGE`, half of them drawn at random; 3 differ |
  | [excel-functions-as-values](../tests/Cellwright.Formulas.Tests/excel-functions-as-values.jsonl) | 419 formulas that pass functions by name, `PERCENTOF` among them; 16 differ |
  | [excel-index-survey](../tests/Cellwright.Formulas.Tests/excel-index-survey.jsonl) | 114 uses of `INDEX`: zero, omitted and single indexes, and what `SUMIF`, `ROW` or the range operator make of the result |
  | [excel-formula-spelling](../tests/excel-formula-spelling.jsonl) | 531 formulas as they are typed and as the file spells them; for 180 the value too, and 15 of these differ |

  Regular expressions are held against PCRE2 itself as well:
  [pcre2-answers](../tests/Cellwright.Formulas.Tests/pcre2-answers.jsonl) has some four thousand random
  patterns, many with a limit of a few steps, so that both engines have to take the same ones. Before
  that, almost three million such lines and the patterns of PCRE2's own tests gave the same answers.

  Another check runs over 878 workbooks others have saved with Excel to record its answers, 128,989
  formulas under East Asian settings. They are not part of the tests: many of their answers belong to
  those settings or to an older build, and where a book and the Excel at hand disagreed, the Excel at
  hand decided.

  6,217 of the formulas also went the whole way, in each of the three forms: saved by the library as
  `.xlsx`, opened and recalculated by Excel. No workbook was refused. The answers were the
  engine's, apart from the differences the files name, `XIRR` in the eighth digit, 26 criteria with
  English words such as `"TRUE"`, which a Russian Excel does not know, and four old formulas that
  give `SORT`, `SORTBY` or `UNIQUE` an array of options. This check needs Excel and is no test.

- **Iteration and cycles** were measured on 39 purpose-built workbooks — cell order, sheet order,
  the stopping rule, text and errors inside a cycle — and the rules they showed are tests.
- **Extreme arguments**: every function is called with counts in the billions, dates past the year
  9999 and numbers at both ends of the range of a double, against a time limit.
- **Parser corpus**: the same files, ~1560 formulas — parse without crashes, `parse → render → parse`
  is stable.
- **Fuzz**: 20,000 random strings; the only allowed exception is `FormulaParseException`.
- **Golden tests** for every semantics bullet above and every function.
