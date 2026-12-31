# Worksheet: rows, columns, and everything around cells

Besides values, a worksheet carries what people usually open Excel for: hidden rows, grouping,
auto-filter, links, comments, tables, validation rules, conditional formatting, print settings, and
protection. All of that is modeled; anything that is not is preserved through load and save — see
[Preserving foreign files](#preserving-foreign-files).

## Rows and columns

Facades like `Cell`: a sheet + index pair; mutators return `this` for chaining.

```csharp
sheet.Row(1).SetHeight(28);
sheet.Row(3).Hide();
sheet.Column("B").SetWidth(18).Hide();

sheet.Rows(4, 12).Group();                 // outline level +1
sheet.Columns(3, 5).Group(collapse: true); // group and collapse immediately
sheet.Rows(4, 12).Show();

bool hidden = sheet.Row(3).Hidden;
double? width = sheet.Column(2).Width;     // null — default width
```

`ConfiguredRows` and `ConfiguredColumns` enumerate only what differs from defaults: an empty sheet
does not store a million entries. Adjacent identical columns merge into one `<col min max>` on
write, so `sheet.Columns(1, 100).SetWidth(9)` is one element in the file, not a hundred. Width is
capped at 255 characters: Excel refuses to open a file with more.

A column without a width of its own gets that of its sheet, which `.xlsx`, `.xlsb` and `.xls` all can state. It is
kept through a copy of the sheet and through a change of format, but has no property here.

AutoFit from here is impossible: only a font knows how wide text is. AutoFit therefore lives in
`Cellwright.Pdf` — `sheet.AutoFit()`, see [pdf-export.md](pdf-export.md#autofit).

Hidden rows are honored by `SUBTOTAL` with codes 101–111 and `AGGREGATE` with options 1/3/5/7 —
see [formulas.md](formulas.md).

## Inserting and deleting rows and columns

```csharp
sheet.InsertRows(2, 3);      // three empty rows above row 2
sheet.DeleteRows(10);        // delete row 10
sheet.InsertColumns(4);
sheet.DeleteColumns(2, 2);
```

More than cells move. Row heights and column widths, grouping, merges, hyperlinks, classic and
threaded comments, validation and conditional-formatting rules, table ranges, auto-filter, page
breaks, and sheet-protection exceptions follow. Formulas across the whole workbook are retargeted:
a range that gains a row inside it expands; a reference to a deleted cell becomes `#REF!`; defined
names (including print area) are updated the same way. Absolute references shift together with
relative ones — `$` protects against copying a formula, not against the grid moving underneath.

Deleting rows or columns beyond the stored data leaves earlier cells in the saved file.
A validation, conditional format or editable exception with several target ranges keeps its
surviving ranges. The rule disappears when its last target is deleted.

An array formula of a loaded file, one entered with Ctrl+Shift+Enter, stretches over the rows and
columns inserted into it. When its first row or column is deleted, the next cell takes the formula
over. Excel refuses both edits.

```csharp
// Was: C1 = SUM(B1:B5), D1 = B3*2
sheet.InsertRows(2);       // C1 = SUM(B1:B6), D1 = B4*2
sheet.DeleteRows(4);       // C1 = SUM(B1:B5), D1 = #REF!*2
```

A new row takes the height and outline level of the row above it, but not its hidden state: a row
born invisible would be surprising. Cells pushed past the grid edge are dropped — Excel refuses the
insert in that case; here the overflow simply disappears.

What is lost: saved worksheet markup with coordinates the model does not represent — sort state
(`sortState`), custom views, and “ignore error” flags (`ignoredErrors`). They are dropped rather
than left pointing at the wrong place; a warning arrives in `Workbook.OnWarning` with code
`StructuralEditDroppedMarkup`. Pictures and charts move with their anchored cells (`TwoCell` and
`OneCell` anchors unless `MoveBehavior` is `Fixed`), and chart series references (`c:f`) are
retargeted across the workbook.

## Worksheet appearance

```csharp
sheet.TabColor = ExcelColor.FromRgb(0x22, 0x78, 0xD4);
sheet.ShowGridLines = false;
sheet.ZoomScale = 145;
sheet.FrozenRows = 1;
sheet.Visibility = SheetVisibility.VeryHidden;
```

Visibility is three-way, as in the spec: `Hidden` is restored through the sheet tab context menu;
`VeryHidden` only from the VBA editor — what files use to hide service sheets seriously. The
`IsHidden` property remains for the simple case and sets ordinary `Hidden`.

## Hyperlinks

Excel stores them two different ways: external links as worksheet relationships, internal ones as
a `location` attribute. The model uses one type; `IsExternal` tells them apart.

```csharp
sheet.Hyperlinks.Add(RangeRef.Parse("A2"), "https://example.com", tooltip: "Open site");
sheet.Hyperlinks.Add(Hyperlink.ToLocation(RangeRef.Parse("A3"), "Summary!A1"));

Hyperlink? link = sheet.Hyperlinks.Find(CellRef.Parse("A2"));
sheet.Hyperlinks.Remove(RangeRef.Parse("A2:A3"));
```

## Auto-filter

```csharp
sheet.AutoFilter("A1:D100");
RangeRef? range = sheet.AutoFilterRange;
sheet.RemoveAutoFilter();
```

Filter criteria themselves are not modeled. In a loaded file they are preserved and written back
while the range is unchanged; after moving the filter only the drop-down lists remain — a column
condition that no longer sits in the same place would hide the wrong rows.

## Comments

Classic yellow notes (not threaded comments). Text is flat: rich text is flattened on read.

```csharp
sheet.Comments.Add("B2", "Check the number", author: "Auditor");
CellComment? note = sheet.Comments[CellRef.Parse("B2")];
sheet.Comments.Remove(CellRef.Parse("B2"));
```

While comments are untouched, the `comments` and VML parts are copied byte for byte — yellow box
positions and sizes stay as they were. The first edit regenerates both parts with default geometry:
a box two columns to the right of the cell and four rows tall, like a fresh note in Excel. Form
controls that lived in the same VML are carried verbatim: a checkbox is not the price of fixing a
typo in a comment. New boxes are numbered after preserved shapes, and `o:idmap` declares every
occupied block — a duplicate id would send the file into recovery. Even after removing the last
comment, the sheet keeps its VML while foreign shapes remain.

Geometry is anchored with `x:Anchor`, not absolute shape position — that is how Excel places the
box next to its cell. Shape ids are issued in blocks of 1024 per drawing — one block per sheet —
otherwise two sheets with comments would declare the same `o:idmap` and Excel would treat the file
as needing repair.

## Threaded comments

Discussions with author and replies that Excel introduced instead of yellow notes. This is an
extension, not part of ISO/IEC 29500: parts, content types, and relationships are described in
MS-XLSX 2.1.17–2.1.18; elements — in 2.6.203–2.6.207.

```csharp
Person nadia = book.People.Add("Nadia");
Person tom = book.People.Add("Tom");

ThreadedComment thread = sheet.ThreadedComments.Add(CellRef.Parse("B2"), "Net or gross?", nadia);
sheet.ThreadedComments.Reply(thread, "Net.", tom);
thread.Resolved = true;

foreach (ThreadedComment root in sheet.ThreadedComments.Threads)
    Console.WriteLine($"{root.Cell}: {root.Text} (+{root.Replies.Count})");
```

There are two parts at two levels: threads hang off the sheet; people hang off the workbook,
because an author who writes on three sheets is one person. A comment names its author by id;
`book.People` resolves it. `Add` and `Reply` accept only the exact `Person` object held by that
workbook, and `Reply` accepts only a parent from the same worksheet collection. This prevents a
save from producing dangling person or cross-part parent identifiers.

Nesting is one level deep: a reply to a reply attaches to the thread, not a chain — that is how
the format works and how Excel shows the discussion. `Threads` builds a tree from a flat message
list; `Remove` on the first message takes its replies with it. Malformed imported graphs are
bounded and deterministic: the first message wins a duplicate id, missing parents become roots,
and every member of a parent cycle becomes a root. Load diagnostics report each condition instead
of dropping those messages or walking a cycle forever.

**Stub note.** Next to each thread the file places a classic note with an author like `tc={id}` so
a reader that knows nothing about threads still shows something (MS-XLSX 2.3.7.3). Its `xr:uid`
is normally the same root id, but MS-XLSX makes that correspondence a SHOULD: the mandatory
`tc={id}` author token is the actual key. Reconciliation runs workbook-wide after all sheets load:
the first matching stub's cell (and sheet) moves every message in the thread, each additional stub
gets a full copy with fresh message ids and remapped parents, a root without a stub is removed, and
an orphan stub is removed. UID contradictions are diagnosed and repaired on the next save; a
missing UID is accepted. A real author such as `tc=Reviewer` is not a placeholder because its
suffix is not a GUID; an exact `tc={GUID}` token is reserved by the format and an orphan is removed
with `OrphanThreadedCommentPlaceholderRemoved` rather than silently. Valid stubs are
**regenerated from the threads**. Editing ordinary comments therefore no longer detaches threads
from cells. Moving the last conversation to another sheet transfers its collection-level
`extLst`; if the destination already has a different one, both remain on their respective parts
and `ThreadedCommentCollectionMetadataConflict` reports that they could not be merged safely.

The converse follows: editing threads, comments, or the people list regenerates both parts
together. While none of that is touched, the file carries them byte for byte.

Changing a loaded message's `Text`, `Resolved`, or `Cell` property counts as an edit and is saved;
inserting or deleting rows and columns moves every message in the thread with its cell. A
structural edit that leaves all thread anchors untouched keeps the original part in copy-on-write
mode. When a rewrite is necessary, loaded `mentions` (including their person ids and text ranges)
and `extLst` markup on messages, people, and their containing lists are carried through opaquely.
They also follow a copied sheet. Changing `Text` cannot safely rebase mention/hyperlink ranges or
vendor checksums, so it drops that message's opaque metadata and raises
`ThreadedCommentTextMetadataDropped` through `Workbook.OnWarning`; unrelated container and person
extensions stay intact. `HasOpaqueMetadata` identifies such a message and
`ClearOpaqueMetadata()` performs the same drop explicitly without a warning. An absent source
`dT` stays absent on rewrite rather than acquiring a fabricated current timestamp.

## Excel tables

```csharp
ExcelTable table = sheet.Tables.Add("Sales", "A1:D100");
table.Range = RangeRef.Parse("A1:D150");     // expand

sheet.Tables.Add(new ExcelTable
{
    Name = "Lookup",
    Range = RangeRef.Parse("F1:G20"),
    Columns = ["Code", "Name"],
    StyleName = "TableStyleLight9",
    ShowRowStripes = true,
    ShowFirstColumn = true,                  // the first column in the bold of the style
});
```

`StyleName` is one of the styles built into Excel, `TableStyleLight1` to `21`, `TableStyleMedium1` to `28` and
`TableStyleDark1` to `11`, or a style of the file. `ShowFirstColumn`, `ShowLastColumn`, `ShowRowStripes` and
`ShowColumnStripes` are the check boxes Excel has for it. The style shows in Excel and in
[PDF export](pdf-export.md#tables); `CellStyle` does not know of it, and neither does `StyleValue` of a cell.

Column names come from the header row; empty header cells become `Column2`, `Column3`, and so on,
as in Excel. Table filter state and calculated-column formulas are not modeled: an untouched table
keeps them in its part; any change to a table or to the sheet’s table list regenerates parts from
the model, which loses them. Assigning `Range` can add or remove rows, but not change the width,
because the column definitions would no longer match. Inserting or deleting a column inside a table
updates its definitions and header row, and a new column gets a generated `ColumnN` name.
Assigning a nonblank text value to a header renames that column and updates its structured
references in cells and defined names. A conflicting column name raises `ArgumentException`
before the cell changes. Table names and display names must be unique across sheets.
Structured references (`Table[Column]`, `Table[[#Headers],[Column]]`, `Table[[#Totals],[Column]]`,
`Table[@Column]`) are evaluated by `Cellwright.Formulas`, and so is the name of a table alone,
`ROWS(Sales)`, unless a defined name has the same letters.

### Totals and header rows

`HasTotalsRow` says that the last row of the range holds totals. Put labels and formulas into its
cells like anywhere else:

```csharp
sheet["A6"] = "Total";
sheet.Cell("B6").SetFormula("SUBTOTAL(109,Sales[Qty])");
sheet.Tables.Add(new ExcelTable
{
    Name = "Sales",
    Range = RangeRef.Parse("A1:B6"),
    Columns = ["Region", "Qty"],
    HasTotalsRow = true,
});
```

The table part describes each of these cells, and Excel refuses the whole workbook when the two
disagree. Saving keeps them in step, with these consequences:

- A number, date, logical value or error in a totals row is written as a formula, `900` as `=900`.
  Excel accepts it in no other form. Values in the model do not change, but after loading the file
  such a cell has a `Formula`.
- Editing the totals row of a loaded table regenerates its part only when Excel would refuse the
  original one: a different formula over a built-in total, a reworded label, a formula in a cell
  that had none. Writing a number or text over a built-in total, or clearing a label, keeps the
  part and with it the filter and the calculated columns.
- Deleting the totals row turns `HasTotalsRow` off, as Excel does. Deleting the header row, which
  Excel does not allow, turns `HasHeaderRow` off; the column names stay valid in formulas.
- Excel refuses a table without a row of data. Deleting all of them removes the table, and
  formulas that name it answer `#REF!`.

## Data validation

```csharp
sheet.Validations.Add(DataValidation.List("E2:E100", "\"Yes,No\""));
sheet.Validations.Add(DataValidation.List("F2:F100", "Lookups!$A$1:$A$20"));
sheet.Validations.Add(DataValidation.WholeBetween("G2:G100", 1, 99));
sheet.Validations.Add(DataValidation.Custom("H2:H100", "LEN(H2)<=10"));

sheet.Validations.Add(new DataValidation
{
    Ranges = [RangeRef.Parse("B2:B100"), RangeRef.Parse("D2:D100")],
    Type = DataValidationType.Decimal,
    Operator = DataValidationOperator.GreaterThan,
    Formula1 = "0",
    ErrorTitle = "Positive only",
    Error = "Enter a number greater than zero.",
    ErrorStyle = DataValidationErrorStyle.Warning,
});
```

Extended Excel rules (`x14`, lists from another sheet) live in the sheet’s `extLst` and survive
load-save while rules are unchanged.

**Neither a validation nor a conditional format can refer to a table.** Excel refuses to open a
workbook in which one says `Lookup[Code]`, in this spelling or any other, and the library writes
what it is given. Put the reference into a defined name, which may hold it:

```csharp
book.Names.Add("Codes", "Lookup[Code]");
sheet.Validations.Add(DataValidation.List("E2:E100", "Codes"));
```

## Charts

Charts embedded on a sheet are read and created. `sheet.Charts` lists them; `AddChart` makes one
over a rectangle of cells, from series that name their data by reference.

```csharp
sheet.AddChart(ChartKind.Column, "D2:K17", "Data!$B$2:$B$10",
    categoriesReference: "Data!$A$2:$A$10", title: "Revenue", seriesName: "Sales");

// Several series, in plot order.
sheet.AddChart(ChartKind.Line, "D20:K35", [
    new ChartSeriesDefinition("Data!$B$2:$B$10", Name: "This year"),
    new ChartSeriesDefinition("Data!$C$2:$C$10", Name: "Last year"),
]);

foreach (Chart chart in sheet.Charts)
    Console.WriteLine($"{chart.Kind} '{chart.Title}': {chart.Series.Count} series");
```

`ChartKind` names what the series are plotted as. All eight modelled kinds can be created —
`Column`, `Bar`, `Line`, `Pie`, `Doughnut`, `Area`, `Scatter`, and `Radar`.

A series carries both its references (`ValuesReference`, `CategoriesReference`) and the values
the file cached for them (`Values`, `Categories`). Both are kept on purpose: the references are
what the series *means*, the caches are what it *showed*. `AddChart` fills the caches from the
live cells at that moment, the way Excel fills them when it last drew the chart — a reader that
never recalculates still has something honest to draw, which is what
[PDF export](pdf-export.md#charts) relies on.

The anchor names the cells the chart covers. `"D2:K17"` means exactly that rectangle; the frame
stored in the file reaches one cell further, because a drawing anchor's far corner is exclusive.

**Mutating charts.** An untouched loaded chart writes its raw `chartSpace` back byte for byte. You
can also update a chart's title, series, or cached values via `chart.SetTitle(title)`,
`chart.SetData(...)`, or `chart.RefreshCache()`; structural row/column insertions and deletions
(`InsertRows`, `DeleteRows`, `InsertColumns`, `DeleteColumns`) automatically shift both the chart's
anchor and its series references (`c:f`). Adding or removing any chart regenerates the sheet's
drawing, and then only what the model holds — pictures and charts — is written back; foreign shapes
and text boxes that shared the drawing are lost and reported as `DrawingShapesNotWritten`.

## Conditional formatting

Rules are read, edited, and created anew. Assigning `Priority`, `Ranges`, or `Formulas` on a loaded
rule switches the sheet from lossless markup replay to model-generated markup. Order is by
`Priority`: lower numbers are tried first; `Add` assigns the next free positive value and rejects
collisions by choosing another one. Saving preserves every valid unique priority because pivot
formatting can refer to that number; only non-positive and duplicated values are repaired.
One rule object belongs to at most one worksheet: remove it (or clear its collection) before adding
that same instance elsewhere; use a separate rule instance when both sheets need the rule.
Malformed duplicate priorities retain collection order during evaluation, so the result is still
deterministic before save. Extension-only x14 rules share the same worksheet-wide priority space:
their positive priorities are reserved when ordinary rules are regenerated, while x14 companion
records without a priority reserve nothing. The icon-set stage does not infer a companion link.
The later extended-data-bar stage may pair one only through a single unambiguous GUID match;
orphaned, duplicate, or wrong-type matches remain opaque.

```csharp
sheet.ConditionalFormats.Add(ConditionalFormatRule.CellGreaterThan("B2:B99", 1000, DifferentialStyle.Good));
sheet.ConditionalFormats.Add(ConditionalFormatRule.CellBetween("B2:B99", 0, 100, DifferentialStyle.Bad));
sheet.ConditionalFormats.Add(ConditionalFormatRule.Containing("C2:C99", "urgent", DifferentialStyle.Neutral));
sheet.ConditionalFormats.Add(ConditionalFormatRule.Duplicates("D2:D99", DifferentialStyle.Bad));
sheet.ConditionalFormats.Add(ConditionalFormatRule.Top("B2:B99", 3, DifferentialStyle.Good));

// Write the formula as it would be read in the top-left cell of the range (with several ranges,
// of the rectangle around them): highlight the whole row from one column’s value
sheet.ConditionalFormats.Add(
    ConditionalFormatRule.Expression("A2:F99", "$D2>100", DifferentialStyle.Good));

// Gradients, bars, and icons
sheet.ConditionalFormats.Add(ConditionalFormatRule.Scale("B2:B99", ColorScale.RedYellowGreen));
sheet.ConditionalFormats.Add(ConditionalFormatRule.Bars("E2:E99", new DataBar
{
    MinimumLength = 15,
    MaximumLength = 85,
    ShowValue = false,
}));
sheet.ConditionalFormats.Add(ConditionalFormatRule.Icons("F2:F99", IconSet.TrafficLights));
```

Data bars default to 10% at the minimum and 90% at the maximum, the defaults defined by
SpreadsheetML; added rules must satisfy `0 <= MinimumLength <= MaximumLength <= 100`. An icon
threshold includes an exact match by default; set
`ConditionalValue.GreaterThanOrEqual` to `false` when that boundary is strictly greater-than.
The `Value` of a number, percent, or percentile threshold may also be a formula string; it is
written in the base `<cfvo type="..." val="..."/>` shape that current Excel produces and reads.
Duplicate and unique rules use Excel's value comparison: numeric-looking text is canonicalized, so
the number `1`, text `"1.00"`, and text `" 01 "` are the same occurrence.

A rule colors with a **differential format** (`dxf`) — overrides on top of the cell’s own formatting
— not a full cell style. Only what is listed is set:

```csharp
var overdue = new DifferentialStyle
{
    Bold = true,
    FontColor = ExcelColor.FromRgb(0x9C, 0x00, 0x06),
    FillColor = ExcelColor.FromRgb(0xFF, 0xC7, 0xCE),
    NumberFormat = "0.00%",
};
```

Ready-made `DifferentialStyle.Good`, `.Bad`, and `.Neutral` mirror Excel’s presets. Formats are
interned: two rules with the same `DifferentialStyle` share one `dxf`.

A rule read from a file exposes its format through the same property: the file’s `dxf` table is
parsed and `rule.Style` returns bold, colors, number format, and borders the rule applies. Until
the style is rewritten, the rule keeps pointing at the original format in the saved table — it is
richer than the parsed view (alignment, for example), and there is no reason to drop it after a
read. Assigning `rule.Style` is an ordinary edit: the sheet switches to regenerating rules and the
new format is appended after preserved ones.

While sheet rules are untouched, `conditionalFormatting` blocks return to the file as they were.
The first edit regenerates them from the model; base rules the model does not describe return as
their original XML — they have `IsOpaque` true and `dxfId` still points into the saved format table.
The trailing `x14` extension also returns verbatim. Its rules are not placed in the editable model,
but their priorities remain occupied so adding a base rule cannot create a collision that makes
Excel repair the worksheet. A priority-bearing, non-custom x14 icon set whose name is exactly
`3Stars`, `3Triangles`, or `5Boxes` has a separate read-only projection for evaluation and
printing. Custom `cfIcon` mixtures, `NoIcons`, base-set names carried through x14, and extended
data bars remain opaque and are diagnosed rather than approximated.

A value edit, a zero-count structural edit, and a sheet rename keep the source extension. A real
row/column edit cannot safely retarget every opaque `xm:sqref` on the edited sheet, so it removes
only that sheet's `x14:conditionalFormattings`, preserves unrelated children of `extLst` and x14
rules on other sheets, releases the removed priorities, and reports
`StructuralEditDroppedExtensionConditionalFormats`. Valid x14 formulas cannot contain local-cell
or inter-sheet bang references, so no other sheet needs to be discarded. This prevents a later
save from carrying stale ranges or silently rewriting an x14-only set as a base rule.

## Printing

```csharp
sheet.PageSetup.Orientation = PageOrientation.Landscape;
sheet.PageSetup.PaperSize = 9;                   // A4
sheet.PageSetup.FitToWidth = 1;                  // fit width; height free
sheet.PageSetup.Margins = PageMargins.Narrow;
sheet.PageSetup.PrintGridLines = true;
sheet.PageSetup.CenterHorizontally = true;
sheet.PageSetup.Header = new HeaderFooterText { Default = "&CQuarterly report" };
sheet.PageSetup.Footer = new HeaderFooterText { Default = "&RPage &P of &N" };
sheet.PageSetup.AddRowBreak(30);                 // page break above row 30

sheet.SetPrintArea("A1:H40");
sheet.SetRepeatRows(1, 2);                       // header on every page
sheet.SetRepeatColumns(1, 1);
```

Header and footer codes work like Excel: `&L`/`&C`/`&R` split a line into sections, `&P` is page
number, `&N` is page count, `&A` is sheet name, `&D` is date. Print area and repeating rows are
stored not on the sheet but in built-in names `_xlnm.Print_Area` and `_xlnm.Print_Titles`; these
properties read and write them.

While `PageSetup` is untouched, original elements return as they were — including a link to a
printer-settings part the model does not represent.

## Sheet order and copying

```csharp
book.Sheets.Move("Summary", 0);                    // to first position
Worksheet copy = book.Sheets.Copy("January", "February");   // copy inserted right after original

// When fidelity is a policy decision, inspect diagnostics directly.
SheetCopyResult copied = book.Sheets.Copy("January", "February audit", new SheetCopyOptions
{
    OnWarning = warning => Console.Error.WriteLine(warning),
});
if (copied.HasWarnings)
    Console.WriteLine(string.Join(Environment.NewLine, copied.Warnings));
```

A copy gets everything the model represents: values, styles, formulas, widths and heights, merges,
freeze panes, auto-filter, classic and threaded comments, links, validation rules, conditional
formatting, print settings, protection, pictures, and charts. Every mutable object — including
picture and chart anchors — is copied by value, not shared; immutable image bytes may be shared.
Inserting a row in the copy does not shift a rule, anchor, or conversation on the original.
Threaded messages receive new ids, and reply parent ids are remapped to the copied roots; their
workbook-wide authors are reused. A loaded chart's complete `chartSpace` and child relationships
are cloned into the copy's newly allocated chart part, so its unmodelled axis/layout/style markup
does not disappear merely because the chart was copied.

A copy is a new sheet, not a second name for the same package part. Opaque worksheet markup,
unmodelled shapes/text boxes, and unsupported sheet relationships are therefore not guessed at or
silently claimed as copied. They produce one aggregated warning with stable code
`SheetCopyContentNotCopied`. The three-argument overload returns it in
`SheetCopyResult.Warnings`; both overloads also send it through `Workbook.OnWarning`. Modelled
pictures and charts are still copied even when the source drawing also contains unsupported shapes.

Unqualified formula references naturally resolve on the copy. By default, explicit self references
are retargeted too: a formula, validation/conditional-format formula, internal hyperlink, or chart
series containing `January!A1` becomes `February!A1`. References to other workbooks such as
`[1]January!A1` stay external. Set `RetargetSelfReferences = false` only when intentionally keeping
the historical point-back-to-source behaviour. Table names are workbook-unique, so a copied table
gets its own name, for example `Sales2`. With the default options, `SUM(Sales[Amount])` on the copy
becomes `SUM(Sales2[Amount])` and `ROWS(Sales)` becomes `ROWS(Sales2)`. The copy also gets
independent sheet-scoped names and editable ranges. Workbook-scoped names keep their original
definitions. The same fidelity diagnostic reports table-only raw features that cannot be
regenerated.

Removing a worksheet turns direct A1 references to its cells into `#REF!` and removes names
local to that sheet. A 3-D span shrinks when an endpoint disappears. Adding a new worksheet
under the old name cannot restore a broken A1 reference. To keep links intact, rename the
sheet or move it within the collection.

## Document properties

What the file says about itself — Excel’s Info tab. A workbook created from scratch now ships with
the same `docProps` parts Excel writes, not without them.

```csharp
book.Properties.Title = "Quarterly report";
book.Properties.Author = "Anna Smith";
book.Properties.Company = "Contoso";
book.Properties.Custom["Department"] = CellValue.Text("Finance");
book.Properties.Custom["Approved"] = CellValue.Boolean(true);
```

There are `Title`, `Subject`, `Author`, `Keywords`, `Description`, `Category`, `ContentStatus`,
`LastModifiedBy`, `Created`, `Modified`, `Application`, `Company`, `Manager`, and arbitrary
`Custom` fields — text, number, flag, or date, the four types the format allows.

`Modified` updates on every save unless you set it yourself; a value you set is written as-is.
Fields the model does not name — language, revision, identifier, Word statistics in `app.xml` —
return to the file as they arrived: both parts allow children in any order, so appending generated
fields is safe. Exception — two sheet-name lists (`HeadingPairs`, `TitlesOfParts`): the model
rebuilds them because sheets may have been renamed.

## Protection

Protection in xlsx is not encryption: anyone can read the data; a password only stops editing in
Excel. The model reflects that — it stores a verifier, not the password.

```csharp
sheet.Protection.Protect("hunter2");
sheet.Protection.AllowSort = true;               // what remains allowed
sheet.Protection.AllowAutoFilter = true;
sheet.Protection.EditableRanges.Add(ProtectedRange.For("Entry", "B2:D100"));

book.Protection.Protect();                       // forbid changing the sheet list

bool ok = sheet.Protection.Password?.Matches("hunter2") ?? true;
```

The modern verifier is written: SHA-512 with salt and 100,000 iterations. The legacy 16-bit
checksum (pre–Excel 2013 files) is read and verified but never recreated — it can be brute-forced
in seconds.

## Saving to a file

The path overloads of `Workbook.SaveAsync`, `Worksheet.SaveCsvAsync`, `SaveSanitizedAsync`,
`SaveXlsAsync` and `SaveEncryptedAsync` write a temporary file beside the destination.
They close it and check cancellation before publishing it. A serialization error or cancellation
before replacement leaves the previous file intact. The directory needs space for both files
and permission to create and replace entries. An open workbook can prevent replacement.
Close it and retry. Keep a backup for recovery after a successful replacement.

Stream overloads and direct streaming writers write to their output as they go. Callers that
need rollback for those paths must stage the output themselves.

## Preserving foreign files

Load remembers everything the model does not represent; save writes it back byte for byte: charts,
pivot tables and their caches, pictures, themes, `.xlsm` macros, form controls, chart sheets.
Editing one cell in a real report does not turn it into a bare table. The same applies to small
details inside a sheet: `sheetId` values referenced by revisions and extensions; the `ca` flag on
a formula that must recalculate every time; defined-name attributes such as comment and shortcut
key. The `cm`/`vm` indices linking a cell to dynamic-array and rich-value metadata are the one
exception to "byte for byte": the model knows what they mean and works them out again on save,
so they stay right when the metadata gains a record — see [rich-data.md](rich-data.md).

```csharp
// Everything preserved by default
Workbook book = await Workbook.LoadAsync("report.xlsm");
book.Sheets[0]["B7"] = 42;
await book.SaveAsync("report-updated.xlsm");   // charts and macros intact

// Disable when the file is read-only and memory matters more
var options = new LoadOptions { PreserveUnknownParts = false };
```

Saving a transitional workbook loaded with this option rebuilds modelled tables, notes,
threaded comments and their authors, pictures and charts. It cannot restore discarded
parts such as themes, pivot caches, macros or auxiliary chart parts. Strict chart XML
cannot be mixed into a transitional package. Use the default preservation setting for
templates whose original package features must survive.

How it works:

- **Parts stay put.** A worksheet is saved at the same path inside the package and with the same
  relationship id it arrived with. Relative references in preserved parts keep resolving, and ids
  referenced by raw markup (`pivotCaches`, `externalReferences`, `drawing`) are not reused for our
  own relationships.
- **All sheet positions count the same way.** A defined name’s `localSheetId` includes chart sheets
  and other non-modeled sheets. A workbook of chart sheets only does not gain an artificial
  `Sheet1` on save.
- **Reachability garbage collection.** Parts reachable from the root, workbook, and remaining
  sheets are copied, plus those that were tied to nothing in the source file. Parts from a deleted
  sheet are left behind instead of bloating the new file.
- **Worksheet markup by schema slot.** A worksheet is always regenerated, so its unrecognized
  elements return each to its own `CT_Worksheet` position — otherwise the file fails both validators
  and Excel.
- **Workbook markup by schema slot, too.** `workbook.xml` is regenerated as well, and an element
  the model does not represent goes back into the gap it was found in: after `workbookPr`,
  between the protection and the sheet list, between the sheet list and the defined names, or
  after `calcPr`. This matters for two elements Excel writes into every workbook it saves —
  `mc:AlternateContent` holding the file's last path, and `xr:revisionPtr` — which sit right
  after `workbookPr`. When they come back after `calcPr`, Excel **refuses to open the file**:
  no repair prompt, only "the file is corrupt". Versions before this put everything unknown at
  the end, so a workbook last saved by a current Excel could not be opened in Excel after a
  load and save here.
- **Deliberately dropped.** `calcChain.xml` is not saved: our dependency graph is more reliable
  and Excel rebuilds the chain itself. The `dimension` element is not written — preserved from
  source it would be wrong after the first edit.
- **Broken relationships are repaired.** A relationship pointing at a missing part is not copied:
  such a file would not open. That is the only thing save changes on its own.

## Renaming a sheet

Renaming is not just the tab: formulas on every sheet, defined names (including print area),
validation and conditional-formatting formulas, internal hyperlinks, and in a loaded package chart
`c:f` references and pivot `worksheetSource` follow.

```csharp
book.Sheets["Data"].Name = "Q1 2026";
// SUM(Data!A1:A2) became SUM('Q1 2026'!A1:A2); quotes added per Excel rules
```

Formulas are edited as text, not through parsing: anything not recognized as a reference is copied
verbatim, so spaces, casing, and exotic syntax stay. A sheet name inside a string literal —
`"Data!A1"` — is not a reference and stays as-is. Saved charts and pivot sources are matched by
namespace URI and local name, not by whatever XML prefix the author chose (`c`, `x`, or any other).

### What is not covered

The full list of what load-save changes or loses — per the rule that any deviation from the spec
must be declared:

- **Built-in charts**: `sheet.Charts` exposes the chart kind (including `Bubble` and per-series
  `ChartSeries.Kind` for combined charts), title, and series (`ValuesReference`, `CategoriesReference`,
  `BubbleSizesReference`, plus cached points); `sheet.AddChart(...)` creates a new chart, and
  `chart.SetTitle(...)`, `chart.SetData(...)`, and `chart.RefreshCache()` update an existing one.
  Raw `chartSpace` of an untouched loaded chart is written back byte for byte, while row/column
  insertions and deletions automatically shift both the chart anchor and its `c:f` series references.
  Chart sheets and pivot tables round-trip without API.
- **Sheet copy** rebuilds modelled pictures and charts and retargets explicit self references by
  default. It does not clone opaque worksheet markup or unmodelled drawing objects blindly; such
  omissions are reported as `SheetCopyContentNotCopied` and are available directly from the
  `SheetCopyResult` overload.
- **Sheet rename** updates only chart `c:f` and pivot `worksheetSource`: if foreign markup hid a
  sheet name elsewhere, it stays old there.
- **Styles**: a `dxf` format the model cannot express (alignment, fill pattern) is parsed into
  `rule.Style` without those fields; the file keeps them until the rule style is rewritten. There
  is no API to create named cell styles — loaded ones are preserved.
- **Phonetic hints** (`rPh`, `phoneticPr`) survive load-save while cell runs are not rewritten, but
  are not modeled or regenerated: a hint points at a reading span that no longer exists after text
  replacement.
- **Data table formulas** (What-If, `f t="dataTable"`) are carried verbatim but never recalculated:
  the engine does not understand them. Load warns with code `DataTableFormula`.
- **`securityDescriptor`** on `protectedRange` is lost.
- **`calcChain.xml`** is not saved on purpose: our graph is more reliable; Excel will rebuild.
- **Strict files** (ISO conformance class) are read but do not survive save: the writer is always
  transitional and a package cannot be half one class and half the other. Load warns with code
  `StrictConformance` and disables unrecognized-part preservation, so the saved file contains only
  what the model knows.
- **`mc:MustUnderstand`** — extensions the file requires understanding are carried but not applied;
  load warns with code `MustUnderstand`.
- **`mc:AlternateContent`** is carried as original markup, but the reader does not choose or apply
  a `Choice` or `Fallback` branch. A value that exists only inside such a branch does not reach the
  model.

## Chart API compatibility

Chart kinds keep their published numeric values: Radar is 8 and Bubble is 9. Persisting or
passing an enum value from an older compiled consumer must not reinterpret a radar chart as
a bubble chart. `ChartSeriesDefinition` retains its original three-argument constructor and
three-value deconstruction; bubble sizes and per-series kinds are additional properties and
constructor overloads. The parameterless `ChartCollection` still creates an empty, unattached
collection; use `Worksheet.Charts` when adding or editing charts on a sheet.
