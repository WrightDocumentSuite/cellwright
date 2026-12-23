# Changelog

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow
[semantic versioning](https://semver.org/).

While the major version is zero, breaking changes may land in minor releases: the public surface
is not frozen yet.

## [Unreleased]

## [0.2.2] - 2026-12-23

### Changed

- PDF export now requires Inkwright 0.2.1. An application can again install it next to the reports,
  signatures and stamps of that version. When an application also uses `Quillwright.Pdf`, upgrade
  that to 0.3.1 together with this package.

## [0.2.1] - 2026-12-23

### Fixed

- Excel refused to open a workbook with `LET`, `LAMBDA` or a spill reference `A1#` in a cell,
  defined name, validation or conditional format. They were saved the way they are typed, while a
  file spells them `_xlpm.x` and `_xlfn.ANCHORARRAY(A1)`. Loading takes the prefixes off again, so
  `cell.Formula` shows the typed form for files made in Excel too, and their formulas over `A1#`
  are calculated instead of answering `#NAME?`. See
  [formulas.md](docs/formulas.md#what-happens-to-the-file).
- `[@Column]` was saved as typed: Excel showed `#REF!` for `[@Qty]` and refused to open
  `Sales[@[Qty]:[Price]]`. The file now holds the long form, `[[#This Row],[Qty]]`.
- Excel refused to open a workbook in which the totals row of a table held a formula or a number.
  This also hit tables made in Excel once rows were inserted or deleted, a column was renamed, a
  second table was added or the sheet was copied. Loading and saving such a file with this version
  repairs it. Numbers in a totals row are written as formulas; see
  [worksheet.md](docs/worksheet.md#totals-and-header-rows).
- Excel refused to open a workbook with a table that has no header row, because the table was saved
  with a filter.
- After the totals row of a table was deleted, the last row of data was taken for it and dropped
  out of `Table[Column]`. Deleting the totals or the header row now turns that row off, and deleting
  all the data removes the table.
- `LET` and `LAMBDA` in the calculation engine: a variable may share its letters with a column
  (`LET(a,A1,b,A3,SUM(a:b))`) or its name with a function that is also called
  (`LET(sum,5,SUM(A1:A3)+sum)`), a value may be left out (`LET(x,,x+1)`), and optional parameters
  in square brackets are accepted (`LAMBDA(x,[y],…)`).
- `ENCODEURL`, functions behind a column name with an apostrophe (`Sales['#id]`), and formulas used
  as thresholds of colour scales, data bars and icon sets were written without the `_xlfn.` prefix
  and showed `#NAME?` in Excel.
- A chart series that refers to a defined name such as `Sales` was saved without its cached values
  and came out empty in PDF, because the first letters of the name were read as a column.

### Documentation

- The `SUMPRODUCT` note among the [limitations](docs/formulas.md#v1-limitations) was wrong:
  `SUMPRODUCT(ABS(A1:A3))` takes one value there as anywhere else.

## [0.2.0] - 2026-12-15

### Changed

- PDF export now requires Inkwright 0.2.0. Upgrade the Word and Excel PDF adapters together when an application uses both.
- A circular reference no longer writes 0 into its cells. With iteration off, a cell in a cycle
  and every formula that depends on one keep their previous values, as in Excel;
  `CalculationSummary.SkippedCells` counts them and one `CircularDependents` warning reports the
  formulas stalled behind the cycle. The `CircularReference` warning text changed accordingly.
- `TEXT` under a `FormatCulture` follows Excel's reading of a localized format. A group
  separator after a digit placeholder scales by a thousand even when it is a space, so
  `"0,00 %"` and `"0,00 \"kg\""` under a space-grouping locale no longer print the unscaled
  number; a non-breaking group separator is printed as a plain space; `"0.00"` under a
  comma-decimal locale is `#VALUE!`. See [styles.md](docs/styles.md#localized-formats-in-text).
- Saving to `.xls` writes `#SPILL!`, `#CALC!` and the other errors newer than the format as
  `#VALUE!`, as Excel does, instead of `#N/A`.

### Fixed

- Defined names use offsets from A1 for relative references. `SUBTOTAL` accounts for rows hidden by imported filters.
- Date functions distinguish serials 0 and 60 in the 1900 calendar. `TEXT` preserves format precision, scientific exponents and fraction spacing.
- Excel refused to open a workbook that had been loaded and saved if Excel itself had written
  it: `mc:AlternateContent` and `xr:revisionPtr` in `workbook.xml` came back after `calcPr`.
  Unknown workbook markup now returns to the position it was read from.
- Excel refused to open a workbook holding `#SPILL!` or `#CALC!` — any blocked spill or empty
  `FILTER`. These errors are now written the way Excel writes them, as `#VALUE!` with an
  `_error` rich value, by both the model and the streaming writer, and are read back as
  themselves.
- Text spilled by a dynamic array showed `#VALUE!` in Excel until the workbook was recalculated;
  it is now written inline instead of through the shared string table.
- A dynamic formula with a single result, such as `SUM(A1:A3*2)` or `SEQUENCE(1)`, is saved as a
  dynamic array. It used to be written plain, which Excel opens with `@` and evaluates
  differently. A workbook that arrived with its own metadata part now gets new spills recorded
  in it instead of being downgraded to legacy array formulas.
- A range with named or computed corners — `SUM(First:Last)`, `SUM(S!A1:S!B5)`,
  `A1:INDEX(B:B,n)` — kept its old result after an edit inside it until a forced
  recalculation. Such formulas are now recalculated on every pass.
- `INDEX` over a range returns a reference, so `A1:INDEX(A:A,n)` and dynamic named ranges built
  on it work, as do `SUMIF`, `ROW`, `CELL` and `OFFSET` on its result. A zero or omitted index
  returns the whole row or column instead of `#VALUE!`; a single index into a rectangle, a
  negative index and an index past the used rows of a whole column answer as Excel does.
- `ROWS(A:A)` and `COLUMNS(1:1)` return the size of the grid instead of the used range.
- A dynamic array formula read from a file spills a range it gets from a function —
  `INDEX(t,0,2)`, `OFFSET(A1,0,0,3)` — as it already did a range written out.
- `XMATCH` was written without its `_xlfn.` prefix and showed `#NAME?` in Excel.
- `VLOOKUP`, `HLOOKUP`, `MATCH`, `XLOOKUP` and `XMATCH` return the error of an error key.
  `ERROR.TYPE` numbers `#SPILL!`, `#CONNECT!`, `#BLOCKED!`, `#UNKNOWN!`, `#FIELD!` and `#CALC!`.
- Number formats in `TEXT` and in rendered cells: the sign of conditional sections, a negative
  value that rounds to zero, trailing `#` after the decimal point, literal and scaling commas,
  `@` in a numeric section and grouped fractions follow Excel. See
  [styles.md](docs/styles.md#number-formats).
- The `.xls` writer put the calculation settings in the global substream, where Excel does not
  read them. They are now written in each sheet.
- Aligned the SDK pin (10.0.404) with the linker dependency in all five package projects
  so that `dotnet restore Cellwright.slnx --locked-mode` works from a clean checkout.
- The Windows package check uses a shorter NuGet cache path and includes the PDF
  dependency `System.Security.Cryptography.Pkcs` in the native consumer build.
- Deleting rows or columns keeps earlier cells in the saved range. Rules whose last target
  was deleted disappear. Sparse range queries include the last allocated page.
- Editing a shared formula keeps neighbouring formulas and manual replacements intact.
  Saving to a file path stages the result before replacing the destination.
- Table IDs stay unique across preserved and regenerated tables. Table edits refresh formula
  dependencies, and changing a text header retargets references to that column.
- Sheet copies get independent local names, table references and protected ranges. Removing
  a sheet breaks direct cell references even when another sheet later takes its name.
- Dynamic arrays recover after an obstruction is removed. Recalculation honours date-system
  and format-culture changes, and `TRUE()` and `FALSE()` work in expressions.
- Rebuilding a transitional package with `PreserveUnknownParts = false` retains modelled
  tables, comments, pictures and charts.
- Generated row schemas accept multiple nullable `DateTimeOffset` columns and preserve
  `long` values longer than 15 digits by writing them as text.

### Added

- Iterative calculation. `Workbook.Iteration` (`Enabled`, `MaxIterations`, `MaxChange`) is read
  from and written to xlsx and `.xls` and read from `.xlsb`. With it on, circular references
  are iterated in Excel's order and to Excel's stopping rule; `CalculationSummary.Iterations`
  and `IterationConverged` report the outcome, and `IterationDidNotConverge` warns when the
  rounds run out. See [formulas.md](docs/formulas.md#circular-references-and-iteration).
- Rich values. `Cell.RichValue` exposes linked data types with their fields, errors with
  detail, in-cell images, formatted numbers and nested arrays as a read-only `RichValue`;
  `FIELDVALUE` and the dot notation (`_FV`) read fields in formulas. The rich data of a loaded
  workbook survives a save. See [rich-data.md](docs/rich-data.md).
- `ExcelError.Connect`, `Blocked`, `Unknown` and `Field`.
- `ARRAYTOTEXT` and `VALUETOTEXT`.
- `TEXT` reads Russian date letters (`ДД.ММ.ГГГГ`, `чч:мм:сс`, `Основной`) under a Russian
  `FormatCulture`.
- `[ExcelRow(Strict = true)]` rejects ambiguous header matches and fractional integer inputs.
  `CsvOptions.QuoteText` preserves text that looks like a number, date or boolean on reimport.

## [0.1.5] - 2026-11-09

### Added

- `PdfExportOptions.RefuseWhen` stops a render with `PdfExportRefusedException` on the compromises
  it selects, using the existing diagnostics. `PdfExportRefusal` has ready-made policies.
- `SaveSanitizedAsync` writes a copy without the chosen `ContentCategories` (macros, embedded
  objects, external links, custom XML, signatures) and reports what was removed and what was kept.

### Fixed

- Defined names are dependencies: formulas recalculate when a name's source changes, in the right
  order on the first pass, and when a name is added, removed or redirected. Names follow other
  names, honour sheet scope, and make their users volatile when they use a volatile function.
- Readers of spilled cells recalculate when the array's values change inside the same rectangle.
  Replacing or clearing an anchor takes its spill back, and row and column edits move spills with
  their anchors.
- Adding, removing, moving or renaming a sheet recompiles the formulas that refer to sheets, so
  `#REF!` results, 3-D spans and references to a newly added sheet are up to date.
- A cancelled or failed `Calculate` no longer reports the workbook as calculated or skips the
  retry. `fullCalcOnLoad` is written for a workbook left in that state.
- A range containing the formula itself is reported as a circular reference, as with `A1:A2` in
  A1. Functions that only inspect an address, such as `ROW(A1)` in A1, are not treated as circular.
- Edits to a loaded table's `Range`, a validation's `Ranges` and formulas, a picture's anchor and a
  note's `Cell` are saved. They were previously lost because the original XML was written back.
- Saving a loaded workbook without calculating it keeps shared formulas: members are written as
  ordinary formulas instead of being reduced to their cached values.
- Expanding a shared formula no longer turns a plain value inside the group's range into a formula.
- CSV `MaxInputBytes` is measured in bytes of the source stream, so non-seekable streams and
  multi-byte encodings no longer get a looser limit than seekable ones.
- Text after a CSV field's closing quote is kept as part of the field instead of being dropped.
  The new `CsvOptions.StrictQuotes` turns that and an unclosed quote into `InvalidDataException`.
- Inserting or deleting a column inside a table keeps its column definitions and header row in
  step with its range. A table whose width and definitions disagree is refused at save.

### Changed

- PDF export uses Inkwright 0.1.5 through exact package ranges.

## [0.1.4] - 2026-11-08

### Added

- Package verification now compares every library with the published 0.1.3 API baseline, checks
  exact nuspec dependency ranges, analyzer and SourceLink assets, and installs the resulting
  packages into a trimmed Native AOT consumer.
- Scheduled integration CI downloads workbook corpora at pinned commits with verified SHA-256
  archives and rejects incomplete or unexpectedly skipped test runs. A separate security workflow
  audits the complete dependency graph and fuzzes OOXML, CFB/BIFF, XLSB and encryption entry paths.
- Sheet copying has an opt-in diagnostic result (`SheetCopyResult`) and policy
  (`SheetCopyOptions`). It clones modelled pictures and charts, preserves loaded chart relationship
  graphs, and retargets explicit self-references by default.
- `LAMBDA` closures and higher-order functions (`MAP`, `REDUCE`, `SCAN`, `MAKEARRAY`, `BYROW`,
  `BYCOL`, `ISOMITTED`) in `Cellwright.Formulas`, including defined-name lambdas, direct invocation,
  and automatic `_xlfn.` / `_xlpm.` prefix handling.
- Rich text (`Cell.RichText` / `RichTextRun`) reading and writing in legacy `.xls` (BIFF8 `SST` and
  `RString`) and reading in binary `.xlsb` (`BrtSSTItem` and `BrtCellRString`).
- True incremental chunked streaming in `CsvReader` (`O(row width)` memory), `TimeSpan` duration
  inference, `DocumentLoadBudget` enforcement on CSV inputs, and `Cellwright.Mapping` extensions
  for `CsvReader`, `CsvWriter`, and `Worksheet.ReadTable<TRow>`.
- PDF chart rendering for `Radar` (polygonal spider-web grid and radial spokes) and `Scatter`
  (numeric X-Y coordinate mapping and point markers) in `Cellwright.Pdf`.

### Changed

- PDF export now consumes the matching Inkwright 0.1.4 release through exact package ranges.
- Pin SDK 10.0.403 exactly and refresh SDK-owned linker dependencies in the committed lock files;
  servicing SDK selection must not silently change a locked restore.
- Restore is locked for every project and CI uses a repository-local NuGet cache keyed by the SDK,
  central build files, projects and every lock file. Local package builds receive unique prerelease
  versions; stable package creation is available only through the release verifier.
- Cellwright and Inkwright dependencies are emitted as exact NuGet ranges. The SDK is fixed at
  10.0.403 so implicit build-tool dependencies are reproducible as well.
- The Mapping source generator no longer inherits application Native AOT, trimming, single-file or
  runtime properties when consumed through a project reference.
- The test-only NPOI oracle was updated to 2.7.6, its vulnerable XML dependency is overridden by
  `System.Security.Cryptography.Xml` 10.0.13, and broad NuGet vulnerability suppressions were
  removed.

### Fixed

- Preserve the published chart enum values, the parameterless `ChartCollection` constructor,
  and the three-argument `ChartSeriesDefinition` constructor and deconstruction API.
- Linux PDF tests install metric-compatible fonts and check the expected Calibri-to-Carlito
  substitution without hiding content or chart diagnostics.

- `AutoFitRows` can now opt into measuring merged cells at their combined visible width, including
  merges that span several rows, through `AutoFitOptions.IncludeMergedCells`.
- Copying a worksheet no longer shares mutable picture/chart anchors or silently points explicit
  formulas, validation rules, conditional formats, hyperlinks and chart series back to the source
  sheet. Unsupported opaque content is now reported as `SheetCopyContentNotCopied`.

## [0.1.3] — 2026-08-10

### Added

- **A common load budget** (`Cellwright`, `Cellwright.Xls`) now bounds input, inflated package
  data, XML complexity, cells, text, media, embedded objects and encrypted containers across
  XLSX, XLSB and XLS. Limit failures expose stable machine-readable fields, and asynchronous
  readers propagate cancellation through OPC, CFB, encryption and VBA parsing.
- **Interactive PDF comments** (`Cellwright.Pdf`) export classic notes and threaded roots/replies
  as durable PDF annotations. Tagged output links them through `Annot`/`OBJR`, `StructParent` and
  `ParentTree`, including explicit MCR children when a repeated cell spans pages.

### Changed

- Threaded comments now preserve mentions and extension metadata until the owning text changes,
  reconcile legacy placeholders across sheets, copy malformed duplicate-id graphs deterministically
  and avoid overwriting unrelated package parts during regeneration.
- Conditional-format and formula evaluation gained x14 icon-set integration, safer shared-formula
  expansion and stricter budget accounting for materialized formula text.
- PDF export gained system-font resolution and comment-aware diagnostics while retaining opt-in
  comment rendering.

## [0.1.2] — 2026-08-01

The first release cut from the public repository. It touches no code beyond the PDF package's
dependency.

### Changed

- **The licence is Apache-2.0** instead of MIT: an explicit patent grant and notice requirements,
  neither of which MIT has. `Authors` is now Pavel Deecalov.
- **`Cellwright.Pdf` depends on `Inkwright` as a package** (pinned to `0.1.2`) rather than on
  sources from a neighbouring private repository. Building it publicly used to be impossible for
  anyone but the author, and the error message sent people to clone a repository they could not
  reach.
- **All five packages ship together.** Nothing blocks `Cellwright.Pdf` any more.
- The sources moved to <https://github.com/WrightDocumentSuite/cellwright>; CI no longer fetches
  anything from outside the repository.

### Unlisted

- `Cellwright` 0.1.0 and 0.1.1 — released under MIT and naming the old repository.

## [0.1.1] — 2026-08-01

Package metadata only; the code did not change.

### Changed

- The readme inside the package is now a separate English document with absolute links (the
  nuget.org page resolves no relative ones).
- The repository address in the metadata is <https://github.com/WrightDocumentSuite/cellwright>.

## [0.1.0] — 2026-08-01

The first release. The core — the `Cellwright` package — went to nuget.org; the other four built
and were verified but waited their turn (`Cellwright.Pdf` for `Inkwright` to be published, see
[docs/releasing.md](docs/releasing.md)).

### Added

- **Threaded comments** (`Cellwright`): `ThreadedComment`, `Person`, `sheet.ThreadedComments`,
  `book.People`. Threads are read, created and saved rather than merely surviving a round trip.
  The stub notes older readers rely on are regenerated from the threads on save — so editing
  ordinary comments no longer detaches threads from their cells, and the `ThreadedComments`
  warning has been removed for want of anything left to warn about.
- **Charts** (`Cellwright` + `Cellwright.Pdf`): read (`sheet.Charts` — kind, title, series with
  their references and cached points; the raw `chartSpace` is the source of truth and an untouched
  chart is written back byte for byte), created
  (`sheet.AddChart(ChartKind.Column, "D2:K17", "Data!$B$2:$B$10", …)` — column, bar, line, pie,
  doughnut, area; caches filled from the live cells, and the output passes the official OOXML
  validator) and printed to PDF (axes on round numbers, category labels, a legend, colours from
  the theme accents; a chart across a page break is reported as `chart-split` rather than drawn in
  half). Editing a loaded chart is still impossible — only reading, creating and removing; chart
  sheets round-trip without an API. Regenerating a sheet's drawing no longer loses its charts:
  they are written from the model alongside the pictures.
- **Dynamic array spill** (`Cellwright.Formulas`): a formula returning an array occupies its
  rectangle; an occupied cell, a foreign spill or a merge in the way yields `#SPILL!` in full.
  `A1#` references, `Cell.SpillRange`/`Cell.IsSpilled`, and a file written as an array formula
  with `XLDAPR` metadata — Excel opens it as dynamic, and a reload does not turn the spill into a
  CSE relic. Writing into a spilled cell breaks the spill, as it does in Excel.
- **Writing pictures to `.xls`** (`Cellwright.Xls`): images go into the BSE store, deduplicated by
  content, and the shapes are picture frames anchored in fractions of a cell. PNG, JPEG, BMP (as a
  DIB), EMF and WMF; GIF and TIFF are reported as `PictureFormatNotWritten`. Notes and pictures
  are written as one sheet drawing sharing a single block of shape identifiers.
- **Writing conditional formatting to `.xls`** (`Cellwright.Xls`): the classic `CondFmt`/`CF`
  records with a `DXFN` block. Comparisons and formula rules are written; the text rules and the
  ones about blank and error cells are lowered to the formula they are equal to — the very formula
  Excel itself puts into those rules in xlsx. Colour scales, data bars, icon sets, ranks, averages,
  duplicates and date periods live in `CF12` records the writer does not produce and are reported
  as `ConditionalFormatsNotWritten`; the sheet's other rules are still written.
- **Conditional formatting when printing to PDF** (`Cellwright.Pdf`): rules are worked out rather
  than ignored. Comparisons against literals, text rules, blanks and errors, duplicates and
  uniques, ranks, averages with deviations, all ten date periods, colour scales, data bars and
  icon sets need no formula engine. Expression rules do, and it is handed over through
  `PdfExportOptions.FormulaEvaluator`; without it such a rule is reported
  (`conditional-format-formula`) rather than treated as false. The blanket `conditional-format`
  refusal has been replaced by narrow codes.
- **Rich text in a cell** (`Cellwright`): `RichText`, `RichTextRun`, `cell.RichText` and
  `cell.SetRichText(...)`. The runs of a loaded file are now read and created from code, not only
  carried through a round trip. A run with no font of its own follows the cell's font; replacing
  the value drops the formatting along with the text it described.
- **AutoFit** (`Cellwright.Pdf`): `sheet.AutoFit()`, `AutoFitColumns`, `AutoFitRows`,
  `column.AutoFit()`, `book.AutoFit()` and `AutoFitOptions` with limits, row sampling and
  measuring settings. Fitting measures with what printing measures, so a fitted column prints
  without cutting its text. Wrapped cells, merged cells and hidden rows take no part in fitting a
  width — as in Excel.

### What each package holds

Below is the make-up of the first release rather than a list of changes: there is nothing to
compare it against.

#### Cellwright

The core: primitives, streaming, DOM.

- `CellValue` — a 24-byte tagged union with no boxing; dates at tick precision, serial dates of
  both epochs with the 1900 bug accounted for.
- Constant-memory streaming: `XlsxWriter` (forward-only, UTF-8 straight to the wire) and
  `XlsxReader` (`IAsyncEnumerable<RowData>`).
- A `Workbook`/`Worksheet` DOM with column slices in 512-row pages — not one object per cell.
- A complete worksheet: hidden rows and columns, grouping, auto-filter, hyperlinks, notes, Excel
  tables, data validation, conditional formatting, page setup, sheet and workbook protection, tab
  colour, zoom, document properties.
- Structural editing: inserting and deleting rows and columns, moving everything anchored to them
  and retargeting the whole workbook's formulas; reordering and copying sheets.
- Styles: immutable records with interning, fluent builders on extension members, all of §18.8 —
  pattern and gradient fills, diagonals, text rotation, theme colours, cell protection.
- Lossless editing of foreign files: charts, pivot tables, pictures, themes and `.xlsm` macros
  travel into the saved file as they were.
- Markdown export: `book.ToMarkdown()` and `ExportMarkdownAsync`.
- Diagnostics instead of silent failure: `WorkbookWarning` with codes, `LoadDiagnostics`,
  recovery-oriented loading; `LoadOptions.Limits` against zip bombs.

#### Cellwright.Formulas

- 447 functions, 352 of the 356 in §18.17.7 of ISO/IEC 29500 (all but four Japanese and Thai ones).
- Incremental recalculation over a dependency graph, cycle detection, shared-formula expansion.
- Defined names, structured references `Table[Column]`, 3-D ranges `Q1:Q4!A1`, references into
  closed workbooks from the `externalLink` cache, `LET` and `TEXT`.

#### Cellwright.Mapping

- `[ExcelRow]` + an incremental source generator → `IRowSchema<T>` on static abstract members.
- Zero reflection, Native AOT.

#### Cellwright.Xls

- Reading `.xls` (BIFF8, BIFF5, BIFF2–4) and `.xlsb` (BIFF12) into the same `Workbook`.
- Writing BIFF8: values, styles, notes through the Office Art layer, data validation, page setup,
  hyperlinks, Ptg formula encoding.
- Decrypting XOR/RC4/RC4 CryptoAPI and both MS-OFFCRYPTO schemes; writing an encrypted package
  through `SaveEncryptedAsync` under agile AES-256/SHA-512.
- Extracting VBA sources from `.xlsm` and `.xls` (MS-OVBA decompression).

#### Known limitations

Every deviation from the specification is declared in the documentation rather than passed over in
silence. The main ones as of this release:

- There is no `.xlsb` writer — save to xlsx or `.xls`.
- Conditional formatting is written to `.xls` except for the kinds that live in `CF12` records
  (colour scales, data bars, icon sets, ranks, averages, duplicates, date periods).
- A bare range reference (`=A1:A3`) collapses by implicit intersection rather than spilling; spill
  rectangles are known only after `Calculate()`.
- Pivot tables survive load and save but have no API; a loaded chart can be read and removed, but
  not edited.
- Phonetic hints (`rPh`, `phoneticPr`) survive a round trip but are not modelled, and are not
  restored once a cell's runs are rewritten.

The full lists are in [docs/](docs/).

[Unreleased]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.2.2...HEAD
[0.2.2]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.2.1...v0.2.2
[0.2.1]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.1.5...v0.2.0
[0.1.5]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.1.4...v0.1.5
[0.1.4]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.4
[0.1.3]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.3
[0.1.2]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.2
[0.1.1]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.1
[0.1.0]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.0
