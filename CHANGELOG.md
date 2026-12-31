# Changelog

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow
[semantic versioning](https://semver.org/).

While the major version is zero, breaking changes may land in minor releases: the public surface
is not frozen yet.

## [0.5.5] - 2026-12-31

### Added

- **Tables print in their styles**: the sixty built into Excel and those of the file, with stripes, first and last column, header
  and totals. They printed as plain cells. Empty rows of a table take paper now, as in Excel. See
  [Tables](docs/pdf-export.md#tables).
- `ExcelTable.ShowFirstColumn` and `ShowLastColumn`. Both were lost when a sheet with a table was changed and saved.

### Changed

- **Rows and lines in PDF export are as tall as in Excel.** Calibri 11 takes 15 points; it took 11, so
  wrapped text and sheets without set heights came out a quarter shorter than Excel prints them. Text stands
  where Excel puts it in the cell, and a row without a height is never lower than a line of the workbook's
  font. Page breaks fall elsewhere than before, and `AutoFitRows` follows the same rules. See
  [Line and row height](docs/pdf-export.md#line-and-row-height).
- **The grid prints as large as in Excel.** Excel makes columns up to 7 % wider on paper than on the screen, and rows
  3 % lower. A column without a width was 44 points; under Calibri 11 it is 51.6 now, as Excel prints it. The default
  width a sheet states is used. A table may take more pages across than before, where Excel's does. See [Units](docs/pdf-export.md#units).
- **Numbers without a format are rounded to their column**, as in Excel: `1.23E+12` where it printed `########`, `0.33`
  for 1/3 in a narrow column. No more than eleven digits print. Any fraction such as 1/3 printed as hash marks in
  all but very wide columns. See [What prints](docs/pdf-export.md#what-prints).
- **Borders are as thick as Excel prints them**, twice as before for most kinds, and dashes are as long. Where two cells state
  different lines for the edge between them, the heavier or the darker one shows; it was the line of the cell drawn last.
  See [Borders](docs/pdf-export.md#borders).
- Shades of theme colors are the ones Excel shows. `WorkbookTheme.Resolve` was a step or two off in two of three.
- A format of a rule that states some sides of a border keeps the other sides of the cell (`DifferentialStyle.ApplyTo`).
- **Charts that cross a page break print**, a part on each page. They were left out with a `chart-split` warning,
  which is gone.
- Dates and times without an alignment go to the right, as the numbers they are. A date, `TRUE`, `FALSE` or an error value
  too wide for its column prints as hash marks; it was cut, and read as another date.
- An indent also moves text aligned to the right, and a step is as wide as in Excel.
- **Bold and italic are imitated where the font has no such face**, as in Excel: bold SimSun, MS Gothic or Impact,
  italic Tahoma, a bold `✓`. They printed as plain text. See
  [Bold and italic without a face](docs/pdf-export.md#bold-and-italic-without-a-face).
- Fonts are found by their names in Chinese, Japanese and Korean, such as 宋体 or ＭＳ Ｐゴシック, and so is every font
  of a `.ttc` file. The text printed in Arial, and its Chinese characters in SimSun.
- PDF export now requires Inkwright 0.3.3. When an application also uses `Quillwright.Pdf`, upgrade
  that to 0.3.6 together with this package.
- **An empty cell takes no paper unless it shows a fill or a border**, as in Excel. A column or a block that
  was only made bold, centered or given a number format printed as blank pages.
- A number in a cell with wrap stays whole and prints as `###` when the column is too narrow. It was split
  into lines, and a low row showed only its first digits. `AutoFitColumns` makes room for it.
- Headers and footers without a font of their own print in the standard font of the workbook, not in
  Calibri 10. Row and column headings are as tall as a row.
- Aptos, Aptos Narrow and Aptos Display, the fonts of new workbooks, are replaced with Calibri or Carlito
  where they are not installed. They were replaced with Arial, which is wider.
- In a loaded workbook `CellStyle.Default` means Calibri 11 whatever the file starts from, and
  `StyleId.Default` the default format of the file.

### Fixed

- **`.xls`: conditional formats written by Cellwright work in Excel.** A rule with a bold, italic or colored font made the
  text of the cell invisible, a rule with a fill painted it white, and a rule with a line in the automatic color
  made Excel refuse the file. Fills of Excel's own presets are read; they were lost. Save files with such rules again.
- **`.xls`: theme colors are written as the colors they stand for.** They became automatic: a header in white on an accent
  came out black on black.
- `.xls`: diagonal lines are read, and go the way they should in both directions.
- **`.xlsb`: ordinary text is no longer white.** The colors of the theme for text and background were taken for one another, also in color
  scales and data bars of `.xls`. A file converted to `.xlsx` kept its text white.
- **`.xlsb`: borders, alignment, wrap, rotation, indent, protection and gradients of cells are read.** They were left out without a
  warning. Tables keep their style; each of them got `TableStyleMedium2`.
- **The frame of a merged cell prints on all four sides.** The right and the bottom line were missing.
- **Rows of a new workbook keep their height in Excel on a scaled screen.** At 125 % Excel opened rows of 30 points
  as 24. It does so when a sheet has no view (`sheetViews`), and Cellwright wrote none if there was nothing to say in it.
- **Default column widths and row heights of `.xls` and `.xlsb` are read**, and written to `.xlsx` and `.xls`. A sheet
  that relied on them came back with the columns of an empty sheet. Pictures in `.xls` files are placed by the
  same widths, and a width set in an `.xls` file is marked as set by hand, so Excel keeps it.
- **Saving a loaded workbook keeps the font of cells that have no style.** They wear the default format of
  the file, and it was replaced with Calibri 11: a book that starts from Arial 10 or Aptos Narrow came back,
  and printed, with another font and other column widths. This held for `.xlsx`, `.xlsb` and `.xls`. See
  [The default format of a file](docs/styles.md#the-default-format-of-a-file).
- An `.xls` file whose table of strings is cut short opens with a `TruncatedSst` warning and empty cells for the
  lost text. It stopped with `NullReferenceException`.
- **A `CellRef` or `RangeRef` outside the grid in an interpolated string no longer hangs the program.**
  `$"{default(CellRef)}"` ran without end; it gives an empty text now, as `ToString()` does. A small damaged `.xls`
  or `.xlsb` file could hang the reader this way.
- Merged ranges, hyperlinks, validation and conditional formatting of `.xls` and `.xlsb` that lie outside the sheet are
  dropped, with a `BadMerge` or `BrokenHyperlink` warning for the first two. They were saved with an empty address.
- Frozen panes, hidden grid lines and the zoom of `.xlsb` sheets are read. They were ignored.
- A window that is split but not frozen in an `.xls` file no longer opens as a frozen one. The position of the split was taken for a
  number of frozen rows, thousands of them, and the saved sheet could not be scrolled.
- Cells past the last column of a damaged `.xls` file are left out, as numbers there already were. A text or a formula
  stopped the reader with `ArgumentOutOfRangeException`.
- A damaged `.xls` or encrypted file with a length or an offset that is far too large is read as far as possible or
  refused with `XlsFormatException`. In a dozen places (strings, links, conditional formatting, names, document
  properties, encryption headers, macros) it was `ArgumentOutOfRangeException`.

## [0.5.4] - 2026-12-31

### Changed

- **PDF export draws a character the cell's font lacks with another font**, as Excel does: emoji, `✓` or
  Chinese in Calibri and Arial. They came out as boxes, without a warning. What no font has is now
  [reported](docs/pdf-export.md#characters-the-font-lacks), so an export with `RefuseWhen` may
  refuse a workbook it accepted before.
- A line break or a tab in a cell without wrap prints as a space, and a no-break hyphen as a hyphen. They
  printed as boxes too.
- PDF export now requires Inkwright 0.3.2. When an application also uses `Quillwright.Pdf`, upgrade
  that to 0.3.5 together with this package. `System.Security.Cryptography.Pkcs` must be 10.0.16 or later.

### Fixed

- Text in Wingdings, Webdings and Symbol prints the signs of the font instead of boxes.
- A line break in a cell with wrap (Alt+Enter) starts a new line also when all of the text fits on one.
  It printed on one line, with a box in place of the break.
- **A wrapped cell in a row that is too low prints the beginning of its text.** With the default alignment
  it printed the end, and in the middle of a cell it could print nothing at all. See
  [Wrap and row height](docs/pdf-export.md#what-prints).
- Text with formatting inside the cell stays on one line when the cell does not wrap. A line break split it,
  and the part that did not fit the row was lost.
- `AutoFitColumns` makes room for the whole line when a cell without wrap holds a line break. The column was
  as wide as the longest part, and the text was cut.
- An empty line that ends in `\r\n` takes its room in a wrapped cell. It was left out.

## [0.5.3] - 2026-12-30

### Fixed

- **PDF export of a workbook with an emoji in a wrapped cell** stopped with `ArgumentException` when the
  end of a line fell inside the emoji. Text is now
  [wrapped, clipped and stacked by whole letters](docs/pdf-export.md#what-prints), so an emoji, or a letter with
  its accents, is never taken apart. Clipped and stacked text stopped the export in the same way.
- Half an emoji in a cell, which is what `=MID("😀",1,1)` returns, no longer stops the export. It
  prints as `U+FFFD`, or as the box the font has for it.
- A document that `PdfExporter.Render` returned can be joined, redacted and searched before it is
  saved. Its text came out as other characters, or was not found, with Inkwright 0.3.0.

### Changed

- PDF export now requires Inkwright 0.3.1. When an application also uses `Quillwright.Pdf`, upgrade
  that to 0.3.4 together with this package.

## [0.5.2] - 2026-12-29

### Changed

- PDF export now requires Inkwright 0.3.0. An application can again install it next to the reports,
  forms and signatures of that version. When an application also uses `Quillwright.Pdf`, upgrade
  that to 0.3.3 together with this package.

## [0.5.1] - 2026-12-26

The functions Excel got last: tables by group, regular expressions, trimmed ranges, and functions
passed by their names. Each was compared with a running Excel, 5,422 answers in all, and the regular
expressions with PCRE2, the library Excel has them from. No public member was added, changed or
removed.

### Added

- **[`GROUPBY` and `PIVOTBY`](docs/formulas.md#tables-by-group)** with headings, subtotals, sorting,
  filters, several functions at once and everything `relative_to` can mean, and **`PERCENTOF`**.
- **[Regular expressions](docs/formulas.md#regular-expressions)**: `REGEXTEST`, `REGEXEXTRACT`,
  `REGEXREPLACE`, and match mode 3 of `XLOOKUP` and `XMATCH`, which was `#VALUE!`. They follow PCRE2
  10.46, not .NET, down to the step at which Excel gives a search up.
- **[Functions passed by name](docs/formulas.md#functions-passed-by-name)**: `BYROW(A1:C9,SUM)`,
  `LET(f,MAX,f(A1:C9))`. The file has them as `_xleta.SUM`, and reading and writing translate.
- **[Trimmed ranges](docs/formulas.md#trimmed-ranges)**: `TRIMRANGE`, `A1:.C99`, `A1.:C99` and
  `A1.:.C99`. A file that has them was read before, with `_TRO_TRAILING` in the formula and `#NAME?` for
  an answer. In `.xls` they are stored as Excel does it.
- `THIRD-PARTY-NOTICES.md` with the terms of PCRE2 and of the data of Unicode, also in the package
  `Cellwright.Formulas`.

### Changed

- `BYROW(A1:C3,SUM)` was `#VALUE!` and is calculated. A name or a table of the workbook called `SUM`
  still comes first.
- `OFFSET(A1:C9,0,0,1,1)`, a single cell by its arguments, is stored as a plain formula like in Excel.
  It was marked as a dynamic array.

## [0.5.0] - 2026-12-25

The functions that were missing, and arithmetic that agrees with Excel to the last binary digit. All
that Excel 2013 and 2016 brought are there now, except those that need a service. No public member
was added, changed or removed, but results do change, most of them in the sixteenth digit. Read
*Changed* before upgrading.

### Added

- **Forecasts by exponential smoothing**: `FORECAST.ETS`, `FORECAST.ETS.CONFINT`,
  `FORECAST.ETS.SEASONALITY` and `FORECAST.ETS.STAT`. Microsoft describes the method in one word; the
  rest follows some 30 thousand answers of Excel. See [formulas.md](docs/formulas.md#forecasts).
- **`FILTERXML`**, with namespaces and [the same rules as in Excel](docs/formulas.md#xml). Documents
  with a `<!DOCTYPE>` are refused.
- **Bits and bases**: `BITAND`, `BITOR`, `BITXOR`, `BITLSHIFT`, `BITRSHIFT`, `BASE`, `DECIMAL`.
- **Text**: `UNICODE`, `UNICHAR`, `NUMBERVALUE`, `ENCODEURL`.
- **Mathematics and statistics**: `COMBINA`, `PERMUTATIONA`, `BINOM.DIST.RANGE`, `MUNIT`, `IMSINH`,
  `IMCOSH`, `IMSEC`, `IMSECH`, `IMCSC`, `IMCSCH`, `IMCOT`.
- **Others**: `RRI`, `PDURATION`, `ISOWEEKNUM`, `SHEET` and `SHEETS`, which count hidden sheets and
  chart sheets too.
- **[Thai and Japanese](docs/formulas.md#thai-and-japanese)**: `BAHTTEXT`, `NUMBERSTRING`,
  `DATESTRING`, `ASC` and `DBCS`.
- `WEBSERVICE` is known and answers `#VALUE!`. The engine never opens a connection.

### Changed

- **Every step is rounded as Excel rounds it**, first to 64 binary digits and then to 53. One product
  or quotient of some four thousand ends in another last bit than before, and now it is the one of
  Excel: `1/SIN(PI()/6)` is 2 and was 2.0000000000000004. This holds for the operators, `SUM`,
  `PRODUCT`, `SUMPRODUCT`, averages and the financial functions. Of the differences to the numbers
  Excel had saved in 878 workbooks, half are gone since 0.4.0. See
  [formulas.md](docs/formulas.md#excel-semantics-implemented-deliberately).
- **`^`, `POWER`, `FV`, `PV`, `EFFECT`, `NOMINAL`, `DDB` and `SERIESSUM`** multiply a whole power out, as
  Excel does. The larger the exponent, the more digits change: `1.0000001^1000000` in the twelfth. A
  negative number to a power of 2³² or more is `#NUM!`.
- `LOG(1000)` is 3 and was 2.9999999999999996. `LOG(1000,10)` stays that, in Excel too.
- `ASINH`, `ACOSH`, `ATANH`, `FISHERINV`, `SECH` and the hyperbolic functions go by the formulas of Excel
  and lose the digits it loses: `ASINH(1E-10)` is 1.00000008269037E-10 and was 1E-10. `ASINH(1E300)` is
  `#NUM!` and was 691.47.
- `ATAN2` is `#NUM!` when the quotient of its arguments is out of range, and takes arguments below
  2.2·10⁻³⁰⁸ for 0. `RADIANS` and `DEGREES` agree with Excel to the last bit.
- **Texts that look the same are the same** to `=`, `SWITCH`, `XMATCH`, `XLOOKUP`, `UNIQUE` and
  `SORT`: with or without a soft hyphen or a mark of direction from a web page, with an accent as a
  character of its own, `ﬁ` and `fi`. `XLOOKUP` and `UNIQUE` also take `ß` for `ss` now, which `=` did
  before. `MATCH` and `VLOOKUP` keep going character by character, as in Excel. See
  [formulas.md](docs/formulas.md#excel-semantics-implemented-deliberately).
- **A number exactly between two of 15 digits** is shown and rounded as the lower one, in cells, in
  `TEXT`, `FIXED`, `&` and `ROUND`: `(100000000000001+0.5)&""` ends in 1 and ended in 2. It used to be
  the even one of the two.
- `ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `INT`, `CEILING` and `FLOOR` agree with Excel to the last bit. They
  could be off in the seventeenth digit, and near 10¹⁵ by a whole one. Asked for more places than a
  number has, they leave 15 digits: `ROUNDUP(45023/17,14)` is 2648.41176470588 and was
  2648.4117647058824.
- `SIN`, `COS`, `TAN` and their relatives count with Excel's π, which has 64 binary digits:
  `SIN(PI())` is 1.22515E-16 and was 1.22465E-16. They no longer depend on the operating system.
- The names of `GROUPBY`, `PIVOTBY`, `PERCENTOF`, `TRIMRANGE`, `REGEXTEST`, `REGEXEXTRACT`,
  `REGEXREPLACE`, `IMAGE`, `STOCKHISTORY`, `TRANSLATE`, `DETECTLANGUAGE`, `IMPORTTEXT` and `IMPORTCSV`
  are read without the `_xlfn.` in front of them. The engine does not calculate these.

### Fixed

- A formula with one of those thirteen functions was saved without the `_xlfn.` it needs, and Excel
  showed `#NAME?`. Written like any other function, `SetFormula("REGEXTEST(A1,\"\\d\")")`, it is now
  calculated when Excel opens the workbook.
- `XLOOKUP` and `XMATCH` with a binary search or a nearest value found `ß` for `ss`, and with an exact
  match they did not.

## [0.4.0] - 2026-12-25

Numbers to the last digit. The functions of securities, rounding, powers, sums that should come to
nothing, distributions, numbers in text, characters, units and number formats were compared with
some 200 thousand answers of a running Excel, and corrected where they were off. 19 thousand
of these answers are now tests. No public member was added, changed or removed, but results do
change. Read *Changed* before upgrading.

### Changed

- **Text that reads as a number is one everywhere**, by [one set of
  rules](docs/formulas.md#numbers-in-text): `"1:30"*24` is 1.5 and was `#VALUE!`, and
  `COUNTIF(A1:A9,">1/1/2020")` finds dates. Three things are no longer accepted, as in Excel:
  `"1,5"`, which was read as 15, dates with a `T` before the time, and dates with the name of the
  weekday. Two-digit years from 30 on are in the last century, where they used to begin with 50.
- **What cancelling leaves over is cleared at the end of a formula**: `0.1+0.2-0.3` and
  `SUM(0.1,0.2,-0.3)` are 0 and no longer 5.6E-17. No result is a negative zero.
- **Powers**: `0^0` is `#NUM!` and was 1, `0^-1` is `#DIV/0!`, and `(-8)^(1/3)` is −2.
- **`INDIRECT` reads references, not formulas.** Functions, brackets, several areas, a blank in
  front, and names that stand for a formula such as `OFFSET(…)` are `#REF!`, as in Excel. In return
  it reads R1C1 notation when the second argument is FALSE: `INDIRECT("R3C2",FALSE)` was `#REF!`.
  A1 notation is no longer read then.
- **Names of months and days follow the language of the format**: `[$-419]mmmm` is Russian under
  every culture. It used to follow the culture of the output. See
  [styles.md](docs/styles.md#languages-of-months-and-days).
- **`CHAR` and `CODE` above 127 use the code page of `CalculateOptions.FormatCulture`**, and the
  Western one by default: `CHAR(128)` is `€` and was a control character. `CODE("я")` is 63, the
  code of the question mark, and was 1103. With `ru-RU` it is 255, as in a Russian Excel. `UNICODE`
  and `UNICHAR` are not there yet.
- **The first wrong argument decides the error**: `MOD("x",NA())` and `"abc"+NA()` are `#VALUE!` and
  were `#N/A`.
- **A negative number that rounds to nothing is shown without its minus**: −0.001 under `0.00` is
  `0.00` in PDF, Markdown and formatted CSV. `TEXT` answered that already.
- `&` and `CONCATENATE` cut a text at 32,767 characters, where they answered `#VALUE!`. `LEFT` and
  `RIGHT` no longer cut an emoji in half. `UPPER` drops the accents of Greek and leaves `µ`, and
  `LOWER` ends a Greek word with `ς`.
- `SIN`, `COS`, `TAN` and their relatives are `#NUM!` for angles from 2²⁷ on. Products and quotients
  below 2.2·10⁻³⁰⁸ are 0.
- Arguments Excel refuses are refused: `FACT(-0.9)`, `COMBIN(-0.9,0)`, `QUARTILE(A1:A9,-0.5)`,
  `SYD(100,-10,5,1)`, `DATE(2020,40000,1)` and `NORM.DIST(1E200,0,1,FALSE)` are `#NUM!`.
  `REPLACE("abc",40000,1,"x")`, `SUBSTITUTE("aaa","a","b",TRUE)` and `NOT(" TRUE ")` are `#VALUE!`.
  All of them had an answer. `COT(0)` is `#DIV/0!` and was `#NUM!`.
- `CELL("address",…)` names the sheet when the cell is on another one. `ADDRESS` puts a sheet named
  `TRUE` or `FALSE` in apostrophes.
- Distributions answer with the error Excel has for an argument out of range, and take up to 10¹⁰
  degrees of freedom. `MINVERSE` inverts a nearly singular matrix instead of answering `#NUM!`.
- In a workbook with the 1904 date system the functions of securities and `YEARFRAC` count from the
  day after the one given. Excel does, and the amounts depend on it.

### Added

- `CONVERT` knows areas and volumes: `m2`, `km2`, `ha`, `us_acre`, `ft^2`, `m3`, `in3`, `barrel`,
  `bushel` and the others were `#N/A`.

### Fixed

- **A number format that begins with the decimal point lost the whole part**: 1234.5 under `.00` was
  shown as `.50`, in exported cells and in `TEXT`. It is `1234.50`.
- **`PRICE`, `YIELD`, `DURATION` and `MDURATION` under basis 2** were wrong in every release: the
  coupon period was taken with the days of the calendar and not with 180. `ACCRINT` was off under
  basis 1, for FALSE as its last argument, and around the ends of months. `TBILLEQ` was off for
  bills of more than half a year, and the other functions of securities at the ends of months, in
  leap years and over odd periods. A blank cell for a date gave a number; it is `#NUM!`. See
  [formulas.md](docs/formulas.md#securities).
- `DDB` and `DB` take parts of a period: `DB(1000,100,5,0.5)` was `#NUM!`.
- `INT(4.35*100)` was 434, `MROUND(0.15,0.1)` was 0.1.
- `CONVERT(1000,"mK","K")` was 1000. `ACOT(1E10)` had eight right digits and `ACOT(1E16)` none.
  `GAMMA(171.5)` was right to 12 digits.
- `IMREAL("5%+2i")` and `IMSUM("3--4i",0)` were `#NUM!`, and so were `FACTDOUBLE(-1)`, which is 1,
  and `BETA.DIST(2,1,2,FALSE,2,5)`, which is 0.
- Seconds in text are rounded to the millisecond as in Excel. `TEXT(-0.25,"x")` lost its minus.
- `VALUE("1 1/2")` was the date 1 January 2002 and is 1.5.
- Distributions with large parameters: `POISSON.DIST(100000,100000,TRUE)` was 0.67 instead of 0.50,
  `CHISQ.DIST(1E10,1E10,TRUE)` 0.0017 instead of 0.5, and `BINOM.DIST(5E8,1E9,0.5,TRUE)` below zero.
  The far tails of `T.DIST.2T` were 0, and small probabilities of `T.INV.2T` `#NUM!`. The largest
  error found now is 2·10⁻¹³ of the value.
- **A cell with a date or time format kept its number to the millisecond only.** Formulas counted
  with the rounded number, and saving the workbook wrote it. The number of the file is now kept to
  the last digit, and 29 February 1900 stays that day.
- `COUPPCD` with a coupon date before 1900 made saving the workbook fail.

## [0.3.0] - 2026-12-25

Formulas over whole ranges. `SUM(IF(A1:A9>0,B1:B9))` and `SUMPRODUCT((MONTH(A1:A9)=7)*B1:B9)` took
one value out of a range and gave a wrong number without a warning. The engine now goes through the
range, as Excel does. The rules were read off a running Excel, and so were most corrections below:
more than 50 thousand of its answers are now tests. No public member was added, changed or removed,
but results do change. Read *Changed* before upgrading.

### Changed

- **A function made for one value is run for every value of a range**, at any depth:
  `SUM(LEN(A1:A9))`, `MEDIAN(IF(…))`, `SUM(VLOOKUP(A1:A3,…))`. A result of several values fills
  cells, so `SetFormula("LEN(A1:A9)")` and `SetFormula("A1:A9")` now fill nine of them instead of
  showing one value. Write `@A1:A9` for one value. See
  [formulas.md](docs/formulas.md#how-a-formula-reads-a-range).
- **Formulas of files keep the meaning they had when they were written**: one value where one
  belongs, unless the file stores an array formula. `.xls` and `.xlsb` books are now read this way
  too. What always went through whole ranges in Excel does so here: arguments of `SUMPRODUCT`, and
  `LOOKUP(2,1/(A1:A9="x"),B1:B9)`. `TRANSPOSE`, `FREQUENCY` and other old array functions no longer
  spill from a plain formula of a file. `cell.SetFormula(cell.Formula)` enters a formula anew and
  can change its result.
- **Calls of VBA functions in `.xls` files** are read as formulas and answer `#NAME?` once the
  workbook is calculated, as in `.xlsx`. They used to come in as values.
- **Whole columns count to the end of the sheet**: `SUM((A:A="")*1)`, `COUNTBLANK(A:A)`,
  `MAX(ROW(A:A))`. A result as long as the sheet, such as that of `A:A*2`, fits only into row 1 and
  is `#SPILL!` below it.
- **`Evaluate`** answers with the first value of a range, not with the one beside the origin cell.
- **An empty cell given for an optional argument** is 0 and no longer an argument left out:
  `FLOOR.MATH(7,E1)` is 0. An argument left out between commas counts where Excel counts it:
  `COUNT(1,)` is 2 and `AVERAGE(4,)` is 2.
- **A value where a function wants cells** is `#VALUE!`: `COUNTIF({1,2},1)`, `RANK(1,{1,2})`. So is
  a reference to several areas or a 3-D range where Excel takes neither: `(A1:A2,C1:C2)*2`,
  `COUNTIF(Jan:Mar!A1,1)`.
- **Functions of the Analysis ToolPak** (`EDATE`, `YEARFRAC`, `DEC2BIN`, `CONVERT` and their kin)
  refuse a range where one value belongs, and logical values: `EDATE(A1:A3,1)` is `#VALUE!`. An
  array computed from the range is taken value by value: `EDATE(A1:A3+0,1)`.
- **Text is compared in the order of words**, not of character codes: `"é"<"f"`, and `co-op` stands
  between `coop` and `cop`. This moves results of `SORT`, `<` and lookups that go by order.
- **Numbers are compared by 15 digits**: `0.1+0.2=0.3` is TRUE. The same goes for `SWITCH` and
  criteria.
- **Criteria** of `COUNTIF`, `SUMIFS` and their kin find values of their own type only, except that
  a number also finds text that reads as it. `COUNTIF(A1:A9,0)` no longer counts blank cells. An
  error among the cells to be summed is the result.
- **Text conditions of `DSUM` and its kin** find what begins with them, `Al` finds Alpha. A
  criteria range of headings only, and field 0 of `DCOUNT`, are `#VALUE!`.
- **Approximate lookups search as Excel does**, halving the range, which shows in data that is not
  sorted.
- **`MAP`, `BYROW` and `BYCOL` hand cells to their `LAMBDA`**, so `ROW(x)` and `SUM(x:C3)` work in
  it. `MAP` does not repeat a single value for a longer array: `MAP(A1:A3,5,…)` is `#VALUE!`. So is
  a `LAMBDA` with more parameters than it is given. `REDUCE` and `SCAN` need all three arguments;
  the first may be empty.
- `WRAPROWS` and `WRAPCOLS` are never wider or taller than the data. `VSTACK`, `HSTACK`, `EXPAND`
  and `TOCOL` keep blank cells blank. `TAKE` and `DROP` over a range return a reference.
- Text over 32,767 characters from `CONCAT` and `TEXTJOIN` is `#CALC!`. `TEXT` answers `#VALUE!`
  when its result would be longer than 255.
- Dates are taken as Excel takes them near midnight and near 1900: `HOUR(0.4999999)` is 12, `DATE`
  reads at most 32,767 days, `EDATE(31,-1)` is `#NUM!`.

### Added

- The search mode of `XLOOKUP` and `XMATCH`: last to first, and binary. A call with it was `#NAME?`.
- `INDEX` over several areas, with the number of the area as its fourth argument.
- `WEEKDAY` types 11 to 17, and heights and widths below zero in `OFFSET`.
- Names seen from another sheet (`Sheet1!Rate`), names of the workbook written `[0]!Rate`, and names
  that stand for several areas. All three were `#NAME?`.

### Fixed

Formulas:

- `VALUE("1:30")` added the date of today. `WEEKNUM` ignored its second argument, so
  `WEEKNUM(date,21)` was not the ISO week. `DATEDIF` with `"MD"` and `"YD"` and `YEARFRAC` were off
  by a day or more around the end of February.
- A time without a date lost its last digits in a cell. `A1=TIME(8,30,0)` was FALSE for 08:30, and
  `MATCH`, `VLOOKUP` and `COUNTIF` found only a third of the minutes of a day.
- `TIME` with a negative result or a part above 32,767 is `#NUM!`. It used to be another time.
- `XLOOKUP` with the next smaller or larger item answered 0, and `XMATCH` `#N/A`, when nothing
  matched exactly. A pattern with `~*` found nothing in `MATCH` and `VLOOKUP`.
- `PMT`, `IPMT` and `PPMT` lost digits at rates close to zero and overflowed over long terms. A
  payment type other than 0 and 1 gave wrong amounts in all annuity functions. `CUMIPMT` and
  `CUMPRINC` counted a period too many for limits that are not whole.
- `VDB` was wrong over parts of a period and for a life that is not whole. `AMORDEGRC` and
  `AMORLINC` follow Excel in every one of 5,882 answers. See
  [formulas.md](docs/formulas.md#finance-and-database).
- `BESSELJ`, `BESSELY` and `BESSELK` gave numbers without meaning for arguments above 12 with an
  order close to them or higher: `BESSELJ(13,13)` was 1.27 instead of 0.19. `BESSELI` lost the sign
  of a negative argument under an odd order.
- `HYPGEOM.DIST` answers for impossible counts and is exact for large populations. `TREND` and
  `GROWTH` over a row answer with a row. `LINEST` drops columns that depend on others.
- `SUBTOTAL` and `AGGREGATE` leave out every cell whose formula calls one of them, not only those
  that begin with it. `IMSUM` and `IMPRODUCT` took one cell of a range.
- `:` binds tighter than the space that intersects, and a comma between references tighter than
  arithmetic. `SUM(A1:C3 B2:D4:E5)` and `SUM((A1:A3,C1:C3) A2:C2)` were wrong, `SUM(#REF! #REF!)`
  was `#NAME?`.
- `Sales[[#Totals],[Qty]]` of a table without a totals row was the last value of its data, and
  `Sales[@Qty]` beside the headings a heading. They are `#REF!` and `#VALUE!`.
- `DCOUNT` and `DCOUNTA` without a field counted the unused rows of `A1:B1000` as records. `DGET`
  was `#NUM!` when a second matching record had nothing in the field.
- `SWITCH` hands on an error it meets. `LARGE(A1:A5,1.5)` is the second largest value, not the
  first. `PERCENTILE` of nothing is `#NUM!`. `ADDRESS(2,3,)` was `#VALUE!` instead of `$C$2`.
- A formula over a whole column kept its old result after a write below the last row in use.
- Array formulas entered with Ctrl+Shift+Enter became plain ones when rows or columns were inserted
  or deleted. `FORMULATEXT` and `ISFORMULA` know them in every cell they fill.
- Relative references of a conditional format or validation over several ranges were counted from
  the first range instead of the top left corner of all. This also moved colors in PDF export.

Calculations that stopped or did not end:

- One formula with a date past the year 9999 or a count in the billions ended the calculation of the
  whole workbook with an exception. 65 of 878 workbooks saved by Microsoft 365 could not be
  calculated for such reasons, now all can.
- `VDB`, `AMORLINC`, `AMORDEGRC`, `CUMIPMT`, `CUMPRINC` and `HYPGEOM.DIST` with very large arguments
  ran for minutes or without end.
- A number past the year 9999 in a cell with a date format stopped CSV, Markdown and PDF export, and
  an `.xlsx` with such a number under `[h]:mm` could not be loaded. It stays a number.

Number formats, in `TEXT` and in CSV, Markdown and PDF export:

- A currency sign in brackets, `[$€-407]`, was left out.
- A month right behind a bracket came out as minutes, `[$-409]mmmm yyyy`, and minutes behind a
  literal as the month, `h" h "mm`.
- A negative number lost its minus under `0;@` and `#,##0.00;@`. A number that no section claims is
  `#####`, in `TEXT` `#VALUE!`.
- Formats with a German mark, `_-* #,##0.00 _D_M_-`, were taken for dates, so amounts were loaded as
  dates.
- `General" kg"` printed the word, `[Magenta]` counted as minutes, and dates below zero were shown
  as the year 1. See [styles.md](docs/styles.md#number-formats).

Saving `.xls`, where Excel recalculated many formulas of earlier releases into errors or other
numbers. See [xls.md](docs/xls.md#how-formulas-are-stored):

- Formulas over ranges showed `#VALUE!`, 93 functions of the Analysis ToolPak `#N/A`, and
  `SUM(Jan:Mar!A1)` counted its first sheet only. Brackets and array constants were damaged.
- Formulas with defined names were stored as their last value. Names of the same spelling on several
  sheets were mixed up, and one name that could not be written shifted the ones behind it.
- References past row 65,536 or column IV silently pointed elsewhere. They are now stored as their
  last value, with a warning.
- Array formulas, print areas and titles, the priority of conditional formats and "stop if true" are
  written as such. A name or conditional format with a relative reference too long for the format is
  left out with a warning.
- A formula, text or list too long for one record damaged the sheet or crashed Excel.

Reading `.xls` and `.xlsb`:

- Formulas of Excel 5.0/95 files, array constants, calls with more than 127 arguments, and filled
  formulas whose first cell was overwritten were lost or misread.
- Names that belong to another sheet or another workbook became `#REF!`. Functions of the Analysis
  ToolPak saved by a Russian Excel were not recognized. A link to a workbook in another folder was
  spelled so that Excel refused the `.xlsx` saved from it.
- Conditional formats of `.xlsb` were misread in every release. Its array formulas were copied into
  each of their cells, many references to tables were lost, and print areas and filters ignored.
- Relative references of validations were counted from A1. The text result of a formula longer than
  one record was damaged.

Saving `.xlsx`:

- Excel refused a workbook whose formulas refer to a sheet named `R2D2`, `TRUE` or `«Итоги»`: the
  name was written without the apostrophes it needs.
- A table named without brackets, `SUM(Sales)`, showed `#NAME?` in a cell and made Excel refuse the
  file in a defined name. Such a formula also follows the copy of a sheet to the table there.
- A headerless table damaged by 0.2.0 stayed unreadable after saving it again.
- Renaming a sheet also renamed sheets of other workbooks in links.

### Performance

- Approximate `VLOOKUP`, `HLOOKUP` and `MATCH` no longer copy and scan the table for every formula:
  over long tables they are about a hundred times faster. `SUMPRODUCT` over plain ranges takes a
  twentieth of the time. Short formulas take up to 1.3 times as long as before, exact lookups and
  `SORT` up to 1.4 times.

### Documentation

- [formulas.md](docs/formulas.md#v1-limitations) lists the answers known to differ from Excel's,
  [conformance.md](docs/conformance.md#what-only-excel-could-say) what no document says and only
  Excel itself could answer.
- [worksheet.md](docs/worksheet.md#data-validation) shows how a validation refers to a table: Excel
  refuses the reference itself, but accepts a defined name for it.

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

[Unreleased]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.5.5...HEAD
[0.5.5]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.5.4...v0.5.5
[0.5.4]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.5.3...v0.5.4
[0.5.3]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.5.2...v0.5.3
[0.5.2]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.5.1...v0.5.2
[0.5.1]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.5.0...v0.5.1
[0.5.0]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.2.2...v0.3.0
[0.2.2]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.2.1...v0.2.2
[0.2.1]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.1.5...v0.2.0
[0.1.5]: https://github.com/WrightDocumentSuite/cellwright/compare/v0.1.4...v0.1.5
[0.1.4]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.4
[0.1.3]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.3
[0.1.2]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.2
[0.1.1]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.1
[0.1.0]: https://github.com/WrightDocumentSuite/cellwright/releases/tag/v0.1.0
