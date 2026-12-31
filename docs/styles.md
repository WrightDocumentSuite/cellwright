# Styles

## Model

A style is an immutable `CellStyle` record with six parts:

```csharp
var style = new CellStyle
{
    Font = new FontStyle { Bold = true, Size = 13, Color = ExcelColor.FromRgb(255, 255, 255) },
    Fill = FillStyle.Solid(ExcelColor.FromArgb(0xFF2278D4)),
    Border = BorderStyle.All(BorderEdge.Thin),
    Alignment = new Alignment { Horizontal = HorizontalAlignment.Center, WrapText = true },
    Protection = CellProtection.Unlocked,
    NumberFormat = "#,##0.00",
};
```

Records compare by value, so equal styles automatically collapse to one format on write — register
them as often as you like.

Coverage per ISO/IEC 29500 §18.8:

- **Font**: name, size, bold, italic, strikethrough, five underline kinds (`UnderlineStyle`),
  superscript and subscript (`VerticalAlign`), color, `Family`, `Charset`, and `Scheme` — the
  theme slot that makes the font follow the workbook theme.
- **Fill**: solid and all 17 pattern fills (`FillPattern`) with foreground and background colors,
  plus gradients (§18.8.24) — linear with angle and radial (`path`) with convergence inserts;
  stops with any number of colors: `FillStyle.Gradiented(GradientFill.Linear(from, to, 90))`.
- **Borders**: four sides and diagonal (`Diagonal` + `DiagonalUp`/`DiagonalDown`), all 13
  `ST_BorderStyle` line kinds.
- **Alignment**: horizontal and vertical in every schema variant, wrap, indent, text rotation
  (`TextRotation`, 255 — stacked letters), `ShrinkToFit`, reading direction.
- **Protection**: `Locked` and `Hidden` — by default a cell is locked, as in Excel; meaning
  appears only after `sheet.Protection.Protect()`.

## Colors

```csharp
ExcelColor.FromRgb(0x22, 0x78, 0xD4);   // explicit ARGB
ExcelColor.FromArgb(0xFF2278D4);
ExcelColor.FromTheme(4, tint: -0.25);   // theme slot, darkened
ExcelColor.Auto;                        // consumer decides
```

Excel’s default palette is theme-based, so a theme color is not exotic — it is how most files are
colored. The theme part is carried into the saved file as-is, and cells keep the slot;
`workbook.Theme.Resolve(color)` gives the color it stands for, see [Theme colors](pictures.md#theme-colors). Legacy `indexed` colors resolve on read through a
fixed 64-entry palette.

## Fluent builders (C# 14 extension members)

The type stays a pure record; builders are extension members:

```csharp
CellStyle header = CellStyle.Default.Bold().FontSize(14).Fill(0xFF2278D4).Center().Wrap();
```

Available: `Bold`, `Italic`, `Underline`, `Strikethrough`, `FontName`, `FontSize`, `FontColor`,
`Fill`, `Border`, `NumberFormat`, `Align`, `Center`, `Wrap`, `Unlocked`, `HideFormula`, and
`IsDefault`.

## Applying styles

DOM — through facades (each mutator returns the facade for chaining):

```csharp
StyleId id = book.RegisterStyle(header);      // handle; equal styles get equal handles
sheet.Cell("A1").SetStyle(id);
sheet.Cell("B1").SetStyle(header);            // or pass the record — registered automatically
sheet.Cell("C1").Bold();                      // shortcuts read-modify-intern
sheet.Range("A2:D9").Style(s => s.NumberFormat("0.00%"));  // transform, memoized from source style
```

Streaming — a parallel span of styles:

```csharp
StyleId money = writer.RegisterStyle(CellStyle.Default.NumberFormat("#,##0.00"));
sheet.WriteRow([name, total], [StyleId.Default, money]);
```

A row and column carry their own style — cells without one inherit it. One record formats the
whole row, not sixteen thousand cells:

```csharp
sheet.Row(1).SetStyle(header);
sheet.Column("D").SetStyle(CellStyle.Default.NumberFormat("0.00%"));
```

## Number formats

`CellStyle.NumberFormat` is a format code (`""` = General). Codes that match a builtin (for example
`0.00%`, `#,##0.00`, `m/d/yy h:mm`) are written with a builtin id; others get custom ids (164+).
On read, date-like formats automatically turn serial numbers into `DateTime`/`TimeSpan`. A number
too large for either stays a number. `GetDateTime()` is even to the millisecond, so 8:30 is just
that. The value still knows the number of the file to the last digit: `ToSerialNumber()` returns
it, formulas count with it, and it is saved again unchanged.

The formatted cell and the formula `TEXT(value, mask)` share the numeric, fraction and
time renderers. For `TEXT`, `General` has an eleven-character budget excluding the sign.
It can switch to scientific notation or round the displayed value. Concatenation has
a wider budget, so `A1&""` can preserve more digits. The underlying value stays intact.

- Conditions such as `[<10]0" small";[>20]0" large";0` select the first matching
  section. With one condition the fallback is General. With two conditions, include
  a third section if the intervals leave a gap, or TEXT returns `#VALUE!` there and a
  cell shows `#####`.
- In scientific formats, the number of mantissa positions before the decimal point
  determines the exponent step. For example, `##0.0E+00` displays 0.5 as `500.0E-03`.
  The case of the exponent marker and literal punctuation are preserved.
- In `# ?/?` the denominator can be at most 9. In `# ??/16` it stays at 16.
  Question marks reserve spaces for missing digits. Literal separators between the
  whole number and fraction disappear when either part is omitted, with spaces
  retained for alignment. Compare formatted strings without trimming them.
- An elapsed unit such as `[h]` accumulates across days. Use `[h]:mm:ss.000` for
  signed durations with milliseconds. The value is rounded once at display precision,
  so a carry from seconds also increments minutes and hours. Excel shows a duration below
  zero only in workbooks with the 1904 date system and fills the cell with number signs in
  the others. Behind a day or a year, as in `d [h]:mm`, the brackets mean nothing.

The rules below were read off Excel on grids of formats and values. They are the ones that are easy
to get wrong from the documentation alone.

- **A section that only negative numbers can reach prints the magnitude.** The sign is whatever
  that section writes itself — parentheses, a literal minus, nothing. That is the second section
  of `0;(0)`, and also a section under `[<0]`, `[<=-1]` or `[=-5]`. A conditional section that
  positive numbers can reach as well keeps the minus: `[<5]0;0` prints −3 as `-3`. The
  catch-all after a conditional first section drops the sign, except after `[=n]` and after
  `[>n]` or `[>=n]` with a positive `n`.
- **A last section with `@` is for text alone.** `0.00;@` has one section for numbers, so a
  negative one is shown by it and keeps its minus. `[>100]0.0;@` leaves the numbers up to 100
  without any section: `#####` in a cell, `#VALUE!` in `TEXT`. Without the `;@` they would be
  shown as General.
- **`m` and `mm` are minutes** behind hours or seconds that no other `m` has followed yet, and
  right in front of seconds. What else stands in between, a literal, a colour or a day, changes
  nothing: `h"x"mm` shows 12x30. Anywhere else, and with three letters or more, it is the month.
- **Of a part in brackets only the currency is shown.** `[$€-407]` prints `€`: what stands between
  the dollar sign and the first hyphen, each character for itself. The mark of a language behind
  the hyphen [names the months](#languages-of-months-and-days). Two such parts in one section are no
  format to Excel, and `#VALUE!` in `TEXT`. A cell here shows both, and the first names the language.
- **`General` may have company**: `General" kg"`, `0;[Red]-General`. CSV and Markdown show 15 significant
  digits, for they know no column width; [PDF export](pdf-export.md#what-prints) rounds to the column, and
  to 11 places at most, as Excel does. Beside digit placeholders or date letters it is no format.
- **A date no calendar has**, below zero or after 31 December 9999, is `#####` in a cell and
  `#VALUE!` in `TEXT`. Under the 1904 system a number below zero is a date with a minus in front.
- **A negative value that rounds to zero** has no minus: −0.001 under `0.00` is `0.00`. A section
  that shows no digits at all keeps it, `"x"` prints −0.001 as `-x`, and so does a whole part before a
  fraction: `# ?/?` prints `-0`.
- **A format may begin with the point.** `.00` shows 0.5 as `.50` and 1234.5 as `1234.50`, `$.00`
  shows 4 as `$4.00`. In scientific notation the mantissa is below one then: `.00E+00` shows 1234.5
  as `.12E+04`.
- **Trailing `#` after the decimal point** shows a digit only while a nonzero digit remains at
  or after it; `0` always shows; `?` leaves a space. So `0.##0` prints 0.5 as `0.50` — the
  middle `#` is filled because the closing `0` has to be.
- **A comma is a separator only where it touches a digit placeholder.** Between placeholders it
  groups thousands; a run of commas closing the digits before the point, or closing the format,
  divides by a thousand each. A comma among the decimals that is followed by more digits does
  nothing. Anywhere else it is a literal, and several in a row print once.
- **`@` in a number's section** means "as General": `TEXT(5,"@")` is `5`. Mixed with digit
  placeholders it is not a format — `TEXT` answers `#VALUE!`. `@@` repeats text.
- `_x` reserves the width of `x`; in `TEXT` that is one space.
- A fraction whose numerator is grouped (`#,?/?`) is `#VALUE!` in `TEXT`. Grouping the whole
  part, `#,##0 ?/?`, works.

### Languages of months and days

`[$-419]d mmmm` shows Russian names on every machine and under every culture of the output, and
`[$-409]` English ones. So do the names of a language, `[$-ru-RU]` or `[$-de]`. Without a mark the
names are those of the culture. The mark counts for its section, wherever in it it stands, and
covers months, days, `AM/PM` and the first letter `mmmmm`. Separators stay those of the culture.

The names lie in the library, 107 languages and countries as Excel 16.0 shows them. The cultures of
.NET would not do: they write `мар.` or `март` where Excel has `мар`, change from one version and
platform to the next, and are missing in invariant mode. A country that is not among them has the
names of its language.

- **`[$-FC19]`** is Russian with the months as they stand beside a day, `6 марта`, where `[$-419]`
  gives `6 Март`. Ukrainian (`FC22`), Belarusian (`FC23`) and Lithuanian (`FC27`) have such a form,
  too. `[$-F419]` is Russian in small letters.
- **`[$-F800]` and `[$-F400]`**, for which Excel takes the long date and the time of the operating
  system, are shown as the rest of the code says, in the culture of the output.
- **The upper half of a longer number** chooses digits and a calendar. It is passed over:
  `[$-2000419]` shows Russian names with the usual digits, and `[$-107041E]yyyy` the year 2026 and
  not the Thai 2569.
- The weekdays `aaa` and `aaaa` and the Japanese eras `ggge` are not known.

### Localized formats in TEXT

Excel stores the second argument of `TEXT` exactly as typed, so a workbook written under a
Russian regional format carries `TEXT(A1,"# ##0,00")` and `TEXT(A1,"ДД.ММ.ГГГГ")`. Cell formats
are not affected: the file always holds them in the invariant vocabulary.

Name the locale the format was written in and `TEXT` reads it as that Excel would:

```csharp
book.Calculate(new CalculateOptions { FormatCulture = CultureInfo.GetCultureInfo("ru-RU") });
```

The translation was measured against Excel under six separator settings:

- The decimal separator of the locale is the decimal point of the format.
- The group separator is a separator only directly after a digit placeholder. Between two it
  groups; at the end of the digits it divides by a thousand — **also when it is a space**.
  `TEXT(0.5,"0,00 %")` under a space-grouping locale is therefore not 50,00 % but a thousandth
  of it, exactly as in Excel. The one exception is a space before the locale's own currency
  sign: `0,00 ₽` keeps both the space and the number.
- A point that is neither separator, followed by a digit placeholder, is not a format:
  `TEXT(1,"0.00")` under a comma-decimal locale is `#VALUE!`. A comma that is neither separator
  is a literal.
- The result uses the locale's separators, with two corrections. A non-breaking space as the
  group separator comes out as a plain space — which is why caches written by a Swedish or
  Russian Excel hold `349 578 723 238,40` with ordinary spaces. And `/` in a date format stays
  `/` whatever the locale's date separator is.

Russian date letters are read under a Russian culture: `Д` day, `М` month, `Г` year, `Ч` hour,
`С` second, and `Основной` for General. A lowercase `м` is minutes wherever it stands; a
capital `М` is a month unless hours or seconds are next to it. Month and day names are Excel's
(`Март`, `мар`, `Ср`, `среда`), not the runtime's, so results do not change with the platform
or its ICU version.

Two things are deliberately not Excel's behaviour. Excel under a Russian format rejects the
English letters and the word `General`; here both vocabularies work, because a workbook
assembled in code usually uses the English ones whatever locale it is calculated under. And
only Russian letters are translated: other languages have their own letters and their own
contextual rules, and none of them has been measured.

## Named cell styles

Masters in `cellStyleXfs` and the name table `cellStyles` (“Normal”, “Heading 1”, currency presets)
survive load and save: masters parse into the same `CellStyle` records — their component indices
point into tables the writer rebuilds, so byte copying here would lie — and each cell format’s
`xfId` is preserved and still names its master. A style that differs only by named-style membership
does not collapse with a duplicate: record equality deliberately includes `xfId`. There is no API
to create named styles — a workbook built from scratch carries one `Normal`.

## The default format of a file

A cell without a style of its own wears the first cell format of the workbook. In a book made here that is
Calibri 11, in a loaded one whatever the file says: Arial 10 in many older ones, Aptos Narrow 11 in new ones.
The same font decides how wide a column of ten digits is and how tall an empty row.

`StyleId.Default` means that format, `CellStyle.Default` always means Calibri 11 without a number format, a
fill or borders. To change one thing and keep the font of the file, start from the cell:

```csharp
Cell cell = sheet.Cell("B2");
cell.SetStyle(cell.StyleValue.Bold());          // the font of the file, in bold
cell.SetStyle(CellStyle.Default.Bold());        // Calibri 11, in bold
```

Saving writes the default format back as the first one, and its font as the first font, which is where
`.xls` and column widths look for it.

## Rich text in a cell

A cell style sets one font for the whole cell. To format part of the text, the format stores a
sequence of runs (`r`), each with its own font (`rPr`). That is `RichText`:

```csharp
FontStyle body = sheet.Cell("A1").StyleValue.Font;

sheet.Cell("A1").SetRichText(RichText.Empty
    .Append("Total: ")
    .Append("42", body with { Bold = true }));

RichText? runs = sheet.Cell("A1").RichText;   // null if no rich formatting
string visible = sheet.Cell("A1").Value.GetText();  // "Total: 42"
```

A run without a font is drawn with the cell font — a run without `rPr`. A run that names a font
names it **whole**: the format cannot say “like the cell but bold”, so a bold run carries family,
size, and color too. Hence the pattern above — take the cell font and change one field; otherwise
the run silently gets Calibri 11 instead of the cell font.

Formatting belongs to the text it decorates. Replacing the cell value removes it — `SetValue`,
`Clear`, and indexer assignment — and `RichText` then returns `null`, not word-level markup for
words that no longer exist. Text whose runs all follow the cell font is stored as a plain string:
the runs would have nothing to say.

The same visible text with different run sets stays different shared-string entries — the format
allows that, and collapsing them would lose formatting.

Not covered here: phonetic hints (`rPh`, `phoneticPr`) are not modeled — see
[worksheet.md](worksheet.md). In `.xls` and `.xlsb`, runs collapse to plain text.

## What is not covered

Differential formats (`dxf`) from a loaded file parse into the model — a conditional-formatting
rule exposes them through `Style` — but the format table is still written from the original markup,
and a format the model cannot express (alignment in a dxf, fill pattern) loses those fields in the
parsed view; the file is unaffected until the rule style is rewritten. Gradients inside a `dxf` are
not parsed.
