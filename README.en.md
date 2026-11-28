# Mini Excel

[Русский](README.md) · **English**

A browser spreadsheet that behaves like Excel: a tabbed ribbon, a formula bar with hints,
190 functions, **spilling dynamic arrays**, `LET` and `LAMBDA`, named ranges, conditional formatting, data
validation, AutoFilter, notes, number formats, borders, freeze panes, AutoFill, multiple
sheets, charts, and real `.xlsx` import and export (all of the above, charts included,
survive both ways). The UI is available in Russian, Ukrainian and English. No React or Vue: the
core is strict TypeScript, the UI runs on a small custom framework, and Vite builds it.

![Demo workbook: table, number formats, chart, status bar](docs/english.png)

## Features

### Works like Excel

- **Ready / Enter / Edit modes.** Select a cell and start typing to replace its contents.
  `F2` or double-click edits in place, `Esc` cancels, `Enter`/`Tab` commit and move.
  `Alt+Enter` adds a line break, `Ctrl+Enter` fills the whole selection.
- **Navigation:** arrows, `Shift`+arrows to extend, `Ctrl`+arrows to jump to the data edge,
  `Home`, `Ctrl+Home/End`, `PageUp/PageDown`. `Enter` and `Tab` move within the selection.
- **Selection:** drag with auto-scroll, whole rows or columns from the headers, select all
  (`Ctrl+A` picks the current region first, then the sheet), `Ctrl+Space`, `Shift+Space`.
- **Fill handle:** drag in any direction. Continues numeric series, dates, “Item 1 → Item
  2”, and weekday and month names in three languages. Formulas shift their references.
  `Ctrl+D` / `Ctrl+R` fill down and right.
- **Clipboard:** inside the app, formulas (with relative references shifted), styles and
  merges are kept, and cut moves data. Copying to and from real Excel works both ways
  (TSV plus formatted HTML).
- **Rows and columns:** insert and delete several at once, resize with the mouse (all
  selected lines at once), **AutoFit** a column by double-clicking its border, and
  **hide/unhide** rows and columns (`Ctrl+9`, `Ctrl+0`). Formula references shift
  (`A5 → A6`, deleted cells become `#REF!`), including references from other sheets and in
  named ranges. Renaming a sheet rewrites `Old!A1 → New!A1` in every formula.
- **Freeze panes:** top row, first column, or at the selection.
- **Find and replace** (`Ctrl+F` / `Ctrl+H`) in values or formulas, with match case,
  entire cell and `*` / `?` wildcards.
- **Sort** A→Z / Z→A on the current region, with header detection; computed values are
  sorted, not formula text.
- **Status bar** shows average, count, min, max and sum of the selection, plus 50–200 %
  zoom.
- **Undo / redo** for every change.
- **Charts** with a built-in SVG renderer (column, line, pie), built from the selection or
  the current region. Several series work like in Excel: each column (or row) is a series
  and the header gives its name; column charts group the bars and show a legend.

### Data: filter, validation, conditional formatting, notes

| Conditional formatting | AutoFilter |
| ---------------------- | ---------- |
| ![Conditional formatting menu with submenus](docs/cond-format.png) | ![AutoFilter: sort, search, value list](docs/filter.png) |

- **Conditional formatting:** highlight rules (greater than, less than, between, equal to,
  text that contains, duplicate and unique values, blanks), top/bottom N items or N %,
  above/below average, **data bars** (negative values get an axis at zero and red bars to
  the left), 2- and 3-color **color scales**, **icon sets** (Excel's 15 sets: arrows,
  traffic lights, signs, symbols, flags, ratings and quarters, with percent, percentile or
  number thresholds, reverse order and “show icon only”), and formula rules
  (`=$B2>100`, references relative to the top-left cell). Rules stack by priority like in
  Excel; “Clear formats” removes them too.
- **AutoFilter** (`Ctrl+Shift+L`): header buttons and a popup with sorting, search and
  value check boxes (blanks included), **number and text filters** (greater than, between,
  begins with, contains, `?` and `*` wildcards, two conditions joined by And/Or in the
  Custom AutoFilter dialog), across several columns. Filtered rows are hidden,
  their row numbers turn blue, and the status bar and copying only use visible cells.
- **Data validation:** list (comma-separated values or a range), whole number, decimal,
  date, time, text length, and custom formula, with between, greater than and the other
  operators. A list cell gets a drop-down arrow (`Alt+↓`), and an input message appears on
  selection. Invalid input triggers one of Excel's three alert styles: Stop (retry or
  cancel), Warning (continue?) and Information.
- **Notes:** a red corner marker, hover pop-up, add and edit with `Shift+F2`, the context
  menu or the Review tab. Notes move with their cells on sort, insert and move.

![Data validation drop-down list](docs/validation.png)

### Ribbon

| Tab | Contents |
| --- | -------- |
| **Home** | clipboard and format painter; font, size, bold/italic/underline/strike, font and fill color (Excel theme palette); 9 border modes; horizontal and vertical alignment, wrap text, merge & center; number formats, currency, percent, thousands, ± decimals, custom format; **conditional formatting**, format as table; insert and delete cells; AutoSum (sum, average, count, max, min), clear, sort, find, fill |
| **Insert** | format as table, column, line and pie charts, insert function, today's date |
| **Formulas** | insert function, AutoSum, **define name**, **Name Manager** |
| **Data** | sort, **filter** (clear, reapply), **data validation**, find and replace, fill down and right, open and save files |
| **Review** | new, edit and delete notes |
| **View** | freeze panes, gridlines, zoom |

### Formulas

- **Excel-style entry:** clicking a cell while typing a formula inserts its reference,
  dragging inserts a range, and `F4` cycles `A1 → $A$1 → A$1 → $A1`. Function names
  autocomplete with `Tab`, and a tooltip shows the syntax with the current argument
  highlighted.
- **Syntax:** `A1`, `$A$1`, `A1:B10`, whole columns and rows `A:A`, `1:3`, **references to
  other sheets** `Sheet2!A1` and `'My sheet'!A1:B5`, array constants `{1,2;3,4}`, and both
  `,` and `;` as separators.
- **Array math** like Excel 365: `=SUMPRODUCT((B2:B9>100)*C2:C9)` and `=SUM(B2:B5*C2:C5)`.
- **Dynamic arrays like Excel 365:** a formula that returns an array **spills** into the
  neighboring cells (`=SEQUENCE(5)`, `=SORT(UNIQUE(A2:A100))`, `=FILTER(A2:C9,C2:C9>100)`,
  `=B2:B9*C2:C9`). The spill range gets an outline, and its cells show the anchor formula
  greyed out in the formula bar. If data is in the way you get `#SPILL!`. `A1#` refers to
  the whole spill (`=SUM(D2#)`), and `@` is implicit intersection (`=@A1:A10` takes the
  value from the formula's row).
- **Scalar functions over arrays:** `=LEN(A2:A9)`, `=ROUND(B2:B9*1.2,0)`,
  `=COUNTIF(A:A,D2:D5)`, `=XLOOKUP(D2:D5,…)`, `=IF(A2:A9>100,"yes","no")` and
  `=IFERROR(B2:B9/C2:C9,0)` spill element by element, like Excel 365. Range arguments
  (`SUM`, the range in `COUNTIF`) are not lifted.
- **`LET` and `LAMBDA`:** `=LET(s,SUM(B2:B9),n,COUNT(B2:B9),s/n)`, immediate calls such as
  `=LAMBDA(x,x*2)(5)`, lambdas stored in LET variables with closures, **custom functions
  through names** (define `Markup` as `LAMBDA(x,x*1.2)`, then use `=Markup(B2)`; recursion
  works), `ISOMITTED`, and `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`.
- **Named ranges and constants:** `=SUM(Revenue)*(1+VAT)`. Define a name in the Name Box
  (type it and press `Enter`), with Define Name, or in the Name Manager (`Ctrl+F3`). A
  selection matching a name shows that name in the Name Box, typing a name jumps to it,
  and names appear in formula autocomplete.
- **Errors are values:** `IFERROR`, `IFNA` and `ISERROR` catch them, and `IF`, `IFS`,
  `CHOOSE` and `SWITCH` evaluate lazily. `#SPILL!` and `#CALC!` are supported.
- **Dates are Excel serial numbers,** so `=A1+30` and `=B2-A2` work.
- **Auto format on entry:** `=TODAY()` gets a date format, and a sum over currency cells
  gets the same currency format (₴, $…).
- **Memoized evaluation:** a chain of 3,000 dependent formulas computes in milliseconds.

There are **190 functions in 8 categories**, each with a description in three languages:
math (`SUMIF(S)`, `SUMPRODUCT`, `SUBTOTAL`, `ROUND*`, …), statistical (`AVERAGEIF(S)`,
`COUNTIF(S)`, `MIN/MAXIFS`, `MEDIAN`, `STDEV`, `RANK`, `PERCENTILE`, …), logical (`IF`, `IFS`,
`IFERROR`, `SWITCH`, …), text (`TEXT`, `TEXTJOIN`, `SEARCH`, `SUBSTITUTE`, `TEXTBEFORE`, …),
date and time (`EDATE`, `EOMONTH`, `DATEDIF`, `NETWORKDAYS`, `WORKDAY`, …), lookup
(`VLOOKUP`, `XLOOKUP`, `INDEX`, `MATCH`, `OFFSET`, `INDIRECT`, `UNIQUE`, `SORT`, `SORTBY`, `FILTER`,
`VSTACK`, `HSTACK`, `TAKE`, `DROP`, `CHOOSECOLS`, `TEXTSPLIT`, …),
information (`ISBLANK`, `ISNUMBER`, `ISERROR`, …) and financial (`PMT`, `FV`, `PV`, `NPV`, `IRR`, …).

![Insert function dialog](docs/formula-panel.png)

![Summary sheet: cross-sheet formulas, the “Revenue” name and a spilled SORT(UNIQUE())](docs/summary.png)

![Name Manager](docs/names.png)

### Number formats

Excel format codes are supported: `#,##0.00`, `0.0%`, `#,##0.00 "₽"`, `0.00E+00`,
`dd.mm.yyyy hh:mm`, `d mmmm yyyy`, `h:mm AM/PM`, `[h]:mm`, the
`positive;negative;zero;text` sections, `[Red]` colors, `#,##0,"K"` scaling, `[$$-409]`
currencies and `@` text. Separators, month and day names, and the default currency follow
the selected language.

### Import and export

![A workbook saved by Microsoft Excel opened with styles and formats](docs/import.png)

- **`.xlsx` / `.xlsm`** open through ExcelJS with values, formulas (including shared
  formulas and cross-sheet references), fonts, colors (including **theme colors with tints**
  and indexed colors), fills, alignment, wrapping, borders, **number formats**, dates,
  column widths, row heights, merges and **freeze panes**, plus **named ranges**, **dynamic
  arrays** (`A1#`, `@`), **conditional formatting**, **data validation** (including lists
  from other sheets), **notes**, **AutoFilter with its criteria**, **hidden rows and
  columns**, and **charts** (type, title, every series and position).
- **Formulas are verified:** after import, the workbook is recalculated and compared with
  the results Excel cached in the file. A formula that computes differently, or that uses
  an unsupported function, is replaced by the cached value, and you get a warning.
- `.xls` and `.ods` are read with SheetJS, which is also the fallback for unusual `.xlsx`
  files.
- **CSV** import detects the delimiter, handles UTF-8 and windows-1251 and decimal commas,
  and blocks CSV injection.
- **`.xlsx` export** keeps formulas live (newer functions get the `_xlfn.` / `_xlfn._xlws.`
  prefixes so Excel recognizes them), writes typed values, styles, formats, sizes, merges
  and frozen panes, and bakes table-object styling into cell styles. What ExcelJS can't do
  is written straight into the package: workbook names, dynamic-array metadata (Excel sees
  a real spill, not a legacy array formula), AutoFilter criteria (value lists and
  conditions), the x14 data bar extension (axis and red negative bars) and multi-series
  **DrawingML charts** (column, line and pie, which become regular editable Excel charts
  linked to the cells). `LET`/`LAMBDA` are written in file form
  (`_xlfn.LAMBDA(_xlpm.x,…)`) and icon sets as standard `iconSet` rules.
  Exported files were verified by opening them in Microsoft Excel and importing them back
  after Excel re-saved them.
- **CSV export** of the current sheet writes displayed values, with a BOM and a
  locale-aware delimiter.

### Languages

The UI, dialogs, hints, function descriptions, logical values, date month names,
currency and number separators are available in **Russian, Ukrainian and English**. Pick
a language in the header or on the home page; the choice is remembered, and the browser
language is used by default.

### Storage and performance

- Documents are stored in **IndexedDB**, so there is no 5 MB localStorage limit. Documents
  from older versions are migrated automatically.
- **Virtual scrolling** of rows and columns keeps only visible cells in the DOM. A
  30,000-row file opens in about 1.5 s. The import limit is 50,000 rows × 500 columns.
- ExcelJS, SheetJS and JSZip are loaded lazily, only when a file is opened or saved.

![Home page](docs/dashboard.png)

## Getting started

You need [pnpm](https://pnpm.io/); its version is pinned in `packageManager`.

```bash
pnpm install
pnpm dev          # http://localhost:3000
pnpm build
pnpm typecheck
pnpm test
```

On the home page, **Demo workbook** creates a sample that shows the features.

## Tests

The project has 189 Vitest tests. They cover the formula engine (functions, arrays,
spilling, lifting scalar functions over arrays, `LET`/`LAMBDA` and helper functions, `A1#`, `@`, names, cross-sheet references, dates, cycles, performance),
reference rewriting on insert/delete and sheet rename, number formats, conditional
formatting (icon sets, negative data bars), data validation, AutoFilter (conditions,
wildcards, And/Or), multi-series charts, `.xlsx` round trips with every Excel feature and
charts, a fixture saved by real Excel, CSV, theme colors, sheet operations, AutoFill and
sorting, undo/redo, charts, and translation completeness.

## Limitations

- Three chart types: column, line and pie. Negative values are drawn as zero and there is
  no secondary axis; scatter, area and doughnut charts from files open as the closest type.
- Conditional formatting rules can be added and cleared, but there is no Manage Rules
  dialog for editing or reordering existing rules.
- AutoFilter has no filtering by color, no Top 10 and no grouping of dates by year and
  month.
- No PivotTables, sparklines or threaded comments (notes are supported).
