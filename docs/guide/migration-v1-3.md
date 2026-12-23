Migrating to 1.3
================

SheetKit 1.3 fixes cases where opening, editing, and saving a file lost content
or where a calculation gave a different result than Excel. Several of those
fixes change results, defaults, or errors that existing code can observe. This
guide lists the changes from 1.2.0, who they affect, and what to update in the
Rust crates, `@sheetkit/node`, `@sheetkit/browser`, and the CLI.

If you are upgrading from 1.0.x, read [Migrating to 1.1](./migration-v1-1.md)
first.


What to check first
-------------------

 -  **Sheet protection flags now allow.** A permission set to `true` allows the
    action. Before, it was written the other way round. Review every
    `protect_sheet` / `protectSheet` call and protect existing files again; see
    [Sheet protection](#sheet-protection).
 -  **Formula failures are values.** `evaluate_formula` / `evaluateFormula`
    returns `#NAME?`, `#VALUE!`, and similar results instead of failing; see
    [Formula errors are values](#formula-errors-are-values).
 -  **`calculate_all` / `calculateAll` keeps results it cannot recompute.**
    Formulas with unsupported syntax or functions keep the value stored in the
    file; see
    [Cached results that SheetKit cannot recalculate](#cached-results-that-sheetkit-cannot-recalculate).
 -  **Colors and option strings are checked.** Text that is not a hex color is
    rejected everywhere, and unknown option strings throw in Node.js; see
    [Colors](#colors) and [Unknown option strings](#unknown-option-strings).
 -  **Formatted text changes.** Number formats now fill their placeholders the
    way Excel documents them, so snapshots of formatted text can differ; see
    [Number format output](#number-format-output).
 -  **Renaming and deleting a sheet updates references** across the workbook;
    see [Renaming and deleting sheets](#renaming-and-deleting-sheets).
 -  **`sheet_names` / `sheetNames` can list sheets without cells.** Workbooks
    with chart, dialog, or macro sheets now open, and reading cells of such a
    sheet is an error; see
    [Chart, dialog, and macro sheets](#chart-dialog-and-macro-sheets).
 -  **`toJSON` keys changed** for blank and repeated headers; see
    [`toJSON` keys](#tojson-keys).
 -  **Rust struct literals.** Many `sheetkit-xml` structs have new fields, and
    unused helpers are gone; see [Rust API](#rust-api).


Sheet protection
----------------

The attributes of `sheetProtection` in the file mean “locked”. SheetKit 1.2
wrote `true` for a permission that was set to `true`, so the flag never allowed
anything, and `select_locked_cells: true` blocked selection. In 1.3 a
permission set to `true` allows the action, as the documentation always said.

`select_locked_cells` and `select_unlocked_cells` (`selectLockedCells` and
`selectUnlockedCells`) now default to `true`, which is Excel's default. All
other permissions still default to `false`. The defaults apply to
`SheetProtectionConfig::default()` and to fields left out in Node.js.

**Impact:** Every sheet protected with permissions. Code that worked around the
old behavior by inverting flags now gets the opposite result. Files saved by
earlier releases keep their attributes.

**Action:** Set the flags you want to allow to `true` and remove any inversion.
Set the two selection flags to `false` only to forbid selecting cells. To
repair an existing file, call `protect_sheet` / `protectSheet` on it again.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Users can sort, filter, and select cells. Everything else is locked.
wb.protectSheet('Sheet1', { sort: true, autoFilter: true });

// Users cannot select cells at all.
wb.protectSheet('Sheet1', { selectLockedCells: false, selectUnlockedCells: false });
~~~~


Formulas
--------

### Formula errors are values

A failure that Excel shows in a cell is now the result of the evaluation. In
Rust, `evaluate_formula` returns `Ok(CellValue::Error(code))`. In Node.js,
`evaluateFormula` returns the code as a string, the same form in which
`getCellValue` returns an error cell.

| Failure                                        | 1.2                 | 1.3                    |
| ---------------------------------------------- | ------------------- | ---------------------- |
| Unknown function, defined name                 | Error               | `#NAME?`               |
| Wrong number of arguments                      | Error               | `#VALUE!`              |
| Text that is not a number, such as `SUM("x")`  | Error               | `#VALUE!`              |
| Aggregate over an error cell                   | Error               | The error of that cell |
| Reference to a missing sheet                   | Read as blank cells | `#REF!`                |
| Result that is not finite, such as `EXP(1000)` | `inf` in the file   | `#NUM!`                |

Resource limits, circular references, and syntax errors such as `1+` still
return `Err` or throw. `IFERROR` and `IFNA` no longer hide them: under
untrusted limits, `IFERROR(SUM(A1:XFD1048576),0)` now fails instead of
returning `0`.

**Impact:** Code that detects formula errors by catching exceptions or matching
`Error::UnknownFunction`, `Error::WrongArgCount`, or `Error::FormulaError`.

**Action:** Check the returned value.

~~~~ rust
use sheetkit::{CellValue, Workbook};

let wb = Workbook::new();
match wb.evaluate_formula("Sheet1", "1/0")? {
    CellValue::Error(code) => println!("formula error {code}"),
    value => println!("result {value}"),
}
~~~~

In Node.js, wrap the formula when its result can be ordinary text that looks
like an error code: `ISERROR(...)` evaluates to a boolean.

### Cached results that SheetKit cannot recalculate

In 1.2, `calculate_all` / `calculateAll` replaced the stored result of a formula
it did not understand with `#NAME?`, `#VALUE!`, or `0`. It now keeps the stored
result, and other formulas read it. This applies to:

 -  unknown functions, defined names, structured references, and array
    constants;
 -  references to another workbook, to several sheets, or outside the grid;
 -  data tables, and array formulas unless they fill one cell and pass their
    ranges directly to functions that read ranges;
 -  ordinary formulas that Excel calculates as arrays, such as
    `LOOKUP(2,1/(A1:A9="x"),B1:B9)`.

A formula of this kind without a stored result still gets the error it
evaluates to, or `#VALUE!` when it does not parse.

**Impact:** A kept result does not follow changed inputs, and SheetKit does not
report which cells were kept.

**Action:** If your code changes the inputs of such formulas, let Excel
recalculate the workbook before anyone relies on the results. The full list is
in
[Known Limitations](./known-limitations.md#some-formulas-keep-the-result-stored-in-the-file).

### Shared formulas

Excel stores a formula that was filled down once and lets the other cells share
it. Those cells are now recalculated and can be read by other formulas. In 1.2
they kept stale values, and a formula that read one failed with “empty
formula”. Replacing or clearing the cell that holds the shared text, or
inserting and removing rows or columns, turns the other cells into ordinary
formulas first. Before, they lost their formula or pointed at wrong cells. The
file grows by the formula text.

Whole rows and columns move with the formula now, in shared formulas and in
`fill_formula` / `fillFormula`: `SUM(3:3)` filled one row down is `SUM(4:4)`.
So do references over several sheets, such as `Jan:Dec!A1`. In 1.2 they stayed
as in the first cell. `fill_formula` returns `InvalidRowNumber` when such a
reference would leave the grid.

### References and names

 -  Sheet names in formulas match in any letter case. `Data.2024!A1` needs no
    quotes.
 -  Text that names no cell of the grid is a name, not a reference: `Rate1`,
    `A1048577`, and `Tax_Rate` evaluate to `#NAME?`. In 1.2 they gave `#REF!`
    or a syntax error.
 -  `A1:Other!B2` and `Jan:Feb!A1` are not calculated. In 1.2, a range whose
    two ends name different sheets read only the first sheet.
 -  `ROW`, `ROWS`, `COLUMN`, and `COLUMNS` use only the position of a
    reference, so `=ROWS(A$1:A5)` in `A5` is 5. In 1.2, `calculate_all` /
    `calculateAll` reported a circular reference and calculated nothing. The
    reference can come from `INDEX`: `ROW(INDEX(A1:A2,2))` is 2, where 1.2 gave
    `#VALUE!`.
 -  A range that `INDEX` selects for another function no longer depends on the
    rest of its table: `SUM(INDEX(D1:D9,1))` in `D4` is calculated. In 1.2,
    `calculate_all` / `calculateAll` reported a circular reference.
 -  Function prefixes `_xlfn.` and `_xlws.` are ignored.
 -  `evaluate_formula` evaluates every referenced formula once, and a chain of
    formula cells can have any length, also on WebAssembly.

### Function results

| Function                                            | 1.2                                                                                                | 1.3                                                                                                                                                         |
| --------------------------------------------------- | -------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `ROUND`, `ROUNDUP`, `ROUNDDOWN`                     | Rounded the binary value: `ROUND(1.005,2)` is 1                                                    | Rounds the value at 15 digits: 1.01                                                                                                                         |
| `FLOOR`, `CEILING`, `LOG`                           | `FLOOR(0.3,0.1)` is 0.2; `FLOOR(0,0)` is `#DIV/0!`; `LOG(2,1)` is `#NUM!`                          | 0.3; 0; `LOG(1000)` is exactly 3; `LOG(2,1)` is `#DIV/0!`                                                                                                   |
| `INT`, `MOD`                                        | `INT(4.1*100)` is 409; `MOD(1,0.1)` is 0                                                           | 410; 0.09999999999999995; `MOD` is `#NUM!` from a quotient of about 1.126E+12                                                                               |
| `FACT`                                              | Panic or limit error for huge arguments                                                            | `#NUM!` from 171                                                                                                                                            |
| `ERF`, `ERFC`                                       | Accurate to about 1E-7                                                                             | Accurate to about 1E-15                                                                                                                                     |
| `INDEX`                                             | `#REF!` for a row vector, a 0 index, or a negative index                                           | Counts along the row; 0 selects the whole row or column; a negative index is `#VALUE!`                                                                      |
| Exact `MATCH`, `VLOOKUP`, `HLOOKUP`                 | `*`, `?`, and `~` were literal                                                                     | Wildcards in text lookups; escape them with `~`                                                                                                             |
| `SUMIF`, `AVERAGEIF`                                | Used the sum range as given                                                                        | The sum range takes the shape of the first range                                                                                                            |
| `SUMIF(S)`, `AVERAGEIF(S)`                          | Skipped error cells                                                                                | Return the first error among the matching cells                                                                                                             |
| `COUNTIF` and other criteria                        | `"*"` counted numbers, logical values, and errors; `"<b"` and `"<0"` compared cells of other types | `"*"` counts only text; `<`, `<=`, `>`, and `>=` match only cells of the operand's type; `">=2/1/2024"` compares dates                                      |
| `AND`, `OR`, `XOR`                                  | Text gave `#VALUE!`; `OR(TRUE,1/0)` is `TRUE`                                                      | Text and blank cells are ignored, so `OR(TRUE,"x")` is `TRUE`; `#VALUE!` without any logical value; errors are always returned                              |
| `TRIM`                                              | Also removed tabs, line breaks, and no-break spaces                                                | Removes only the space character                                                                                                                            |
| `TEXT`                                              | `#VALUE!` for text; `TEXT(TRUE,"0")` is `1`; `TEXT(-1,"h:mm")` is `0:00`; `TEXT(0.5,"")` is `0.5`  | Formats text and logical values with the text section of the code; `#VALUE!` for a date outside the date system; an empty code gives empty text for numbers |
| `WEEKDAY`, `WEEKNUM`                                | `#NUM!` for types 11 to 17                                                                         | Supported, and type 21 for `WEEKNUM`                                                                                                                        |
| Date parts of a time without a date                 | `HOUR(0.5)` and `YEAR(0)` are `#VALUE!`                                                            | 12 and 1900                                                                                                                                                 |
| Date parts at midnight                              | `HOUR(45000.9999999)` is `#VALUE!`; `DAY` gives 15                                                 | 0; 16, the day that the rounded time belongs to                                                                                                             |
| Dates before March 1900                             | `DAY(60)` is 28; `WEEKDAY(1)` is 2; `DATE(1900,2,29)` is 61                                        | 29; 1; 60                                                                                                                                                   |
| Numbers outside the date system, such as `YEAR(-1)` | `#VALUE!`                                                                                          | `#NUM!`                                                                                                                                                     |
| `ADDRESS`                                           | Sheet name without quotes                                                                          | Quoted when the name needs it; `#VALUE!` outside the grid                                                                                                   |
| `0^0`, `POWER(0,0)`                                 | 1                                                                                                  | `#NUM!`                                                                                                                                                     |
| Results of -0, such as `ROUND(-0.4,0)`              | -0                                                                                                 | 0                                                                                                                                                           |
| Error arguments, such as `YEAR(1/0)`                | Often `#VALUE!`                                                                                    | The error itself, `#DIV/0!`                                                                                                                                 |

Comparison operators and criteria compare numbers at 15 significant digits
(`0.1+0.2=0.3` is `TRUE`). Lookups, `MODE`, and `RANK` compare the exact value.
Text is compared without regard to letter case in any script.
A number joined to text uses at most 15 digits, so `(1/3)&""` is
`0.333333333333333` and `1E20&""` is `1E+20`.

**Action:** Recalculate with `calculate_all` / `calculateAll` and compare the
results your application depends on. Escape `*` and `?` in lookup values that
are meant literally.


Cells, dates, and number formats
--------------------------------

### Number format output

`format_number` / `formatNumber`, `get_cell_formatted_value` /
`getCellFormattedValue`, and `TEXT` share a new formatter that follows the
placeholder rules of the file format standard.

| Value and code                          | 1.2              | 1.3                                     |
| --------------------------------------- | ---------------- | --------------------------------------- |
| 1234, `00000`                           | `1234`           | `01234`                                 |
| 5551234567, `(000) 000-0000`            | `(5551234567) -` | `(555) 123-4567`                        |
| 0, `#,###`                              | `0`              | Empty text                              |
| 1, `0.##`                               | `1`              | `1.`                                    |
| 0.5, `.00`                              | `0.50`           | `.50`                                   |
| 0.333, `# ??/??`                        | `1/3`            | `1/3` with two spaces before, one after |
| 1234.5, `[$$-409]#,##0.00`              | `1,234.50`       | `$1,234.50`                             |
| -5, `$0.00`                             | `$-5.00`         | `-$5.00`                                |
| 0.285, `0%`                             | `28%`            | `29%`                                   |
| 123456789012, `General`                 | `123456789012`   | `1.23457E+11`                           |
| 0.00001, `General`                      | `1.000000E-5`    | `0.00001`                               |
| -0.001, `0.00`                          | `-0.00`          | `0.00`                                  |
| 2, `0 0/8`                              | `2 /8`           | `2 0/8`                                 |
| 0, `yyyy-mm-dd`                         | `1900-01-01`     | `1900-01-00`                            |
| 60, `yyyy-mm-dd`                        | `1900-02-28`     | `1900-02-29`                            |
| `TRUE`, `0;0;0;"yes"`                   | `TRUE`           | `yes`                                   |
| 16:30 as a time, `h"h"mm`               | `16h01`          | `16h30`                                 |
| 1.5 hours, `[hh]:mm`                    | `1:30`           | `01:30`                                 |
| Any January date, `mmmmm`               | `01`             | `J`                                     |
| Text `abc`, `0.00;;;`                   | `abc`            | Empty text                              |
| Text `abc`, `"x: "@`                    | `abc`            | `x: abc`                                |
| Text `abc`, accounting formats 41 to 44 | `abc`            | `abc` with a space on each side         |

**Action:** Update snapshots of formatted text. Trim the result where fraction
or `?` padding is unwanted.

### Date detection

Only the first two sections of a format code decide whether a number is a date,
and color, currency, and padding parts are ignored. Amounts with codes such as
`[Red]0.00`, `#,##0.00;[Red]-#,##0.00`, and `[$USD] #,##0` now read as
numbers. In 1.2 they read as dates.

### Writing dates keeps the cell format

`set_cell_value` / `setCellValue` with a date leaves a cell that already has a
date or time format as it is. Any other cell keeps its font, fill, border, and
alignment and gets number format 14. In 1.2 every date write replaced the
format. Batch writes (`set_cell_values`, `set_row_values`, `set_sheet_data`,
`set_sheet_data_buffer`, and their Node.js forms) still do not change styles,
so a date written to an unformatted cell reads back as a number.

**Action:** Remove code that applies the date style again after each write.

### Workbooks with the 1904 date system

A workbook can count days from 1904-01-01 instead of 1900. SheetKit 1.2 ignored
that setting, so its dates were 1,462 days off in both directions. The API now
uses 1900 serials for dates in every workbook and converts when it reads and
writes cells, streams, and row buffers. Formulas see the stored serials, as in
Excel, so `A1+0` is the 1904 number.

`Workbook::date_system()` / `wb.dateSystem` tells which system a workbook uses.

**Impact:** Only workbooks that use the 1904 system.

**Action:** Remove any correction by 1,462 days from your code. In Rust, code
that calls the row buffer functions or builds a `SheetStreamReader` or
`Evaluator` itself must pass the date system; see [New APIs](#new-apis).

### Cell text

 -  The limit of 32,767 characters counts UTF-16 code units, as JavaScript's
    `string.length` does. SheetKit 1.2 counted UTF-8 bytes and rejected
    non-ASCII text far below the limit. `StreamWriter` now checks the limit too.
 -  Leading and trailing spaces in a cached formula text are kept.
 -  A leading U+FEFF character is kept by every Node.js reader.
 -  Rows and cells without an `r` attribute are read by position. In 1.2 such a
    sheet failed to open.

### `sheet_rows` and changes

A workbook opened with `OpenOptions::sheet_rows` / `sheetRows` lost the rows
past the limit when a sheet was changed and saved. The first operation that can
change a sheet now loads all of its rows, and later reads of that sheet return
every row. Renaming or deleting a sheet does the same with each sheet that
refers to it. Inserting, removing, and duplicating rows or columns is still
refused in such a workbook.


Styles and colors
-----------------

### Colors

Fonts, fills, borders, gradient stops, conditional formats, shapes, and rich
text runs accept `RRGGBB` or `AARRGGBB` hex digits, with or without `#`, in any
letter case. The value is stored as eight upper-case digits, so a getter
returns `FF638EC6` for `#638EC6`. In Node.js, `theme:N` and `indexed:N` still
work for styles. Any other text, such as `red`, `#FFF`, or an empty string, is
`InvalidArgument` and changes nothing. In 1.2, the Rust crate wrote such text to
the file as given, and Node.js created the style without that color.

An alpha value in a shape color becomes the transparency of the fill or line. A
color scale without its colors and a data bar without a color are errors.

Files that contain an invalid color still open, and the value stays as it is
while you do not change it. Passing it back to a setter is an error. This
includes a rich text run that you read, edit, and write again: replace or clear
its `color` first. Rich text colors that 1.2 wrote with a leading `#` are
accepted.

**Action:** Convert color names and three-digit forms to six digits. Compare
colors in the stored form.

### Style IDs

`add_style` / `addStyle` no longer reuses a font or border that differs in a
property that `Style` cannot express, such as superscript or a theme font. The
number of fonts in a file can grow, and IDs can differ from 1.2.

`add_style` also rejects a built-in number format ID that does not exist, a text
rotation outside 0 to 180 and 255, and an indent above 250. A diagonal border
is now drawn.

### Conditional formats

A solid fill writes its color as background and foreground, because differential
formats show the background color. A rule set with only `fg_color` therefore
reads back with `bg_color` as well. Rules with equal formats share one entry,
and gradient fills are written and read in Rust.


Sheets
------

### Renaming and deleting sheets

`set_sheet_name` / `setSheetName` updates every reference to the sheet:
formulas, defined names, validations, conditional formats, links, sparklines,
tables, charts (extended charts such as treemaps included), form controls,
pivot sources, and pivot charts. `delete_sheet` / `deleteSheet` turns them into
`#REF!`, except in pivot sources, which keep the old name. In 1.2 the
references kept the old name, and the next calculation read blank cells.

Text in string literals, as in `INDIRECT("Data!A1")`, stays. Cached results stay
until the next calculation. Deleting the last visible sheet is an error, and so
is a rename or delete while rows written by a `StreamWriter` name the sheet.
A sheet with a timeline can no longer be deleted; remove the timeline in Excel.
Both operations read every sheet of a lazily opened workbook once and report a
damaged one.

Deleting or hiding the active sheet activates the next visible sheet, or the
nearest visible one before it. In 1.2 a hidden sheet could become or stay
active. The parts that only the deleted sheet used, such as pictures in its
header, are removed from the file.

**Action:** Remove code that rewrites formulas after a rename.

### Copying and activating sheets

`copy_sheet` / `copySheet` copies names that belong to the sheet, such as its
print area, and no longer fails for sheets with printer settings, form
controls, extended charts, SmartArt, or notes written by Excel. Copied charts
keep their styles and embedded workbooks, and copied form controls keep all
their settings. A drawing, chart, or note that uses a part missing from the file
makes the copy fail with `InvalidArgument`. `set_active_sheet` /
`setActiveSheet` also moves the tab selection. In 1.2 the old tab stayed
selected, so the file marked two tabs.

### Chart, dialog, and macro sheets

Workbooks with these sheets failed to open in 1.2. They now open, their sheets
appear in `sheet_names` / `sheetNames`, and a save copies their content
unchanged. They can be renamed, hidden, and activated. Reading or editing their
content, and deleting or copying them, returns `InvalidArgument`:

~~~~ text
invalid argument: sheet 'Chart1' is a chart sheet and cannot be read or edited
~~~~

**Action:** In code that loops over all sheet names, handle this error for
files from outside.


Row and column edits
--------------------

Inserting, removing, and duplicating rows or columns now moves every place that
names cells on any sheet. New in 1.3 are form controls and their linked cells,
drawings and sparklines of opened files, protected ranges, scenarios, sort
states, custom views, and extension rules. Pivot tables are still not updated.

 -  A range that ends on the last row or column stays there: `SUM(A2:A1048576)`
    becomes `SUM(A3:A1048576)`. In 1.2 the insertion failed.
 -  Text in quoted sheet names, table names, and defined names no longer
    changes when it reads like a cell. After inserting a row above,
    `'Sales Q1'!Rate*A5` is `'Sales Q1'!Rate*A6`. In 1.2 it became
    `'Sales Q2'!Rate*A6`.
 -  A reference to a single cell that leaves the grid becomes `#REF!`. As
    before, the edit fails and changes nothing when a cell or note would leave
    the grid, or when a table, merge, filter, rule, or print area would lose a
    part there.
    [What row and column edits update](../api-reference/row-column.md#what-row-and-column-edits-update)
    lists the exceptions for ranges that already end at the edge.
 -  A first visible cell that the file stores for a view (`topLeftCell`) moves
    with its row or column. In 1.2 it stayed at the same address. A view
    without a stored cell starts at `A1` before and after the edit.
 -  The location in a link to another file, as in `other.xlsx#Sheet1!A5`,
    stays. In 1.2 it moved with the edited sheet.
 -  An entry whose cells are all removed goes away, including sparklines.
 -  Notes keep the size and look of their boxes. Drawings follow the “move and
    size with cells” setting stored in the file.
 -  Edits work in workbooks whose charts have style and color parts, which
    Excel writes for most charts.

Use the new `remove_rows` / `removeRows` and `remove_cols` / `removeCols` for a
band. One call gives the same result as repeated single removals and is much
faster.


Comments and persons
--------------------

 -  Adding or removing a note leaves the other notes and their boxes unchanged.
    `a1`, `$A$1`, and `A1` name the same cell, and text that is not a cell is
    `InvalidCellReference`.
 -  A cell holds one thread. A second root comment on a cell and a reply on
    another cell than its parent return `InvalidArgument`. A reply to a reply
    is attached to the root, and deleting a comment deletes all replies.
 -  The person list is saved whenever it names someone. Names and IDs of
    persons **stay in the file after their comments are deleted**, and there is
    no API that removes them.
 -  `addPerson` throws in Node.js when the stored person list cannot be read. In
    Rust, `try_add_person` returns that error; `add_person` ignores it.


Data features and page setup
----------------------------

 -  **Tables.** `add_table` rejects empty column names, names that repeat
    without regard to letter case, and a range that overlaps another table.
    `delete_table` fails while a slicer uses the table; delete the slicer first.
 -  **Sparklines.** `style` now sets the colors of the preset, and
    `get_sparklines` reports a preset when all its colors match, so groups with
    Excel's default colors read as style 0. Adding or removing a sparkline
    keeps the colors and axes of the others. `location` must be one cell, and
    `data_range` a range. Quote sheet names as in a formula: `'My Data'!A1:A9`.
 -  **Data validation.** Whole columns and rows are accepted and read back as
    `A1:A1048576` or `A2:XFD5`. Text that is not a range is
    `InvalidReference`. A rule in a file without an operator reads as
    `between`.
 -  **Page setup.** Setting `fit_to_width` or `fit_to_height` turns on fit to
    page, so the counts take effect and `scale` is ignored in print. A count of
    0 means as many pages as needed. Setting `scale` without a count turns fit
    to page off again. `scale` outside 10 to 400 is an error.
 -  **Pivot tables.** `delete_pivot_table` / `deletePivotTable` returns
    `InvalidArgument` while a slicer or timeline filters only that pivot table.
    Delete the slicer first; a timeline can only be removed in Excel. Charts of
    the deleted pivot table become ordinary charts.
 -  **Form controls.** Adding or deleting a control keeps the others with their
    settings, including kinds that SheetKit cannot create. In 1.2 they could
    lose settings such as their macro or be deleted. `get_form_controls` also
    finds controls that other programs wrote, so indexes can differ from 1.2.
 -  **Conditional formats.** A rule with a negative priority no longer stops the
    sheet from opening. It reads as priority 0 and keeps its number in the file.
 -  **Streamed sheets.** Setting a conditional format or a hyperlink on a sheet
    from a `StreamWriter` returns `StreamedSheetMutation`. In 1.2 it dropped the
    streamed rows.
 -  **Document properties.** `set_doc_props` and `set_app_props` keep
    properties that have no field, such as `lastPrinted` and `HyperlinkBase`.
    As before, a field that you leave out is removed.
 -  **Custom properties.** Setting one property keeps the others, including
    types that SheetKit does not model. A linked property loses its link when
    you set its value. NaN and infinities are rejected: Node.js throws, and in
    Rust `try_set_custom_property` returns the error while
    `set_custom_property` changes nothing.
 -  **SVG.** Theme color tints are applied.


Charts
------

`add_chart` / `addChart` now writes what Excel needs to show the chart type that
you ask for. Every type was compared in Excel 16.118 for Mac. Charts in opened
files are not changed.

| Chart types                                                                              | 1.2, as shown by Excel                           | 1.3                                       |
| ---------------------------------------------------------------------------------------- | ------------------------------------------------ | ----------------------------------------- |
| `scatter`, `scatterSmooth`, `scatterLine`, `bubble`, `bubble3D`                          | Horizontal axis with categories                  | Horizontal axis with numbers              |
| `scatter`                                                                                | Markers joined by smooth lines                   | Markers without lines                     |
| `scatterLine`                                                                            | Smooth lines with markers                        | Straight lines without markers            |
| `line`, `lineStacked`, `linePercentStacked`, `line3D`, and the lines of `colLine` charts | Smooth lines                                     | Straight lines                            |
| `line3D`                                                                                 | No series axis                                   | Series axis                               |
| `contour`, `wireframeContour`                                                            | Surface in 3D                                    | Surface seen from above                   |
| `radar`                                                                                  | With markers, like `radarMarker`                 | Without markers                           |
| `stockHLC`, `stockOHLC`, `stockVHLC`, `stockVOHLC`                                       | Lines from day to day, none between high and low | Lines between high and low, and no others |
| `colStacked`, `barStacked`, and their 100% forms                                         | Series side by side                              | Series on top of each other               |
| A column, bar, line, radar, scatter, or bubble chart with one series                     | Each point in its own color                      | One color                                 |
| All types                                                                                | Title and legend over the plot area              | Title and legend in their own space       |

In Node.js, the aliases `surfaceTop` and `surfaceTopWireframe` now give the
contour types, which are the top view of a surface. In 1.2 they gave a surface
in 3D.

**Action:** Remove code that corrects these charts after saving. Use
`scatterSmooth` if you want smooth lines, and `surface3D` or
`surfaceWireframe3D` instead of the two aliases if you want the surface in 3D.
Charts that 1.2 saved stay as they are; delete and add them again to correct
them.


Opening and saving
------------------

Content that SheetKit does not model is kept when a sheet, stylesheet, drawing,
or workbook part is edited, and an unchanged part is written with its original
bytes. [Round-trip fidelity](./security-and-interop.md#round-trip-fidelity)
describes what is kept.

 -  `xl/calcChain.xml` is dropped once a sheet changes. The part is optional.
 -  Part order in the ZIP file changed, and two saves of the same content give
    the same bytes.
 -  `max_parsed_element_bytes` / `maxParsedElementBytes` also counts the XML
    that is kept without a model. A file close to a limit that you set can now
    be refused. The default of 1 GiB is unchanged.
 -  A missing required part is named in the error, for example
    `missing part 'xl/styles.xml' referenced by 'xl/workbook.xml'`. A package
    without any styles part opens.
 -  Notes, persons, charts, and custom or core properties are found through
    their relationships, also under part names that other programs choose. In
    1.2 some of them read as absent and an edit could drop them.
 -  A legacy `.xls` file and a damaged compound file return a `Zip` error
    (“not an OOXML package”) instead of `FileEncrypted`.
 -  Without the `encryption` feature, an encrypted file returns
    `UnsupportedEncryption`.
 -  Standard Encryption files with nonzero reserved header fields, and version
    2.2 files, open.

**Action:** If you offer a password prompt on `FileEncrypted`, show a different
message for the `Zip` error. Update tests that compare whole archives.


VBA modules
-----------

Module types come from the project's own list instead of English module names.
The workbook module of a localized file, such as `DieseArbeitsmappe`, is now
`ThisWorkbook`, renamed sheet modules are `Document`, and user forms are `Form`
(`"form"`). In 1.2 the type `Form` was never returned.


Stream writer
-------------

 -  Several settings for one column are combined into one entry. In 1.2, readers
    saw only the width. Where width ranges overlap, the last call wins.
 -  `set_col_width_range(9, 7, w)` returns `InvalidArgument`.
 -  A writer from a trusted workbook has no total limit on formula text.
 -  A streamed sheet with frozen panes is no longer marked as selected.


Node.js and browser
-------------------

### Unknown option strings

Page orientation, paper size, validation operator, error style, view mode, and
sparkline type throw when the string is unknown, and the message lists the
accepted values. In 1.2 the value was ignored or replaced by a default.

### `toJSON` keys

With the first row as header, a blank header cell gives its column letter as
key, and a repeated header gets the suffix `_2`, `_3`, and so on. In 1.2, a
repeated header overwrote the earlier column, and a blank one was dropped or
became an empty key, depending on the mode. Header arrays that you pass are used
as they are.

### Calls during an asynchronous save

In `@sheetkit/node`, while the promise of `save`, `writeBuffer`, or
`saveWithPassword` is pending, every method that changes the workbook throws
`workbook has an async save operation in progress`. `getComments` and
`getFormControls` throw it too. Other reads work.

`@sheetkit/browser` and `@sheetkit/wasm` finish the save before they return the
promise. No call throws this error there, and a change made while the promise is
pending is not in the saved file.

### Types

`JsStreamWriter` is now a TypeScript class with a private field, so an object
literal of the same shape is not assignable to it. `getFormat()` returns the
union type `WorkbookFormat` instead of `string`.

### Cell values and arrays

The methods of `Workbook` and of the stream writer that write cells read only
own properties of value objects and run no inherited getter. In 1.2, the stream
writer also used inherited properties, and the workbook methods read an
inherited `type` before they rejected the object.

These methods read arrays by index. In 1.2, `setCellValues`, `setRowValues`, and
`setSheetData` called the `map` method of the array, so an override could
replace the values, and an object with its own `map` method was accepted. Now
anything that is not an array throws a `TypeError`. Typed arrays and arrays
with a missing element still fail, with a different message.


CLI
---

 -  `sheetkit set` accepts negative numbers, and stores `NaN`, `inf`, and
    `1e999` as text. Other values that start with `-` still need `--`.
 -  `sheetkit convert` refuses to overwrite its input, keeps the permissions of
    an existing output file, gives a new file the permissions of your umask,
    and follows a symbolic link to a file with the same extension.
 -  A closed pipe, as in `sheetkit read big.xlsx | head`, is not an error.
 -  Wrong command-line usage exits with code 2. This is not new, but it was not
    documented.


Rust API
--------

### New fields in `sheetkit-xml` structs

Most public structs in the modules `worksheet`, `workbook`, `styles`,
`shared_strings`, `comments`, `threaded_comment`, `pivot_table`,
`pivot_cache`, and `slicer`, the chart, series, title, legend, and `NumRef`
structs in `chart`, `drawing::SrgbClr`, and
`CoreProperties`, `ExtendedProperties`, and `CustomProperty` in `doc_props`,
have new public fields. A literal that names every field no longer compiles.

**Action:** End such literals with `..Default::default()` where the type
implements `Default`, or set `source: Default::default()` where that is the
only new field. `SrgbClr` needs `alpha: None`.

Two types changed:

 -  `comments::CommentRunProperties` is now `shared_strings::RPr`, and the unit
    value `BoldFlag` is `BoldFlag { val: None }`.
 -  `worksheet::Row.spans` is gone. It was never read or written.

`sheetkit_core::formula::ast::Expr` has a new variant `Name` for defined names.
A `match` over all variants needs an arm for it.

### Deprecated items

These items still work and produce a compiler warning:

| Item                                                                                       | Use instead                             |
| ------------------------------------------------------------------------------------------ | --------------------------------------- |
| `image::build_drawing_with_image`, `image::add_image_to_drawing`                           | `Workbook::add_image`                   |
| `chart::build_drawing_with_chart`, `chart::build_drawing_with_chart_id`                    | `Workbook::add_chart`                   |
| `Evaluator::flatten_args_to_values`, `functions::collect_criteria_range_values`            | No replacement; SheetKit has no use     |
| `utils::constants::{MAX_CELL_STYLES, MAX_FONT_SIZE, DEFAULT_COL_WIDTH, STREAM_CHUNK_SIZE}` | No replacement; the values are not used |

`format_with_builtin`, `build_dependency_graph`,
`build_dependency_graph_from_parsed`, and `ResourceStage::Replace` produce no
warning but are planned for removal in 2.0. In Node.js,
`NativeSheetStreamReader.hasMore` is deprecated: read until `nextBatch` returns
`null`.

### Removed helpers

These public items of `sheetkit-core` and `sheetkit-xml` were not exported by
`sheetkit`, not used by the Node.js package, and not documented as API:

| Module                        | Removed items                                                                                                                                                   | Use instead                                   |
| ----------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------- |
| `sheetkit_core::sheet`        | `add_sheet`, `copy_sheet`                                                                                                                                       | `Workbook::new_sheet`, `Workbook::copy_sheet` |
| `sheetkit_core::sheet`        | `set_tab_color`, `get_tab_color`, `set_default_row_height`, `get_default_row_height`, `set_default_col_width`, `get_default_col_width`                          | The `sheetkit_xml::worksheet` fields          |
| `sheetkit_core::row`          | `resolve_sst_value`, `parse_cell_type_value`, `duplicate_row_to`                                                                                                | `try_parse_cell_type_value`, `duplicate_row`  |
| `sheetkit_core::style`        | `StyleBuilder`                                                                                                                                                  | The `Style` struct                            |
| `sheetkit_core::page_layout`  | `insert_column_page_break`, `remove_column_page_break`, `get_column_page_breaks`                                                                                | None                                          |
| `sheetkit_core::doc_props`    | `WorkbookSettings`, `CalcSettings`                                                                                                                              | None                                          |
| `sheetkit_core::pivot`        | `build_pivot_table_xml`, `build_pivot_cache_definition`                                                                                                         | `Workbook::add_pivot_table`                   |
| `sheetkit_core::formula`      | `topological_sort`, `Evaluator::eval_arg`, `functions::lookup_function`, `functions::matches_criteria`                                                          | None                                          |
| Other `sheetkit_core` modules | `crypt::EncryptionInfo`, `control::{count_vml_shapes, strip_form_control_shapes_from_vml}`, `sparkline::SparklineGroupConfig`, `vml::extract_vml_comment_cells` | None                                          |
| `sheetkit_xml`                | `doc_props::ExtendedProperties::with_defaults`, `relationships::rel_types::{EXTERNAL_LINK, CHARTSHEET}`                                                         | None                                          |


New APIs
--------

| Rust                                                                                           | Node.js                    | Purpose                                                                    |
| ---------------------------------------------------------------------------------------------- | -------------------------- | -------------------------------------------------------------------------- |
| `Workbook::remove_rows`, `Workbook::remove_cols`                                               | `removeRows`, `removeCols` | [Remove a band](../api-reference/row-column.md)                            |
| `Workbook::set_cell_hyperlinks`                                                                | `setCellHyperlinks`        | [Set many links in one call](../api-reference/data-features.md#hyperlinks) |
| `Workbook::date_system`, `DateSystem`                                                          | `dateSystem`               | [Date system of the workbook](../api-reference/workbook.md)                |
| `Workbook::try_set_custom_property`                                                            | `setCustomProperty`        | Reports a value that cannot be stored                                      |
| `Workbook::try_add_person`                                                                     | `addPerson`                | Reports an unreadable person list                                          |
| Already available: `format`, `set_format`                                                      | `format` (read and write)  | [Workbook format](../api-reference/workbook.md)                            |
| `sheetkit_core::save::write_file_atomic`                                                       | Not available              | Writes any file the way path saves do                                      |
| `sheetkit_core::color::parse_argb`                                                             | Not available              | Checks and normalizes a hex color                                          |
| `with_date_system` on `TraversalOptions` and `Evaluator`; `date_system` on `SheetStreamReader` | Applied by the binding     | Date system for low-level reads                                            |


Verification in Excel
---------------------

The formula functions, number formats, and charts that 1.3 changed were compared
with Excel 16.118 for Mac. Excel Compatibility lists
[the differences that remain](./excel-compatibility.md#differences-found-with-excel-16-118)
and
[the behavior that was not compared](./excel-compatibility.md#assumptions-not-checked-in-excel).
Automated tests cover that behavior, but it follows only Excel's documentation
and the file format standard.
