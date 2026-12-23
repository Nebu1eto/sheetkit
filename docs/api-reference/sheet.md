Sheet management
================

Create, delete, rename, copy, list, and activate sheets in a workbook.

### `new_sheet(name)` / `newSheet(name)`

Create a new empty sheet and return its 0-based index. Returns an error if
`name` violates Excel sheet-name rules or already exists (matched
case-insensitively).

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::open("report.xlsx")?;
let index: usize = wb.new_sheet("Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx");
const index: number = wb.newSheet("Sales");
~~~~

### `delete_sheet(name)` / `deleteSheet(name)`

Delete a sheet by name. References to the sheet in formulas, defined names,
validations, conditional formats, links, sparklines, tables, charts, and form
controls become `#REF!`. A 3-D range that starts or ends with the sheet, such as
`Jan:Mar!A1`, shrinks to the remaining sheets. Defined names that belong to the
sheet are deleted with it, and so are the notes, pictures, charts, tables, and
other parts that only this sheet uses.

When the active sheet is deleted, the next visible sheet becomes active, or the
nearest visible one before it when none follows.

Returns an error and changes nothing if the sheet does not exist, is the last
sheet or the last visible one, is a [chart, dialog, or macro
sheet](#chart-dialog-and-macro-sheets), has a pivot table, a slicer, or a
timeline, or is named by rows written with a `StreamWriter`. Delete pivot
tables and slicers first. SheetKit cannot delete a timeline; remove it in Excel.

**Rust:**

~~~~ rust
wb.delete_sheet("Sheet2")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteSheet("Sheet2");
~~~~

### `set_sheet_name(old, new)` / `setSheetName(old, new)`

Rename an existing sheet and update everything that names it: formulas, defined
names, validations, conditional formats, links, sparklines, tables, charts
(extended charts such as treemaps included), form controls, the sources of
pivot tables, and the pivot table that a pivot chart names. Names are quoted
where the formula syntax needs it. Text in string literals and references to
other workbooks stay as they are.
[Known Limitations](../guide/known-limitations.md#a-renamed-sheet-keeps-its-old-name-in-a-few-places)
lists the places that keep the old name.

Returns an error and changes nothing if `old` does not exist, if `new` violates
sheet-name rules or already exists, or if rows written with a `StreamWriter`
name the sheet (`StreamedSheetMutation`).

Renaming and deleting read every sheet of a lazily opened workbook once. Cached
formula results stay until the next `calculate_all` / `calculateAll`.

**Rust:**

~~~~ rust
wb.set_sheet_name("Sheet1", "Summary")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setSheetName("Sheet1", "Summary");
~~~~

### `copy_sheet(src, dst)` / `copySheet(src, dst)`

Copy `src` into a new sheet named `dst` and return the new sheet's 0-based
index. The copy includes notes, threads, tables, charts with their styles and
embedded workbooks, images, form controls with all their settings, and names
that belong to the sheet, such as its print area, with references to the source
changed to the copy. Formulas that name the source sheet explicitly still refer
to it, and so do copied charts and linked cells of form controls that name it.

Returns an error if `src` does not exist, if `dst` violates sheet-name rules or
already exists, or if `src` has content that cannot be copied: a pivot table, a
slicer, an embedded object, an ActiveX control, a form control with its own
picture, a background picture, or an image in its header or footer. A chart,
drawing, or note that uses a part missing from the file is also an error.

**Rust:**

~~~~ rust
let index: usize = wb.copy_sheet("Sheet1", "Sheet1_Copy")?;
~~~~

**TypeScript:**

~~~~ typescript
const index: number = wb.copySheet("Sheet1", "Sheet1_Copy");
~~~~

### `get_sheet_index(name)` / `getSheetIndex(name)`

Return the 0-based index of a sheet by name, or `None` / `null` if not found.

**Rust:**

~~~~ rust
let idx: Option<usize> = wb.get_sheet_index("Sales");
~~~~

**TypeScript:**

~~~~ typescript
const idx: number | null = wb.getSheetIndex("Sales");
~~~~

### `get_active_sheet()` / `getActiveSheet()`

Return the name of the currently active sheet.

**Rust:**

~~~~ rust
let name: &str = wb.get_active_sheet();
~~~~

**TypeScript:**

~~~~ typescript
const name: string = wb.getActiveSheet();
~~~~

### `set_active_sheet(name)` / `setActiveSheet(name)`

Set the active sheet by name and make its tab the only selected one. Returns an
error if the sheet does not exist. A hidden sheet is accepted and stays hidden.
In a file with several workbook windows, only the first window changes.

**Rust:**

~~~~ rust
wb.set_active_sheet("Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setActiveSheet("Sales");
~~~~

### Chart, dialog, and macro sheets

A workbook can contain sheets without cells: chart sheets, dialog sheets, and
Excel 4 macro sheets. `sheet_names` / `sheetNames` lists them. You can rename,
hide, and activate them, and a save copies their content unchanged. Every
operation on their content, and deleting or copying them, returns
`InvalidArgument` with
`sheet '<name>' is a chart sheet and cannot be read or edited` (or
`dialog sheet` or `macro sheet`).

### Sheet name rules

Every sheet name must satisfy these Excel constraints:

 -  Must be non-empty.
 -  Must be at most 31 characters.
 -  Must not contain `: \ / ? * [ ]` or XML control characters.
 -  Must not start or end with a single quote (`'`).
