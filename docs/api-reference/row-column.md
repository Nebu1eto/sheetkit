Row and column operations
=========================

Insert, remove, duplicate, style, and iterate over rows and columns in a
worksheet.


Row operations
--------------

All row numbers are 1-based.

### `insert_rows(sheet, start_row, count)` / `insertRows(sheet, startRow, count)`

Insert `count` empty rows starting at `start_row`, shifting existing rows at
and below that position downward. References to moved cells follow them on every
sheet; see
[What row and column edits update](#what-row-and-column-edits-update). Returns
an error without changing the workbook if a cell, a comment, or a part of a
table, merge, filter, rule, or print area would move past the last row.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::open("report.xlsx")?;
wb.insert_rows("Sheet1", 3, 2)?; // insert 2 rows starting at row 3
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx");
wb.insertRows("Sheet1", 3, 2);
~~~~

### `remove_row(sheet, row)` / `removeRow(sheet, row)`

Delete a single row and shift rows below it upward by one. This is
[`remove_rows`](#remove-rows-sheet-start-row-count-removerows-sheet-startrow-count)
with a count of 1.

**Rust:**

~~~~ rust
wb.remove_row("Sheet1", 5)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeRow("Sheet1", 5);
~~~~

### `remove_rows(sheet, start_row, count)` / `removeRows(sheet, startRow, count)`

Delete `count` rows starting at `start_row` and shift the rows below them
upward. Formula references to deleted rows become `#REF!`, and ranges that
included some of them shrink. Merges, data validations, conditional formats,
hyperlinks, sparklines, comments, and page breaks shrink the same way, and
those that lie only in the deleted rows are removed.

 -  The part of the band past the last row is ignored, and a count of `0`
    changes nothing. A `start_row` of `0` returns `InvalidRowNumber`.
 -  Deleting a table's header row, totals row, or all of its data rows returns
    an error without changing the workbook.
 -  One call gives the same result as repeated `remove_row` calls and is much
    faster.

**Rust:**

~~~~ rust
wb.remove_rows("Sheet1", 5, 10)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeRows("Sheet1", 5, 10);
~~~~

### `duplicate_row(sheet, row)` / `duplicateRow(sheet, row)`

Copy a row and insert the duplicate directly below the source row. Existing
rows below shift downward. Shared formulas on the sheet are written as ordinary
formulas. A copied cell of a data table keeps only its value.

**Rust:**

~~~~ rust
wb.duplicate_row("Sheet1", 2)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.duplicateRow("Sheet1", 2);
~~~~

### `set_row_height` / `get_row_height` (`setRowHeight` / `getRowHeight`)

Set or get the height of a row in points. Valid range is `0.0` to `409.0`.
Returns `None` in Rust or `null` in TypeScript when no explicit height is set.

**Rust:**

~~~~ rust
wb.set_row_height("Sheet1", 1, 30.0)?;
let height: Option<f64> = wb.get_row_height("Sheet1", 1)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setRowHeight("Sheet1", 1, 30.0);
const height: number | null = wb.getRowHeight("Sheet1", 1);
~~~~

### `set_row_visible` / `get_row_visible` (`setRowVisible` / `getRowVisible`)

Set or check the visibility of a row. Rows are visible (`true`) by default.

**Rust:**

~~~~ rust
wb.set_row_visible("Sheet1", 3, false)?; // hide row 3
let visible: bool = wb.get_row_visible("Sheet1", 3)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setRowVisible("Sheet1", 3, false);
const visible: boolean = wb.getRowVisible("Sheet1", 3);
~~~~

### `set_row_outline_level` / `get_row_outline_level` (`setRowOutlineLevel` / `getRowOutlineLevel`)

Set or get the outline (grouping) level of a row. Valid range is `0` to `7`.
Returns `0` if not set.

**Rust:**

~~~~ rust
wb.set_row_outline_level("Sheet1", 5, 1)?;
let level: u8 = wb.get_row_outline_level("Sheet1", 5)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setRowOutlineLevel("Sheet1", 5, 1);
const level: number = wb.getRowOutlineLevel("Sheet1", 5);
~~~~

### `set_row_style` / `get_row_style` (`setRowStyle` / `getRowStyle`)

Apply a style ID to an entire row, or retrieve the current row style ID (`0` if
not set).

**Rust:**

~~~~ rust
use sheetkit::{NumFmtStyle, Style};

let style_id = wb.add_style(&Style {
    num_fmt: Some(NumFmtStyle::Builtin(9)), // 0%
    ..Default::default()
})?;
wb.set_row_style("Sheet1", 1, style_id)?;
let current: u32 = wb.get_row_style("Sheet1", 1)?;
~~~~

**TypeScript:**

~~~~ typescript
const styleId = wb.addStyle({ numFmtId: 9 }); // 0%
wb.setRowStyle("Sheet1", 1, styleId);
const current: number = wb.getRowStyle("Sheet1", 1);
~~~~


Column operations
-----------------

Columns are identified by letter names (for example, `"A"`, `"B"`, `"AA"`).

### `set_col_width` / `get_col_width` (`setColWidth` / `getColWidth`)

Set or get the width of a column in character units. Valid range is `0.0` to
`255.0`. Returns `None` in Rust or `null` in TypeScript when no explicit width
is set.

**Rust:**

~~~~ rust
wb.set_col_width("Sheet1", "B", 20.0)?;
let width: Option<f64> = wb.get_col_width("Sheet1", "B")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setColWidth("Sheet1", "B", 20.0);
const width: number | null = wb.getColWidth("Sheet1", "B");
~~~~

### `set_col_visible` / `get_col_visible` (`setColVisible` / `getColVisible`)

Set or check the visibility of a column. Columns are visible (`true`) by
default.

**Rust:**

~~~~ rust
wb.set_col_visible("Sheet1", "C", false)?;
let visible: bool = wb.get_col_visible("Sheet1", "C")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setColVisible("Sheet1", "C", false);
const visible: boolean = wb.getColVisible("Sheet1", "C");
~~~~

### `insert_cols(sheet, col, count)` / `insertCols(sheet, col, count)`

Insert `count` empty columns starting at `col`, shifting existing columns at
and to the right of `col` rightward. References to moved cells follow them on
every sheet. Returns an error without changing the workbook if a cell, a
comment, or a part of a table, merge, filter, rule, or print area would move
past the last column.

**Rust:**

~~~~ rust
wb.insert_cols("Sheet1", "B", 3)?; // insert 3 columns starting at B
~~~~

**TypeScript:**

~~~~ typescript
wb.insertCols("Sheet1", "B", 3);
~~~~

### `remove_col(sheet, col)` / `removeCol(sheet, col)`

Delete a single column and shift columns to its right leftward by one. This is
`remove_cols` with a count of 1.

**Rust:**

~~~~ rust
wb.remove_col("Sheet1", "D")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeCol("Sheet1", "D");
~~~~

### `remove_cols(sheet, col, count)` / `removeCols(sheet, col, count)`

Delete `count` columns starting at `col` and shift the columns to their right
leftward. References change as with `remove_rows`. The part of the band past the
last column is ignored, and a count of `0` changes nothing. A deleted column of
a table is removed from the table; deleting all of its columns returns an error
without changing the workbook.

**Rust:**

~~~~ rust
wb.remove_cols("Sheet1", "C", 2)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeCols("Sheet1", "C", 2);
~~~~

### `set_col_outline_level` / `get_col_outline_level` (`setColOutlineLevel` / `getColOutlineLevel`)

Set or get the outline (grouping) level of a column. Valid range is `0` to `7`.
Returns `0` if not set.

**Rust:**

~~~~ rust
wb.set_col_outline_level("Sheet1", "B", 2)?;
let level: u8 = wb.get_col_outline_level("Sheet1", "B")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setColOutlineLevel("Sheet1", "B", 2);
const level: number = wb.getColOutlineLevel("Sheet1", "B");
~~~~

### `set_col_style` / `get_col_style` (`setColStyle` / `getColStyle`)

Apply a style ID to an entire column, or retrieve the current column style ID
(`0` if not set).

**Rust:**

~~~~ rust
wb.set_col_style("Sheet1", "A", style_id)?;
let current: u32 = wb.get_col_style("Sheet1", "A")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setColStyle("Sheet1", "A", styleId);
const current: number = wb.getColStyle("Sheet1", "A");
~~~~


What row and column edits update
--------------------------------

Inserting, removing, and duplicating rows or columns moves every place in the
workbook that names cells: formulas, defined names, merges, data validations,
conditional formats, hyperlinks, notes, threads, tables, filters, sort states,
charts, sparklines, drawings, form controls with their linked cells, page
breaks, protected ranges, scenarios, and views. The rules are:

 -  A range that ends on the last row or column keeps that end, so
    `SUM(A2:A1048576)` becomes `SUM(A3:A1048576)` after inserting a row above
    it.
 -  An insertion that would cut any other stored range fails: tables, merges,
    filters, data validations, conditional formats, protected ranges, links,
    print areas, and print titles. It also fails for four ranges that already
    end at the edge: a table whose last column is `XFD`, a filter with criteria
    on `XFD`, a table with its totals row on the last row, and a merge of which
    only one cell would be left. Ranges in formulas, defined names, charts, and
    sparklines are cut at the edge instead.
 -  A formula reference to a single cell that leaves the grid becomes `#REF!`.
    Selections, frozen panes, the first visible cell of a view, link targets,
    and drawings stay at the edge.
 -  Text behind a link to another file, as in `other.xlsx#Sheet1!A5`, does not
    change.
 -  Drawings follow their stored setting: move and resize with cells (also the
    default), move only, or neither.
 -  Shared formulas on the edited sheet, and those on other sheets that refer to
    it, are written as ordinary formulas.
 -  Pivot tables and some chart references are not updated; see
    [Known Limitations](../guide/known-limitations.md#structural-edits).
 -  A workbook opened with `sheet_rows` / `sheetRows`, or one that holds a sheet
    from a `StreamWriter`, refuses these edits with `InvalidArgument`.

An edit that fails changes nothing.


Row and column iterators
------------------------

Read all populated rows or columns in a single call. Empty rows and empty
columns are omitted.

### `get_rows(sheet)` / `getRows(sheet, options?)`

Return all rows that contain at least one cell. Sparse: empty rows are omitted.

**Rust:**

~~~~ rust
let rows = wb.get_rows("Sheet1")?;
// Vec<(row_number: u32, cells: Vec<(col_number: u32, CellValue)>)> (1-based column numbers)
for (row_num, cells) in &rows {
    for (col_num, value) in cells {
        println!("Row {row_num}, Col {col_num}: {value}");
    }
}
~~~~

**TypeScript:**

~~~~ typescript
const rows = wb.getRows("Sheet1");
// JsRowData[]
for (const row of rows) {
    console.log(`Row ${row.row}:`);
    for (const cell of row.cells) {
        console.log(`  ${cell.column}: ${cell.value} (${cell.valueType})`);
    }
}
~~~~

### `get_cols(sheet)` / `getCols(sheet, options?)`

Return all columns that contain data as a column-oriented transpose of the row
data. Sparse: empty columns are omitted.

**Rust:**

~~~~ rust
let cols = wb.get_cols("Sheet1")?;
// Vec<(column_name: String, cells: Vec<(row_number: u32, CellValue)>)>
for (col_name, cells) in &cols {
    for (row_num, value) in cells {
        println!("Col {col_name}, Row {row_num}: {value}");
    }
}
~~~~

**TypeScript:**

~~~~ typescript
const cols = wb.getCols("Sheet1");
// JsColData[]
for (const col of cols) {
    console.log(`Column ${col.column}:`);
    for (const cell of col.cells) {
        console.log(`  Row ${cell.row}: ${cell.value} (${cell.valueType})`);
    }
}
~~~~

### TypeScript cell types

The row and column iterators return `JsRowData` and `JsColData` structures with
typed cell entries:

~~~~ typescript
interface JsRowData {
    row: number;            // 1-based row number
    cells: JsRowCell[];
}

interface JsRowCell {
    column: string;         // column name (e.g., "A", "B", "AA")
    valueType: string;      // "string" | "number" | "boolean" | "date" | "empty" | "error" | "formula"
    value?: string;         // text of string, error, and formula (expression) cells
    numberValue?: number;   // number cells, or the Excel serial of date cells
    boolValue?: boolean;    // boolean cells
    formula?: FormulaValue; // formula cells: expression and cached result
}

interface JsColData {
    column: string;         // column name (e.g., "A", "B", "AA")
    cells: JsColCell[];
}

interface JsColCell {
    row: number;            // 1-based row number
    valueType: string;      // same types as JsRowCell
    value?: string;         // text of string, error, and formula (expression) cells; ISO date in getCols
    numberValue?: number;   // number cells, or the Excel serial of date cells
    boolValue?: boolean;    // boolean cells
    formula?: FormulaValue; // formula cells: expression and cached result
}
~~~~

For ordinary date cells, `getCols` and `openSheetReader` return the serial in
`numberValue` and set `value` only when native ISO conversion succeeds.
`getRows` and `getRowsIterator` leave `value` unset for number, boolean, and
date cells, returning `numberValue` without formatted text for ordinary date
cells.

When a sheet has formula cells, `getRows` and `getRowsIterator` count the
`formula` objects against `limits.maxOutputBytes` together with the row buffer.
