Slicers
=======

Slicers are visual filter controls that let users interactively filter Excel
tables. SheetKit supports adding, querying, and deleting table-based slicers
(introduced in Excel 2010).


Slicer operations
-----------------

### `add_slicer(sheet, config)` / `addSlicer(sheet, config)`

Add a slicer to a worksheet to filter a table column.

The following table lists the parameters for `add_slicer` and `addSlicer`.

| Parameter (Rust / TS) | Rust Type       | TS Type          | Description                                   |
| --------------------- | --------------- | ---------------- | --------------------------------------------- |
| `sheet`               | `&str`          | `string`         | Target worksheet name                         |
| `config`              | `&SlicerConfig` | `JsSlicerConfig` | Slicer configuration targeting a table column |

Add a slicer anchored at `"F1"` for column `"Status"` on `"Table1"` in Rust.

~~~~ rust
use sheetkit::{SlicerConfig, Workbook};

let mut wb = Workbook::new();
let config = SlicerConfig {
    name: "StatusFilter".to_string(),
    cell: "F1".to_string(),
    table_name: "Table1".to_string(),
    column_name: "Status".to_string(),
    caption: Some("Status".to_string()),
    style: Some("SlicerStyleLight1".to_string()),
    width: Some(200),
    height: Some(200),
    show_caption: Some(true),
    column_count: None,
};
wb.add_slicer("Sheet1", &config)?;
~~~~

Add the same slicer in TypeScript.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.addSlicer("Sheet1", {
    name: "StatusFilter",
    cell: "F1",
    tableName: "Table1",
    columnName: "Status",
    caption: "Status",
    style: "SlicerStyleLight1",
    width: 200,
    height: 200,
    showCaption: true,
});
~~~~

Returns `SheetNotFound` if `sheet` does not exist, `InvalidCellReference` if
`cell` is invalid, and `InvalidArgument` if `name`, `cell`, `table_name`, or
`column_name` is empty. It also returns `InvalidArgument` if a workbook-scoped
defined name or a table already has the name of the cache, `Slicer_` followed
by the slicer name with `_` for each space, in any letter case. Returns
`SlicerAlreadyExists` if a slicer with the same `name` already exists,
`TableNotFound` if `table_name` is missing, and `TableColumnNotFound` if
`column_name` does not exist on that table.

### `get_slicers(sheet)` / `getSlicers(sheet)`

List all slicers on a worksheet. Returns `Vec<SlicerInfo>` in Rust and
`JsSlicerInfo[]` in TypeScript.

The following table lists the parameters for `get_slicers` and `getSlicers`.

| Parameter (Rust / TS) | Rust Type | TS Type  | Description           |
| --------------------- | --------- | -------- | --------------------- |
| `sheet`               | `&str`    | `string` | Target worksheet name |

Read all slicers on `Sheet1` in Rust.

~~~~ rust
let slicers = wb.get_slicers("Sheet1")?;
for s in &slicers {
    println!("{}: filtering column '{}'", s.name, s.column_name);
}
~~~~

Read all slicers on `Sheet1` in TypeScript.

~~~~ typescript
const slicers = wb.getSlicers("Sheet1");
for (const s of slicers) {
    console.log(`${s.name}: filtering column '${s.columnName}'`);
}
~~~~

Returns `SheetNotFound` if `sheet` does not exist.

### `delete_slicer(sheet, name)` / `deleteSlicer(sheet, name)`

Delete a slicer by name from a worksheet. Removes the slicer definition, cache,
content type overrides, drawing anchor, and relationships. The defined name that
`add_slicer` created for the cache goes too, unless you have given it another
value. Names that belong to a single sheet stay.

The following table lists the parameters for `delete_slicer` and `deleteSlicer`.

| Parameter (Rust / TS) | Rust Type | TS Type  | Description                  |
| --------------------- | --------- | -------- | ---------------------------- |
| `sheet`               | `&str`    | `string` | Target worksheet name        |
| `name`                | `&str`    | `string` | Unique slicer name to remove |

Delete `"StatusFilter"` from `Sheet1` in Rust.

~~~~ rust
wb.delete_slicer("Sheet1", "StatusFilter")?;
~~~~

Delete `"StatusFilter"` from `Sheet1` in TypeScript.

~~~~ typescript
wb.deleteSlicer("Sheet1", "StatusFilter");
~~~~

Returns `SheetNotFound` if `sheet` does not exist or `SlicerNotFound` if no
slicer with `name` exists on `sheet`.


Configuration and return types
------------------------------

### `SlicerConfig`

The `SlicerConfig` struct (`JsSlicerConfig` in TypeScript) configures a
slicer's target table column, position, dimensions, and visual options.

| Field (Rust / TS)              | Rust Type        | TS Type    | Description                                                                      |
| ------------------------------ | ---------------- | ---------- | -------------------------------------------------------------------------------- |
| `name`                         | `String`         | `string`   | Unique slicer name                                                               |
| `cell`                         | `String`         | `string`   | Top-left anchor cell (e.g., `"F1"`)                                              |
| `table_name` / `tableName`     | `String`         | `string`   | Source table name                                                                |
| `column_name` / `columnName`   | `String`         | `string`   | Table column name to filter                                                      |
| `caption`                      | `Option<String>` | `string?`  | Caption header text (defaults to `column_name` / `columnName`)                   |
| `style`                        | `Option<String>` | `string?`  | Built-in style name (e.g., `"SlicerStyleLight1"`)                                |
| `width`                        | `Option<u32>`    | `number?`  | Width in pixels (defaults to `200`)                                              |
| `height`                       | `Option<u32>`    | `number?`  | Height in pixels (defaults to `200`)                                             |
| `show_caption` / `showCaption` | `Option<bool>`   | `boolean?` | Show caption header (omitted when unset; Excel defaults to `true`)               |
| `column_count` / `columnCount` | `Option<u32>`    | `number?`  | Number of item columns in the slicer (omitted when unset; Excel defaults to `1`) |

### `SlicerInfo`

The `SlicerInfo` struct (`JsSlicerInfo` in TypeScript) describes a slicer
returned by `get_slicers` or `getSlicers`.

| Field (Rust / TS)            | Rust Type        | TS Type   | Description               |
| ---------------------------- | ---------------- | --------- | ------------------------- |
| `name`                       | `String`         | `string`  | Slicer name               |
| `caption`                    | `String`         | `string`  | Display caption           |
| `table_name` / `tableName`   | `String`         | `string`  | Source table name         |
| `column_name` / `columnName` | `String`         | `string`  | Filtered column name      |
| `style`                      | `Option<String>` | `string?` | Visual style name, if set |


Slicer styles
-------------

Excel includes built-in slicer styles. Pass any of the following style names in
the `style` field.

 -  `SlicerStyleLight1` through `SlicerStyleLight6`
 -  `SlicerStyleDark1` through `SlicerStyleDark6`
 -  `SlicerStyleOther1` through `SlicerStyleOther2`


Behavior notes
--------------

Slicers use Excel 2010+ XML extensions and are preserved when workbooks are
saved and reopened.

 -  Files containing slicers may not render the slicer controls in spreadsheet
    applications older than Excel 2010.
 -  SheetKit stores each slicer under `xl/slicers/` and `xl/slicerCaches/` with
    content type overrides and relationships.
 -  Multiple slicers can be added to the same worksheet, each targeting a
    different table column.
 -  A table cannot be deleted while a slicer uses it. Delete the slicer first.
 -  Slicers of pivot tables in opened files are listed with an empty table name
    and are saved unchanged.
