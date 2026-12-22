Basic operations
================

This guide covers installing SheetKit, opening and saving workbooks, managing
sheets, reading and writing cells, and working with rows and columns.


Installation
------------

Choose the package for your target runtime.

### Rust

Add `sheetkit` with `cargo add`, or declare it in `Cargo.toml`.

~~~~ bash
cargo add sheetkit
~~~~

~~~~ toml
[dependencies]
sheetkit = "1.2.0"
~~~~

### Node.js

Install the Node.js package with npm, yarn, or pnpm.

~~~~ bash
npm install @sheetkit/node
~~~~

`@sheetkit/node` ships prebuilt native binaries for supported OS and
architecture targets on Node.js 24 and later. You need a Rust toolchain
(`rustc`, `cargo`) only when building from source on an unsupported target.

### Browser (WebAssembly)

Install `@sheetkit/browser` to run SheetKit on WebAssembly in browsers and
module Web Workers.

~~~~ bash
npm install @sheetkit/browser
~~~~

See the [Browser and Web Workers guide](./browser.md) for bundler configuration
and worker examples.


Quick start
-----------

These examples create a workbook, write and read cell values, save to disk, and
reopen the file.

### Rust

Wrap cell values in `CellValue` and handle errors with `?`.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    // Create a new workbook (contains "Sheet1" by default)
    let mut wb = Workbook::new();

    // Write cell values
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Name".into()))?;
    wb.set_cell_value("Sheet1", "B1", CellValue::String("Age".into()))?;
    wb.set_cell_value("Sheet1", "A2", CellValue::String("Alice".into()))?;
    wb.set_cell_value("Sheet1", "B2", CellValue::Number(30.0))?;

    // Read a cell value
    let val = wb.get_cell_value("Sheet1", "A1")?;
    println!("A1 = {:?}", val);

    // Save to disk
    wb.save("output.xlsx")?;

    // Open an existing file
    let wb2 = Workbook::open("output.xlsx")?;
    println!("Sheets: {:?}", wb2.sheet_names());

    Ok(())
}
~~~~

### TypeScript

Pass native JavaScript values directly and `await` asynchronous I/O methods
such as `wb.save` and `Workbook.open`.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// Create a new workbook (contains "Sheet1" by default)
const wb = new Workbook();

// Write cell values
wb.setCellValue('Sheet1', 'A1', 'Name');
wb.setCellValue('Sheet1', 'B1', 'Age');
wb.setCellValue('Sheet1', 'A2', 'Alice');
wb.setCellValue('Sheet1', 'B2', 30);

// Read a cell value
const val = wb.getCellValue('Sheet1', 'A1');
console.log('A1 =', val);

// Save to disk
await wb.save('output.xlsx');

// Open an existing file
const wb2 = await Workbook.open('output.xlsx');
console.log('Sheets:', wb2.sheetNames);
~~~~


Workbook I/O
------------

Use `Workbook` methods to create empty workbooks, open existing files, save
changes, and list sheet names.

### Rust

`Workbook::new` creates a workbook with a single `"Sheet1"`, while
`Workbook::open` loads an existing `.xlsx` file from disk.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    // Create a new empty workbook with a single "Sheet1"
    let mut wb = Workbook::new();

    // Save the workbook to a file
    wb.save("output.xlsx")?;

    // Open an existing .xlsx file
    let wb2 = Workbook::open("output.xlsx")?;

    // Get the names of all sheets
    let names: Vec<&str> = wb2.sheet_names();
    println!("Sheets: {:?}", names);

    Ok(())
}
~~~~

### TypeScript

`Workbook.open` and `wb.save` return promises; synchronous `openSync` and
`saveSync` variants are also available.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// Create a new empty workbook with a single "Sheet1"
const wb = new Workbook();

// Save the workbook to a file
await wb.save('output.xlsx');

// Open an existing .xlsx file
const wb2 = await Workbook.open('output.xlsx');

// Get the names of all sheets
const names: string[] = wb2.sheetNames;
console.log('Sheets:', names);
~~~~

### In-memory buffer I/O

Read from and write to in-memory byte buffers without touching the filesystem.

#### Rust

Call `save_to_buffer` to serialize a workbook and `Workbook::open_from_buffer`
to parse raw bytes.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::new();

    // Save to buffer
    let buf: Vec<u8> = wb.save_to_buffer()?;

    // Open from buffer
    let wb2 = Workbook::open_from_buffer(&buf)?;
    println!("Sheets: {:?}", wb2.sheet_names());

    Ok(())
}
~~~~

#### TypeScript

Use `writeBuffer` and `Workbook.openBuffer` for async buffer I/O, or
`writeBufferSync` and `Workbook.openBufferSync` for synchronous calls.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Async buffer I/O
const buf: Buffer = await wb.writeBuffer();
const wb2 = await Workbook.openBuffer(buf);

// Sync buffer I/O
const bufSync: Buffer = wb.writeBufferSync();
const wb3 = Workbook.openBufferSync(bufSync);
~~~~

### Supported formats and VBA preservation

SheetKit detects the workbook format from package content types when opening a
file and infers it from the file extension when saving.

The table below lists all supported OOXML workbook extensions.

| Extension | Description                    |
| --------- | ------------------------------ |
| `.xlsx`   | Standard spreadsheet (default) |
| `.xlsm`   | Macro-enabled spreadsheet      |
| `.xltx`   | Template                       |
| `.xltm`   | Macro-enabled template         |
| `.xlam`   | Macro-enabled add-in           |

#### Rust

Inspect `wb.format()` or set the format explicitly with `wb.set_format` before
writing to a buffer.

~~~~ rust
use sheetkit::{Workbook, WorkbookFormat};

fn main() -> sheetkit::Result<()> {
    // Format is auto-detected on open
    let wb = Workbook::open("macros.xlsm")?;
    assert_eq!(wb.format(), WorkbookFormat::Xlsm);

    // Format is inferred from the extension on save
    let wb2 = Workbook::new();
    wb2.save("template.xltx")?;

    // Explicit format control for buffer output
    let mut wb3 = Workbook::new();
    wb3.set_format(WorkbookFormat::Xlsm);
    let _buf = wb3.save_to_buffer()?;

    Ok(())
}
~~~~

#### TypeScript

Read or assign `wb.format` using lowercase format strings such as `"xlsx"` or
`"xlsm"`.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// Format is auto-detected on open
const wb = await Workbook.open('macros.xlsm');
console.log(wb.format); // "xlsm"

// Format is inferred from the extension on save
const wb2 = new Workbook();
await wb2.save('template.xltx');

// Explicit format control for buffer output
const wb3 = new Workbook();
wb3.format = 'xlsm';
const buf = await wb3.writeBuffer();
~~~~

Macro-enabled files (`.xlsm`, `.xltm`) preserve their VBA project automatically
when you open, edit, and save them. SheetKit keeps the VBA binary part in
memory and writes it back on save.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('with_macros.xlsm');
wb.setCellValue('Sheet1', 'A1', 'Updated');
await wb.save('with_macros.xlsm');
~~~~

See the [Workbook API Reference](../api-reference/workbook.md) for all open,
save, and buffer options.


Sheet management
----------------

Create, delete, rename, copy, and switch sheets by name. Renaming a sheet
updates every reference to it, and deleting one turns references into `#REF!`.

### Rust

Sheet indices are 0-based; methods return an error if a referenced sheet does
not exist or a target name is invalid. A chart, dialog, or macro sheet is listed
as well, but reading or editing its cells is an error.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Create a new sheet (returns 0-based index)
    let _sales_idx: usize = wb.new_sheet("Sales")?;

    // Delete a sheet by name
    wb.delete_sheet("Sales")?;

    // Rename a sheet
    wb.set_sheet_name("Sheet1", "Main")?;

    // Copy a sheet (returns the new sheet's 0-based index)
    let _copy_idx: usize = wb.copy_sheet("Main", "Main_Copy")?;

    // Get the index of a sheet (None if not found)
    let _idx: Option<usize> = wb.get_sheet_index("Main");

    // Get and set the active sheet
    let active: &str = wb.get_active_sheet();
    println!("Active sheet: {active}");
    wb.set_active_sheet("Main")?;

    Ok(())
}
~~~~

### TypeScript

`getSheetIndex` returns `null` when the sheet name is not found.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Create a new sheet (returns 0-based index)
const salesIdx: number = wb.newSheet('Sales');

// Delete a sheet
wb.deleteSheet('Sales');

// Rename a sheet
wb.setSheetName('Sheet1', 'Main');

// Copy a sheet (returns the new sheet's 0-based index)
const copyIdx: number = wb.copySheet('Main', 'Main_Copy');

// Get the index of a sheet (null if not found)
const sheetIdx: number | null = wb.getSheetIndex('Main');

// Get and set the active sheet
const active: string = wb.getActiveSheet();
console.log('Active sheet:', active);
wb.setActiveSheet('Main');
~~~~

See the [Sheet API Reference](../api-reference/sheet.md) for sheet naming rules
and validation errors.


Cell operations
---------------

Read and write individual cells using a sheet name and A1-style reference such
as `"A1"` or `"AA100"`.

### CellValue types

The table below maps Rust `CellValue` variants to their TypeScript equivalents.

| Rust variant                              | TypeScript type                      | Description                                   |
| ----------------------------------------- | ------------------------------------ | --------------------------------------------- |
| `CellValue::String(String)`               | `string`                             | Text value                                    |
| `CellValue::Number(f64)`                  | `number`                             | Numeric value stored as `f64`                 |
| `CellValue::Bool(bool)`                   | `boolean`                            | Boolean value                                 |
| `CellValue::Empty`                        | `null`                               | Empty cell or cleared value                   |
| `CellValue::Date(f64)`                    | `DateValue` / `DateValueInput`       | Excel date serial number                      |
| `CellValue::Formula { expr, result }`     | `FormulaValue` / `FormulaValueInput` | Formula expression and optional cached result |
| `CellValue::Error(String)`                | `string` *(read-only)*               | Error value such as `#DIV/0!`                 |
| `CellValue::RichString(Vec<RichTextRun>)` | `JsRichTextRun[]`                    | Formatted text runs (via rich text APIs)      |

In TypeScript, formula cells behave differently depending on the API you call:

 -  `getCellValue` returns a `FormulaValue` object with `formula` and optional
    `result`.
 -  `getRows` attaches a `formula` field to formula cells.
 -  `SheetData` returns the formula expression string as the cell value.
 -  `getRowsRaw` stores the formula expression in `cellStringValues`.
 -  Write methods (`setCellValue`, `setRowValues`, `setSheetData`) accept
    `FormulaValueInput`.

### Rust

Use `CellValue` variants directly or convert Rust primitives with
`CellValue::from`.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Set values of different types
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".into()))?;
    wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))?;
    wb.set_cell_value("Sheet1", "C1", CellValue::Bool(true))?;
    wb.set_cell_value("Sheet1", "D1", CellValue::Empty)?;

    // Convenient From conversions
    wb.set_cell_value("Sheet1", "A2", CellValue::from("Text"))?;
    wb.set_cell_value("Sheet1", "B2", CellValue::from(100i32))?;
    wb.set_cell_value("Sheet1", "C2", CellValue::from(3.14))?;

    // Read a cell value
    let val = wb.get_cell_value("Sheet1", "A1")?;
    match val {
        CellValue::String(s) => println!("String: {s}"),
        CellValue::Number(n) => println!("Number: {n}"),
        CellValue::Bool(b) => println!("Bool: {b}"),
        CellValue::Empty => println!("(empty)"),
        _ => {}
    }

    Ok(())
}
~~~~

### TypeScript

`setCellValue` infers the cell type from the JavaScript value you pass, and
`getCellValue` returns `CellValue`
(`string | number | boolean | DateValue | FormulaValue | null`).

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Set values; the cell type is inferred from the JavaScript value
wb.setCellValue('Sheet1', 'A1', 'Hello'); // string
wb.setCellValue('Sheet1', 'B1', 42); // number
wb.setCellValue('Sheet1', 'C1', true); // boolean
wb.setCellValue('Sheet1', 'D1', null); // clear cell

// Read a cell value (string | number | boolean | DateValue | FormulaValue | null)
const val = wb.getCellValue('Sheet1', 'A1');
console.log(val);
~~~~

See the [Cell API Reference](../api-reference/cell.md) for batch cell writes,
date values, and formatted display values.


Row and column operations
-------------------------

Insert, delete, resize, hide, iterate, group, and style entire rows and columns.

### Inserting, deleting, and sizing

Rows use 1-based row numbers, and columns use column letters such as `"A"`,
`"B"`, or `"AA"`.

#### Rust

Configure row heights, column widths, visibility, and insertions on a worksheet.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Rows (1-based row numbers)
    wb.insert_rows("Sheet1", 2, 3)?;
    wb.remove_row("Sheet1", 5)?;
    wb.duplicate_row("Sheet1", 1)?;
    wb.set_row_height("Sheet1", 1, 25.0)?;
    let _height: Option<f64> = wb.get_row_height("Sheet1", 1)?;
    wb.set_row_visible("Sheet1", 3, false)?;

    // Columns (letter-based, e.g. "A", "B", "AA")
    wb.set_col_width("Sheet1", "A", 20.0)?;
    let _width: Option<f64> = wb.get_col_width("Sheet1", "A")?;
    wb.set_col_visible("Sheet1", "B", false)?;
    wb.insert_cols("Sheet1", "C", 2)?;
    wb.remove_col("Sheet1", "D")?;

    Ok(())
}
~~~~

#### TypeScript

The TypeScript API mirrors the same row and column operations with camelCase
method names.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Rows (1-based row numbers)
wb.insertRows('Sheet1', 2, 3);
wb.removeRow('Sheet1', 5);
wb.duplicateRow('Sheet1', 1);
wb.setRowHeight('Sheet1', 1, 25);
const height: number | null = wb.getRowHeight('Sheet1', 1);
wb.setRowVisible('Sheet1', 3, false);

// Columns (letter-based)
wb.setColWidth('Sheet1', 'A', 20);
const width: number | null = wb.getColWidth('Sheet1', 'A');
wb.setColVisible('Sheet1', 'B', false);
wb.insertCols('Sheet1', 'C', 2);
wb.removeCol('Sheet1', 'D');
~~~~

### Row and column iterators

Read all populated rows or columns from a sheet. Empty rows and columns are
omitted. For large sheets where you want bounded memory instead of loading
every row at once, see
[Streaming and performance](./streaming-and-performance.md).

#### Rust

`get_rows` returns `(row_number, Vec<(col_number, CellValue)>)` pairs with
1-based column numbers, and `get_cols` returns
`(col_name, Vec<(row_number, CellValue)>)` pairs.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("data.xlsx")?;

    let rows = wb.get_rows("Sheet1")?;
    for (row_num, cells) in &rows {
        for (col_num, value) in cells {
            println!("Row {row_num}, Col {col_num}: {value}");
        }
    }

    let cols = wb.get_cols("Sheet1")?;
    for (col_name, cells) in &cols {
        for (row_num, value) in cells {
            println!("Col {col_name}, Row {row_num}: {value}");
        }
    }

    Ok(())
}
~~~~

#### TypeScript

In TypeScript, `getRows` returns objects with `row` and `cells` (each
containing `column`, `valueType`, and typed value fields), and `getCols`
returns column-grouped objects.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('data.xlsx');

const rows = wb.getRows('Sheet1');
for (const row of rows) {
  for (const cell of row.cells) {
    console.log(`${cell.column}${row.row}: ${cell.value ?? cell.numberValue ?? cell.boolValue}`);
  }
}

const cols = wb.getCols('Sheet1');
console.log('Populated columns:', cols.length);
~~~~

### Outline levels and row/column styles

Group rows or columns into collapsible outline levels (`0` through `7`), and
apply a registered style ID to an entire row or column.

#### Rust

Register a style with `add_style`, then pass the returned style ID to
`set_row_style` or `set_col_style`.

~~~~ rust
use sheetkit::{FontStyle, Style, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Outline levels (0-7)
    wb.set_row_outline_level("Sheet1", 3, 1)?;
    let _level: u8 = wb.get_row_outline_level("Sheet1", 3)?;

    wb.set_col_outline_level("Sheet1", "B", 2)?;
    let _col_level: u8 = wb.get_col_outline_level("Sheet1", "B")?;

    // Row and column styles
    let style_id = wb.add_style(&Style {
        font: Some(FontStyle {
            bold: true,
            ..Default::default()
        }),
        ..Default::default()
    })?;
    wb.set_row_style("Sheet1", 1, style_id)?;
    let _row_style: u32 = wb.get_row_style("Sheet1", 1)?;

    wb.set_col_style("Sheet1", "A", style_id)?;
    let _col_style: u32 = wb.get_col_style("Sheet1", "A")?;

    Ok(())
}
~~~~

#### TypeScript

`getRowOutlineLevel` and `getColOutlineLevel` return `0` when no outline level
is set; `getRowStyle` and `getColStyle` return `0` for the default style.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Outline levels (0-7)
wb.setRowOutlineLevel('Sheet1', 3, 1);
const level: number = wb.getRowOutlineLevel('Sheet1', 3);

wb.setColOutlineLevel('Sheet1', 'B', 2);
const colLevel: number = wb.getColOutlineLevel('Sheet1', 'B');

// Row and column styles
const styleId = wb.addStyle({ font: { bold: true } });
wb.setRowStyle('Sheet1', 1, styleId);
const rowStyle: number = wb.getRowStyle('Sheet1', 1);

wb.setColStyle('Sheet1', 'A', styleId);
const colStyle: number = wb.getColStyle('Sheet1', 'A');
~~~~

See the [Row & Column API Reference](../api-reference/row-column.md) for all
row, column, and iterator methods.
