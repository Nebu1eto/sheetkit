Streaming and bulk data transfer
================================

Use `StreamWriter`, `SheetStreamReader`, and the binary buffer transfer APIs to
read and write large worksheets with bounded memory.


StreamWriter
------------

`StreamWriter` provides a forward-only streaming API for writing large sheets
without holding every row in memory:

 -  Each `write_row` or `writeRow` call serializes the row as XML with inline
    strings and writes it through a `BufWriter` to an anonymous temporary file
    created with `tempfile::tempfile()`.
 -  Only the active row buffer and sheet metadata (column settings, freeze
    panes, and merged ranges) stay in memory.
 -  Dropping an unapplied writer closes and deletes the temporary file.
 -  On Unix, `tempfile::tempfile()` creates an unlinked file without a
    directory entry where supported, or creates it by name and unlinks it
    immediately; on Windows, it marks the file delete-on-close.
 -  Calling `apply_stream_writer` or `applyStreamWriter` flushes the buffer and
    transfers the file handle to the workbook, which copies the recorded row
    bytes into the ZIP archive on each save without loading the full worksheet
    into memory.

Rows must be written in strictly ascending 1-based row order. Because streamed
sheets use inline strings, they do not need to remap shared-string table (SST)
indexes. Cell values in a streamed sheet cannot be read directly after
`apply_stream_writer` or `applyStreamWriter`; save and reopen the workbook to
read the data.

`apply_stream_writer` and `applyStreamWriter` accept cell, row, and column
style IDs that are not yet registered in the stylesheet, so you can register
styles with `add_style` or `addStyle` after streaming. Every save (`save`,
`save_to_buffer`, password saves, and their Node.js sync and async variants)
checks those references before writing output. If any streamed cell, row, or
column references a missing style ID, saving fails with `StyleNotFound`
(`style not found: <id>`, naming the largest missing ID) and leaves any
existing destination file unchanged. Style indexes in worksheets loaded from a
file are not checked and are written back unchanged.

### Basic workflow

Follow these steps to create and attach a streamed worksheet:

1.  Create a `StreamWriter` from the workbook.
2.  Configure column widths, column styles, column visibility, column outline
    levels, and freeze panes before writing any rows.
3.  Write rows in strictly ascending 1-based order.
4.  Apply the writer to the workbook and save.

The following Rust example creates a streamed sheet, configures column widths,
writes 1,000 rows, and saves the workbook:

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("LargeSheet")?;

    // Configure columns before writing rows
    sw.set_col_width(1, 20.0)?;
    sw.set_col_width(2, 15.0)?;

    // Write header row
    sw.write_row(1, &[
        CellValue::from("Name"),
        CellValue::from("Score"),
    ])?;

    // Write data rows in ascending order
    for i in 2..=1000 {
        sw.write_row(i, &[
            CellValue::from(format!("Item {}", i - 1)),
            CellValue::from(i as f64 * 1.5),
        ])?;
    }

    let _sheet_index = wb.apply_stream_writer(sw)?;
    wb.save("large_output.xlsx")?;
    Ok(())
}
~~~~

The matching TypeScript example performs the same workflow in Node.js:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("LargeSheet");

// Configure columns before writing rows
sw.setColWidth(1, 20.0);
sw.setColWidth(2, 15.0);

// Write header row
sw.writeRow(1, ["Name", "Score"]);

// Write data rows in ascending order
for (let i = 2; i <= 1000; i++) {
    sw.writeRow(i, [`Item ${i - 1}`, i * 1.5]);
}

const sheetIndex = wb.applyStreamWriter(sw);
await wb.save("large_output.xlsx");
~~~~

### Creating and applying a writer

Create a writer with the workbook's active limits and attach it back to the
workbook when finished.

#### `wb.new_stream_writer(sheet_name)` / `wb.newStreamWriter(sheetName, limits?)`

Create a `StreamWriter` for a new sheet using the workbook's default
`StreamLimits`. In Rust, `wb.new_stream_writer_with_limits(sheet_name, limits)`
overrides those limits with explicit `StreamLimits`. In TypeScript, pass
`limits` as the optional second argument.

#### `wb.apply_stream_writer(writer)` / `wb.applyStreamWriter(writer)`

Flush the writer's spool buffer, attach the streamed sheet to the workbook, and
return the 0-based sheet index. After this call, the writer is consumed; in
Node.js, later calls on `writer` throw `"StreamWriter already consumed"`
(except `close()`, which is a no-op).

### StreamWriter methods and members

`StreamWriter` exposes 17 public methods in Rust, and `JsStreamWriter` exposes
13 members in Node.js:

| Rust Method                                             | TypeScript Member                         | Purpose                                                                           |
| ------------------------------------------------------- | ----------------------------------------- | --------------------------------------------------------------------------------- |
| `StreamWriter::new(sheet_name)`                         | —                                         | Create a writer with default `StreamLimits` (opens spool file on first write)     |
| `StreamWriter::try_new(sheet_name)`                     | —                                         | Create a writer with default `StreamLimits` and open the spool file immediately   |
| `StreamWriter::new_with_limits(sheet_name, limits)`     | —                                         | Create a writer with validated `StreamLimits`                                     |
| `StreamWriter::try_new_with_limits(sheet_name, limits)` | —                                         | Create a writer with validated `StreamLimits` and open the spool file immediately |
| `sheet_name()`                                          | `sheetName` (getter)                      | Return the target sheet name                                                      |
| `set_col_width(col, width)`                             | `setColWidth(col, width)`                 | Set width for one 1-based column (0–255)                                          |
| `set_col_width_range(min_col, max_col, width)`          | `setColWidthRange(minCol, maxCol, width)` | Set width for an inclusive 1-based column range                                   |
| `set_col_style(col, style_id)`                          | `setColStyle(col, styleId)`               | Set default style ID for a 1-based column                                         |
| `set_col_visible(col, visible)`                         | `setColVisible(col, visible)`             | Set visibility for a 1-based column                                               |
| `set_col_outline_level(col, level)`                     | `setColOutlineLevel(col, level)`          | Set outline level (0–7) for a 1-based column                                      |
| `set_freeze_panes(top_left_cell)`                       | `setFreezePanes(topLeftCell)`             | Set freeze panes (for example, `"A2"`)                                            |
| `write_row_with_options(row, values, options)`          | —                                         | Write a row with `StreamRowOptions`                                               |
| `write_row(row, values)`                                | `writeRow(row, values)`                   | Write a single row at a 1-based row number                                        |
| `write_rows(start_row, rows)`                           | `writeRows(startRow, rows)`               | Write consecutive rows starting at `start_row`                                    |
| `write_row_with_style(row, values, style_id)`           | `writeRowWithStyle(row, values, styleId)` | Write a row with `style_id` applied to all cells                                  |
| `add_merge_cell(reference)`                             | `addMergeCell(reference)`                 | Register a merged cell range (for example, `"A1:C1"`)                             |
| `into_streamed_data()`                                  | —                                         | Consume the writer into `(String, StreamedSheetData)`                             |
| —                                                       | `close()`                                 | Discard an unapplied writer and release its spool file immediately                |
| —                                                       | `[Symbol.dispose]()`                      | Alias for `close()`, enabling `using` declarations                                |

#### `StreamWriter::new` / `try_new` / `new_with_limits` / `try_new_with_limits` (Rust only)

Construct a standalone `StreamWriter` in Rust outside a `Workbook`. `new` and
`new_with_limits` open the temporary spool file lazily on the first row write,
while `try_new` and `try_new_with_limits` open it immediately and return `Err`
if creating the file fails.

#### `sheet_name()` / `sheetName`

Return the sheet name assigned when the writer was created.

#### `set_col_width(col, width)` / `setColWidth(col, width)`

Set the width of a single 1-based column. The width must be from `0` to `255`
(matching `Workbook::set_col_width`); values outside that range return
`ColumnWidthExceeded`.

#### `set_col_width_range(min_col, max_col, width)` / `setColWidthRange(minCol, maxCol, width)`

Set the width for an inclusive 1-based range of columns (`min_col..=max_col`).
Width validation matches `set_col_width`. A range that ends before it starts
returns `InvalidArgument`. Where ranges overlap, the last call wins. Width,
style, visibility, and outline level of one column are combined.

#### `set_col_style(col, style_id)` / `setColStyle(col, styleId)`

Set the default style ID for a 1-based column.

#### `set_col_visible(col, visible)` / `setColVisible(col, visible)`

Set visibility (`true` for visible, `false` for hidden) for a 1-based column.

#### `set_col_outline_level(col, level)` / `setColOutlineLevel(col, level)`

Set the outline (grouping) level (`0`–`7`) for a 1-based column.

#### `set_freeze_panes(top_left_cell)` / `setFreezePanes(topLeftCell)`

Set freeze panes for the streamed sheet. `top_left_cell` identifies the
top-left cell of the scrollable area (for example, `"A2"` freezes row 1 and
`"B2"` freezes row 1 and column A). Passing `"A1"` returns an
`InvalidCellReference` error.

> **Important:** Column widths, column styles, column visibility, column
> outline levels, and freeze panes must all be set before the first `write_row`
> or `writeRow` call. Calling any of them after writing a row returns an error
> (`StreamColumnsAfterRows`).

#### `write_row(row, values)` / `writeRow(row, values)`

Write a row of values at a 1-based row number in strictly ascending order. In
Node.js, `writeRow`, `writeRows`, and `writeRowWithStyle` accept
`CellValueInput` (including `DateValueInput` with optional
`iso?: string | null` and `FormulaValueInput`) and accept `iso: null` directly.
As in `Workbook` writes, only own properties of value objects are read.

Text is limited to 32,767 UTF-16 code units per cell (`CellValueTooLong`), rich
text runs and cached formula text included. The writer stays usable after such
an error. A writer made by a trusted workbook has no limit on the total length
of formulas. The limits are taken when the writer is created.

A `CellValue::Date` (or a formula's cached `CellValue::Date`) is emitted with
`t="d"` (`YYYY-MM-DDTHH:MM:SS`, rounded to the nearest second) only when
`floor(serial)` is in `1..=2958465` (years `1900..=9999`) but not 60, and the
rounded time is below `24:00:00`. Other finite date serials are written as
numeric cells without a `t` attribute while keeping their style (`s`) and
formula (`<f>`), so without a date number-format style (or under
`DateInterpretation::CellType`) they read back as a number or numeric cached
formula result. Non-finite date serials, including cached formula dates, are
rejected before writing with `StreamNonFiniteValue`.

#### `write_rows(start_row, rows)` / `writeRows(startRow, rows)`

Write consecutive rows starting at `start_row` in a single call. Each element
becomes one row in ascending order. In Node.js, `writeRows` crosses the FFI
boundary once per batch rather than once per row.

#### `write_row_with_style(row, values, style_id)` / `writeRowWithStyle(row, values, styleId)`

Write a row with `style_id` applied to every cell in that row.

The following Rust example configures freeze panes, column visibility, and
column style, then writes a styled header row:

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("StyledStream")?;
    let style_id = 1;

    sw.set_freeze_panes("A2")?;
    sw.set_col_visible(3, false)?;
    sw.set_col_style(1, style_id)?;

    sw.write_row_with_style(
        1,
        &[CellValue::from("Name"), CellValue::from("Score")],
        style_id,
    )?;

    wb.apply_stream_writer(sw)?;
    Ok(())
}
~~~~

The matching TypeScript example configures the same settings and writes a
styled header row:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("StyledStream");
const styleId = 1;

sw.setFreezePanes("A2");
sw.setColVisible(3, false);
sw.setColStyle(1, styleId);

sw.writeRowWithStyle(1, ["Name", "Score"], styleId);

wb.applyStreamWriter(sw);
~~~~

#### `write_row_with_options(row, values, options)` (Rust only)

Write a row with per-row height, visibility, outline level, and row style via
`StreamRowOptions`.

The following Rust example sets custom height, visibility, outline level, and
style ID on row 2:

~~~~ rust
use sheetkit::stream::StreamRowOptions;
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("DetailedStream")?;
    let style_id = 1;

    sw.write_row_with_options(
        2,
        &[CellValue::from("Alice"), CellValue::from(98.5)],
        &StreamRowOptions {
            height: Some(25.0),
            visible: Some(true),
            outline_level: Some(1),
            style_id: Some(style_id),
        },
    )?;

    wb.apply_stream_writer(sw)?;
    Ok(())
}
~~~~

#### `add_merge_cell(reference)` / `addMergeCell(reference)`

Register a merged cell range such as `"A1:C1"`. The range is stored in
canonical form: `$` markers are dropped, letters are uppercased, and reversed
endpoints are reordered. Re-adding an equivalent range is a no-op; adding a
range that overlaps a different registered range returns `MergeCellOverlap`.

The following Rust example registers a merged header range:

~~~~ rust
sw.add_merge_cell("A1:C1")?;
~~~~

The matching TypeScript example registers the same merged range:

~~~~ typescript
sw.addMergeCell("A1:C1");
~~~~

#### `into_streamed_data()` (Rust only)

Consume the writer, finalize the XML header/footer fragments (`sheetViews`,
`cols`, and `mergeCells`), and return `(String, StreamedSheetData)`.

#### `close()` / `[Symbol.dispose]()` (TypeScript only)

Discard an unapplied writer and release its temporary spool file immediately
instead of waiting for garbage collection. Calling `close()` again or after
`applyStreamWriter` does nothing; calling any other method afterward throws
`"StreamWriter already consumed"`. Using
`using sw = wb.newStreamWriter("Draft")` invokes `[Symbol.dispose]()`
automatically at block exit. In Rust, dropping `StreamWriter` releases the file.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("Draft");
try {
    sw.writeRow(1, ["value"]);
    wb.applyStreamWriter(sw);
} finally {
    sw.close(); // no-op after a successful apply
}
~~~~

### StreamRowOptions (Rust only)

Use `StreamRowOptions` with `write_row_with_options` to set row-level
formatting and outline metadata:

~~~~ rust
pub struct StreamRowOptions {
    pub height: Option<f64>,
    pub visible: Option<bool>,
    pub outline_level: Option<u8>,
    pub style_id: Option<u32>,
}
~~~~

The table below lists all fields on `StreamRowOptions`:

| Field (Rust / TS)   | Rust Type      | TS Type | Description                            |
| ------------------- | -------------- | ------- | -------------------------------------- |
| `height` / —        | `Option<f64>`  | —       | Custom row height in points            |
| `visible` / —       | `Option<bool>` | —       | Row visibility (`false` hides the row) |
| `outline_level` / — | `Option<u8>`   | —       | Row outline grouping level (`0`–`7`)   |
| `style_id` / —      | `Option<u32>`  | —       | Default style ID applied to the row    |


SheetStreamReader
-----------------

`SheetStreamReader` reads worksheet XML forward in batches without loading the
full worksheet DOM into memory.

### `wb.open_sheet_reader(sheet)` / `wb.open_sheet_reader_owned(sheet)` (Rust)

Create a forward-only streaming reader for `sheet`:

 -  `open_sheet_reader(sheet)` returns
    `SheetStreamReader<'_, SheetReaderInput<'_>>`, whose lifetime borrows the
    workbook.
 -  `open_sheet_reader_owned(sheet)` returns `OwnedSheetStreamReader`, which
    owns a disk-backed spool and a copy-on-write snapshot of the shared string
    table without borrowing the workbook.

Both reader types share the same methods:

 -  `row_limit(limit)` — Cap the number of rows read (`None` by default,
    inherited from the workbook's `sheet_rows` limit when opened).
 -  `date_promotion(interpretation, style_is_date)` — Configure date promotion
    (populated automatically by `Workbook::open_sheet_reader*`).
 -  `date_system(system)` — Convert the stored serials of a 1904 workbook (also
    populated automatically; a reader that you build yourself uses 1900).
 -  `next_batch(batch_size)` — Return `Result<Vec<StreamRow>>`, where each
    `StreamRow` has `row_number: u32` and `cells: Vec<(u32, CellValue)>`
    (1-based column index and value). Returns an empty `Vec` when no rows
    remain.
 -  `has_more()` — Return `true` while unread rows may remain.
 -  `close(self)` — Close the reader and release resources.

The reader emits only rows that are direct children of `sheetData`, ignores
content after the root element, and rejects truncated XML, malformed or
duplicate attributes, non-canonical cell references, and cells whose reference
names a different row.

The following Rust example streams rows in batches of 1,000:

~~~~ rust
use sheetkit::{OpenOptions, ReadMode, Workbook};

fn main() -> sheetkit::Result<()> {
    let opts = OpenOptions::new().read_mode(ReadMode::Stream);
    let wb = Workbook::open_with_options("large.xlsx", &opts)?;
    let mut reader = wb.open_sheet_reader("Sheet1")?;

    while reader.has_more() {
        let batch = reader.next_batch(1000)?;
        if batch.is_empty() {
            break;
        }
        for row in batch {
            println!("Row {}: {} cells", row.row_number, row.cells.len());
        }
    }

    reader.close();
    Ok(())
}
~~~~

### `wb.openSheetReader(sheet, opts?)` (TypeScript, async)

Open an async forward-only `SheetStreamReader` in Node.js. `opts.batchSize`
sets the default batch size (default `1000`).

`SheetStreamReader` exposes three async members:

 -  `await reader.next(batchSize?)` — Return `Promise<RowData[] | null>`, or
    `null` when the sheet ends.
 -  `await reader.close()` — Close the reader and release the native spool
    handle.
 -  `[Symbol.asyncIterator]()` — Async generator yielding `RowData[]` batches;
    closes the reader automatically when iteration finishes or exits early.

The following TypeScript example opens a workbook in `"stream"` mode and
iterates batches with `for await`:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("large.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 500 });

for await (const batch of reader) {
    for (const row of batch) {
        console.log(row.row, row.cells.length);
    }
}
~~~~


Bulk data transfer
------------------

SheetKit transfers worksheet cell data across the FFI boundary using compact
binary buffers.

### `wb.getRows(sheet, options?)` (TypeScript only)

Decode the binary transfer buffer into `JsRowData[]` objects with column names,
value types, and values. This avoids per-cell FFI calls while still allocating
JS objects for every cell.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const rows = wb.getRows("Sheet1");
for (const row of rows) {
    for (const cell of row.cells) {
        console.log(`${cell.column}: ${cell.value ?? cell.numberValue ?? cell.boolValue}`);
    }
}
~~~~

### `sheet_to_raw_buffer` / `wb.getRowsBuffer(sheet, options?)`

Serialize a sheet's cell data into a v1 binary buffer (`SKRD` format with a
global string table).

 -  In Rust, call `sheetkit_core::raw_transfer::sheet_to_raw_buffer(ws, sst)`
    or `sheet_to_raw_buffer_with_options(ws, sst, options)` to produce a
    `Vec<u8>`. For a 1904 workbook, pass
    `TraversalOptions::default().with_date_system(wb.date_system())`.
 -  In TypeScript, call `wb.getRowsBuffer(sheet, options?)` to receive a
    `Buffer`. Pass `options` (`mode: "sparse" | "dense"`, `limits`) to control
    layout and traversal limits.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const buf = wb.getRowsBuffer("Sheet1");
~~~~

The v1 binary layout is documented in
[Architecture](../architecture.md#buffer-based-ffi-transfer).

### `sheet_to_raw_buffer_v2` / `wb.getRowsBufferV2(sheet, options?)`

Serialize a sheet's cell data into a v2 binary buffer with inline strings
instead of a global string table, enabling row-by-row decoding without
materializing all strings upfront.

 -  In Rust, call
    `sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2(ws, sst)` or
    `sheet_to_raw_buffer_v2_with_options(ws, sst, options)`. Pass
    `TraversalOptions::default().with_string_references(true)` to emit version
    3 buffers with deduplicated string references.
 -  In TypeScript, call `wb.getRowsBufferV2(sheet, options?)`. By default every
    string is stored inline (buffer version 2). Setting
    `stringReferences: true` stores each repeated shared string once and writes
    4-byte references (cell type `0x08`) for later cells (buffer version 3 when
    references appear, otherwise version 2).

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const bufV2 = wb.getRowsBufferV2("Sheet1");
const compact = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
~~~~

The v2 and v3 buffer layouts are documented in
[Architecture](../architecture.md#inline-string-format-v2).

### `SheetData` (TypeScript only)

`SheetData` wraps a v1, v2, or v3 raw row buffer and provides O(1) random
access and lazy iterators without decoding the entire sheet upfront. Import it
from `@sheetkit/node/sheet-data`.

~~~~ typescript
import { Workbook } from "@sheetkit/node";
import { SheetData } from "@sheetkit/node/sheet-data";

const wb = await Workbook.open("data.xlsx");
const buf = wb.getRowsBuffer("Sheet1");
const sheet = new SheetData(buf);
~~~~

Passing `null` creates an empty `SheetData`. A zero-length or malformed buffer
throws an error. Pass `options` (`SheetDataOptions`) as the second constructor
argument to configure sparse positional decoding:

~~~~ typescript
const sheet = new SheetData(buf, { maxPositionalCells: Infinity });
~~~~

#### `SheetDataOptions`

The table below describes the constructor options for `SheetData`:

| Field (Rust / TS)        | Rust Type | TS Type   | Description                                                                                                                                                                                                                                     |
| ------------------------ | --------- | --------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| — / `maxPositionalCells` | —         | `number?` | Maximum positional cells that `toArray()` and `rows()` may build from a sparse buffer (`Infinity` removes the limit; positive safe integer or `Infinity` required, otherwise throws `TypeError`; default: `max(10_000_000, 4 * occupiedCells)`) |

#### Getters

`SheetData` exposes six read-only properties describing the buffered rectangle:

| Property   | Type     | Description                                                            |
| ---------- | -------- | ---------------------------------------------------------------------- |
| `rowCount` | `number` | Number of occupied rows represented in the buffer                      |
| `colCount` | `number` | Width of the buffered bounding rectangle in columns                    |
| `minRow`   | `number` | First 1-based worksheet row in the buffer, or `0` when empty           |
| `maxRow`   | `number` | Last 1-based worksheet row in the buffer, or `0` when empty            |
| `rowSpan`  | `number` | Inclusive row span (`maxRow - minRow + 1`), or `0` when empty          |
| `minCol`   | `number` | 1-based worksheet column of the first buffered column (`1` when empty) |

#### `getCell(row, col)`

Return the decoded value for a 1-based cell coordinate, or `null` if empty.
Numeric cells return `number`, string/error/formula cells return `string`,
boolean cells return `boolean`, and date cells return `DateValue`
(`{ type: "date", serial, iso }`).

The `iso` string uses `YYYY-MM-DD` for whole dates and `YYYY-MM-DDTHH:MM:SS`
when fractional time is present, spanning serial days `1` (`1900-01-01`)
through `95,051,805` (`262142-12-31`), with a leading `+` for years above
`9999` (`10000` through `262142`). `iso` is `null` if the serial is non-finite,
less than `1`, greater than `95,051,805`, or if the time rounds to `24:00:00`.
See [DateValue (TypeScript)](./cell.md#datevalue-typescript).

~~~~ typescript
const value = sheet.getCell(1, 1); // row 1, column 1 (A1)
const price = sheet.getCell(5, 3); // row 5, column 3 (C5)
~~~~

#### `getCellType(row, col)`

Return the cell type string: `"empty"`, `"number"`, `"string"`, `"boolean"`,
`"date"`, `"error"`, or `"formula"` (rich text reports as `"string"`).

~~~~ typescript
const cellType = sheet.getCellType(1, 1);
if (cellType === "number") {
    const val = sheet.getCell(1, 1);
}
~~~~

#### `getRow(rowNum)`

Return an array of decoded values for the 1-based `rowNum`, or `[]` if the row
is absent. Column `c` sits at index `c - minCol`, with `null` for empty cells.
Dense buffers return all `colCount` slots; sparse buffers end at the row's last
occupied column.

~~~~ typescript
const row = sheet.getRow(1);
~~~~

#### `toArray()`

Decode all rows in the buffer into a 2D array, where each row matches `getRow`
(or `[]` for an empty row). Sparse buffers contain only occupied rows; use
`rows()` when you need row numbers.

For a sparse buffer, `toArray()` and `rows()` throw a `ResourceLimitError`
(`dimension: "cell_count"`) if building positional arrays would exceed
`maxPositionalCells` (default: `max(10_000_000, 4 * occupiedCells)`). When the
default limit triggers, the error message ends with the
[trust hint](../guide/trust-levels.md#the-error-hint). For sparse sheets with
distant columns, use `occupiedRows()` or pass
`{ maxPositionalCells: Infinity }` (or request a dense buffer with explicit
limits).

~~~~ typescript
const data = sheet.toArray();
for (const row of data) {
    console.log(row);
}
~~~~

#### `rows()`

Generator yielding `{ row: number, values: CellValue[] }` for each row in the
buffer, where `values` matches `getRow`. Enforces the same `maxPositionalCells`
check as `toArray()`.

~~~~ typescript
for (const { row, values } of sheet.rows()) {
    console.log(`Row ${row}:`, values);
}
~~~~

#### `occupiedRows()`

Generator yielding `{ row: number, cells: OccupiedCell[] }` for non-empty rows
only, where each `OccupiedCell` is `{ column: number, value: CellValue }` using
absolute 1-based column numbers. Unlike `toArray()` and `rows()`,
`occupiedRows()` never allocates arrays for empty column gaps.

~~~~ typescript
for (const { row, cells } of sheet.occupiedRows()) {
    for (const cell of cells) {
        console.log(row, cell.column, cell.value);
    }
}
~~~~

#### `typedOccupiedRows()`

Generator yielding `{ row: number, cells: TypedOccupiedCell[] }` for non-empty
rows only, where each `TypedOccupiedCell` adds `cellType: CellTypeName`
(`{ column, value, cellType }`) without requiring separate `getCellType`
lookups.

~~~~ typescript
for (const { row, cells } of sheet.typedOccupiedRows()) {
    for (const cell of cells) {
        console.log(row, cell.column, cell.cellType, cell.value);
    }
}
~~~~

#### `columnName(colIndex)`

Convert a 0-based column offset relative to `minCol` into an Excel column name.

~~~~ typescript
sheet.columnName(0);  // "A" when minCol is 1
sheet.columnName(25); // "Z" when minCol is 1
~~~~

### Choosing a read API

Use this table to select the bulk read API that fits your workload:

| API                                                   | Memory                              | Decode Cost                       | Best For                                              |
| ----------------------------------------------------- | ----------------------------------- | --------------------------------- | ----------------------------------------------------- |
| `getRows()`                                           | Moderate (JS objects for all cells) | Upfront for all cells             | Backward compatibility, full-sheet iteration          |
| `getRowsBuffer()` / `getRowsBufferV2()` + `SheetData` | Low (buffer plus on-demand cells)   | Per accessed cell or row          | Large sheets, random access, sparse iteration         |
| `getRowsRaw()`                                        | Low (parallel typed arrays)         | Upfront into flat arrays          | Numeric/columnar scans with minimal GC pressure       |
| `getRowsIterator()`                                   | Low (single decoded row at a time)  | Incremental over in-memory buffer | Row-by-row processing of an opened workbook           |
| `openSheetReader()`                                   | Bounded by `batchSize`              | Incremental from XML stream       | Very large workbooks opened with `readMode: "stream"` |

### `set_sheet_data_buffer(sheet, buf, start_cell)` / `setSheetDataBuffer(sheet, buf, startCell?)`

Decode a v1, v2, or v3 raw row buffer and write its cells into `sheet`, placing
the buffer's first cell at `start_cell` (Node.js default `"A1"`). Decoding uses
the workbook's traversal and formula limits, so a trusted workbook accepts
buffers beyond untrusted defaults. On error, `sheet` remains unchanged.

**Rust:**

~~~~ rust
let buf = std::fs::read("rows.bin")?; // written with getRowsBufferV2()
wb.set_sheet_data_buffer("Sheet2", &buf, "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
const buf = wb.getRowsBufferV2("Sheet1");
wb.setSheetDataBuffer("Sheet2", buf, "A1");
~~~~
