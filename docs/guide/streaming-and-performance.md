Streaming and performance
=========================

Use SheetKit's streaming and bulk-transfer APIs to process large spreadsheets
within bounded memory. For benchmark comparisons and internal layout details,
see [Performance](../performance.md) and the
[Streaming and Transfer API](../api-reference/streaming-and-transfer.md).


StreamWriter
------------

`StreamWriter` provides a forward-only streaming API for writing large sheets.
It serializes each row as XML with inline strings and writes it through a
buffered writer to an anonymous temporary file (`tempfile::tempfile()`),
holding only the current row buffer and sheet metadata (column settings, freeze
panes, and merged ranges) in memory.

Dropping an unapplied writer closes and deletes the temporary file. Calling
`apply_stream_writer()` / `applyStreamWriter()` flushes the buffer and
transfers the file handle to the workbook, which copies the recorded row bytes
directly into the ZIP archive on save without loading the worksheet into memory.

Keep these rules in mind when using `StreamWriter`:

 -  Write rows in strictly ascending 1-based row order.
 -  Configure column widths, column styles, column visibility, column outline
    levels, and freeze panes before writing any rows.
 -  You cannot read cell values from a streamed sheet directly via
    `get_cell_value` / `getCellValue` or row readers after
    `apply_stream_writer()` / `applyStreamWriter()`; save the workbook and
    reopen it to inspect the data.
 -  Register style IDs referenced by the writer with `add_style` / `addStyle`
    either before or after `apply_stream_writer()` / `applyStreamWriter()`, as
    long as they exist at save time. Saving fails with `style not found` before
    writing any output if a streamed cell, row, or column references a style ID
    that the workbook does not have.

The following Rust example creates a new sheet with `StreamWriter`, configures
columns, writes 10,000 rows, merges a header range, and saves the workbook:

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Create a stream writer for a new sheet
    let mut sw = wb.new_stream_writer("LargeSheet")?;

    // Configure columns before writing rows
    sw.set_col_width(1, 20.0)?;
    sw.set_col_width(2, 15.0)?;

    // Write rows in ascending 1-based order
    sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Score")])?;
    for i in 2..=10_000 {
        sw.write_row(
            i,
            &[
                CellValue::from(format!("User_{}", i - 1)),
                CellValue::from(i as f64 * 1.5),
            ],
        )?;
    }

    sw.add_merge_cell("A1:B1")?;
    wb.apply_stream_writer(sw)?;
    wb.save("large_file.xlsx")?;
    Ok(())
}
~~~~

The matching TypeScript example performs the same streaming write in Node.js:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Create a stream writer for a new sheet
const sw = wb.newStreamWriter('LargeSheet');

// Configure columns before writing rows
sw.setColWidth(1, 20);
sw.setColWidth(2, 15);

// Write rows in ascending 1-based order
sw.writeRow(1, ['Name', 'Score']);
for (let i = 2; i <= 10_000; i++) {
  sw.writeRow(i, [`User_${i - 1}`, i * 1.5]);
}

sw.addMergeCell('A1:B1');
wb.applyStreamWriter(sw);
await wb.save('large_file.xlsx');
~~~~

### StreamWriter API summary

The table below lists all 17 public methods on Rust `StreamWriter` alongside
the 13 members exposed by `JsStreamWriter` in Node.js. On `Workbook`, call
`new_stream_writer` / `newStreamWriter` to create a writer with the workbook's
limits and `apply_stream_writer` / `applyStreamWriter` to attach it.

| Rust Method                                    | TypeScript Member                         | Description                                                                       |
| ---------------------------------------------- | ----------------------------------------- | --------------------------------------------------------------------------------- |
| `new(sheet_name)`                              | —                                         | Create a writer with default limits (opens spool file on first write)             |
| `try_new(sheet_name)`                          | —                                         | Create a writer with default limits and open its spool file immediately           |
| `new_with_limits(sheet_name, limits)`          | —                                         | Create a writer with explicit `StreamLimits`                                      |
| `try_new_with_limits(sheet_name, limits)`      | —                                         | Create a writer with explicit `StreamLimits` and open its spool file immediately  |
| `sheet_name()`                                 | `sheetName` (getter)                      | Return the target sheet name                                                      |
| `set_col_width(col, width)`                    | `setColWidth(col, width)`                 | Set width for one 1-based column before writing rows                              |
| `set_col_width_range(min_col, max_col, width)` | `setColWidthRange(minCol, maxCol, width)` | Set width for a 1-based column range before writing rows                          |
| `set_col_style(col, style_id)`                 | `setColStyle(col, styleId)`               | Set default style ID for a 1-based column before writing rows                     |
| `set_col_visible(col, visible)`                | `setColVisible(col, visible)`             | Set visibility for a 1-based column before writing rows                           |
| `set_col_outline_level(col, level)`            | `setColOutlineLevel(col, level)`          | Set outline level (`0`–`7`) for a 1-based column before writing rows              |
| `set_freeze_panes(top_left_cell)`              | `setFreezePanes(topLeftCell)`             | Set freeze panes (for example, `"A2"`) before writing rows                        |
| `write_row(row, values)`                       | `writeRow(row, values)`                   | Write cell values at a 1-based row number in ascending order                      |
| `write_rows(start_row, rows)`                  | `writeRows(startRow, rows)`               | Write consecutive rows starting at `start_row` in one call                        |
| `write_row_with_style(row, values, style_id)`  | `writeRowWithStyle(row, values, styleId)` | Write a row with `style_id` applied to every cell                                 |
| `write_row_with_options(row, values, options)` | —                                         | Write a row with `StreamRowOptions` (height, visibility, outline level, style ID) |
| `add_merge_cell(reference)`                    | `addMergeCell(reference)`                 | Add a merged cell range (for example, `"A1:C3"`)                                  |
| `into_streamed_data()`                         | —                                         | Consume the writer into `(String, StreamedSheetData)`                             |
| —                                              | `close()`                                 | Discard unapplied rows and release the spool file immediately                     |
| —                                              | `[Symbol.dispose]()`                      | Alias for `close()`, enabling `using` declarations                                |


SheetStreamReader
-----------------

`open_sheet_reader` / `openSheetReader` creates a forward-only streaming reader
(`SheetStreamReader`) that parses worksheet XML in batches without
materializing the full worksheet DOM in memory. Memory usage stays bounded by
the batch size.

In Rust, call `wb.open_sheet_reader(sheet)` to borrow the workbook, or
`wb.open_sheet_reader_owned(sheet)` when the reader must outlive the borrow.
Each `next_batch(batch_size)` call returns `Vec<StreamRow>`, where each
`StreamRow` holds `row_number` and `cells` (`(column_index, CellValue)` pairs):

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("large.xlsx")?;
    let mut reader = wb.open_sheet_reader("Sheet1")?;

    while reader.has_more() {
        let batch = reader.next_batch(1000)?;
        if batch.is_empty() {
            break;
        }
        for row in &batch {
            println!("Row {} has {} cells", row.row_number, row.cells.len());
        }
    }

    reader.close();
    Ok(())
}
~~~~

In Node.js, pair `readMode: 'stream'` in `Workbook.open` (which defers sheet
and auxiliary parsing at open time) with
`await wb.openSheetReader(sheet, { batchSize? })`. You can iterate batches with
`for await...of` or pull batches manually with `await reader.next(batchSize?)`:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', { readMode: 'stream' });
const reader = await wb.openSheetReader('Sheet1', { batchSize: 1000 });

for await (const batch of reader) {
  for (const row of batch) {
    // Only one batch resides in memory at a time
    processRow(row);
  }
}

// Manual batch control is also available:
// const batch = await reader.next(500);
// await reader.close();
~~~~


Bulk data transfer and choosing a read API
------------------------------------------

SheetKit transfers sheet data across the Node.js–Rust FFI boundary in compact
binary buffers rather than allocating one JavaScript object per cell. Choose
the read API that matches your access pattern and memory budget:

 -  **`getCellValue(sheet, cell)` / `get_cell_value`**: Read individual cells
    on demand after opening a workbook.
 -  **`getRows(sheet, options?)`**: Decode a full sheet into `JsRowData[]`
    objects with column letters and formulas. Use this when you need every row
    as standard JavaScript objects.
 -  **`getRowsBufferV2(sheet, options?)` + `SheetData`**: Serialize cell data
    into a v2 binary buffer (with inline strings, or v3 deduplicated references
    when `stringReferences: true` is set) and wrap it in `SheetData` for
    on-demand decoding (`getCell`, `getCellType`, `getRow`, `rows`,
    `occupiedRows`, `typedOccupiedRows`, `toArray`). This keeps a single buffer
    allocation in memory and avoids decoding unread cells.
 -  **`getRowsIterator(sheet, options?)`**: Yield one `JsRowData` row at a time
    from a synchronous generator. It lowers peak JavaScript object count,
    though it still materializes the underlying row buffer in memory first.
 -  **`openSheetReader(sheet, opts?)`**: Stream worksheet XML forward in
    batches without loading the whole sheet into Rust or JavaScript memory. Use
    this for sequential processing of large files.

The following example uses `getRowsBufferV2` with `SheetData` for random access
and lazy iteration, and transfers an exported buffer to another sheet with
`setSheetDataBuffer`:

~~~~ typescript
import { SheetData, Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx');

// Serialize to a compact v2/v3 binary buffer
const buf = wb.getRowsBufferV2('Sheet1', { stringReferences: true });
const sheet = new SheetData(buf);

// Read a single row or cell on demand (1-based coordinates)
const headers = sheet.getRow(1);
const revenue = sheet.getCell(1000, 5);

if (sheet.getCellType(1000, 5) === 'number') {
  console.log('Header:', headers[0], 'Revenue:', revenue);
}

// Iterate occupied rows lazily
for (const { row, cells } of sheet.occupiedRows()) {
  processCells(row, cells);
}

// Transfer the raw buffer into another sheet in a single native call
const target = new Workbook();
target.setSheetDataBuffer('Sheet1', buf, 'A1');
~~~~


Memory comparison and write performance
---------------------------------------

The table below shows approximate Node.js memory usage when reading a
50,000-row by 20-column sheet with mixed data types:

| API                                                | Approximate Memory | Notes                                  |
| -------------------------------------------------- | ------------------ | -------------------------------------- |
| `getRows()` (before buffer transfer)               | ~400 MB            | 1M napi objects plus Rust data         |
| `getRows()` (with buffer transfer)                 | ~80 MB             | Buffer decoded into JavaScript objects |
| `getRowsBuffer()` + `SheetData` (full `toArray()`) | ~60 MB             | Buffer plus decoded arrays             |
| `getRowsBuffer()` + `SheetData` (random access)    | ~15 MB             | Buffer only, on-demand cell decode     |
| `getRowsBuffer()` (raw, no decode)                 | ~10 MB             | Binary buffer only                     |

Buffer transfer reduces the FFI crossing to a single call regardless of cell
count. Remaining memory cost comes from the JavaScript-side representation, so
random access through `SheetData` avoids creating objects for cells you never
read.

### Write performance

When you already hold a 2D array in memory, `setSheetData()` transfers the
entire block to Rust in one call. For custom binary payloads,
`setSheetDataBuffer()` accepts an existing v1, v2, or v3 transfer buffer
directly:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
const data: Array<[string, number, boolean, string]> = [];

for (let i = 0; i < 50_000; i++) {
  data.push([`Name ${i}`, i * 1.5, i % 2 === 0, `Region ${i % 4}`]);
}

wb.setSheetData('Sheet1', data, 'A1');
await wb.save('bulk_write.xlsx');
~~~~

When you generate rows incrementally and want bounded memory on both the Rust
and JavaScript sides, use `StreamWriter` instead:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
const sw = wb.newStreamWriter('LargeSheet');
sw.setColWidth(1, 20);

for (let i = 1; i <= 100_000; i++) {
  sw.writeRow(i, [`Row ${i}`, i * 0.5]);
}

wb.applyStreamWriter(sw);
await wb.save('streamed_write.xlsx');
~~~~

For benchmark figures and API details, see [Performance](../performance.md) and
the [Streaming and Transfer API](../api-reference/streaming-and-transfer.md).
