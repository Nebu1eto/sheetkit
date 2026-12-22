Advanced features
=================

SheetKit organizes its advanced capabilities into focused guides. Use this page
as a navigation hub and as a reference for helper utilities and repository
examples.


Feature guides
--------------

Choose a guide based on the workflow you need:

 -  [Layout and views](./layout-and-views.md) — Freeze and split panes, page
    layout, sheet view options, sheet visibility, defined names, and document
    properties.
 -  [Formulas and analytics](./formulas-and-analytics.md) — Formula evaluation,
    whole-column and whole-row references, blank-cell rules, and pivot tables.
 -  [Streaming and performance](./streaming-and-performance.md) —
    `StreamWriter`, `SheetStreamReader`, binary buffer transfer (`SheetData`,
    `getRowsBufferV2`, `setSheetDataBuffer`), and memory tradeoffs.
 -  [Security and interoperability](./security-and-interop.md) — Workbook and
    sheet protection, file encryption, round-trip fidelity, and VBA project
    extraction.

For theme colors and rich text, see [Styling](./styling.md). For sparklines,
comments, threaded comments, data validation, and auto-filter, see
[Data features](./data-features.md).


Utility functions
-----------------

The Rust crate provides helper functions for converting A1 cell references and
Excel date serial numbers.

### Cell reference conversion

Convert between A1-style cell references, 1-based `(col, row)` coordinates, and
column letters using `sheetkit::utils::cell_ref`. TypeScript APIs accept A1
reference strings such as `"B3"` directly.

~~~~ rust
use sheetkit::utils::cell_ref;

// Convert a cell reference to 1-based (col, row) coordinates
let (col, row) = cell_ref::cell_name_to_coordinates("B3")?;
assert_eq!((col, row), (2, 3));

// Convert 1-based coordinates back to a cell reference
let name = cell_ref::coordinates_to_cell_name(2, 3)?;
assert_eq!(name, "B3");

// Convert between column letters and 1-based column numbers
let num = cell_ref::column_name_to_number("AA")?;
assert_eq!(num, 27);

let col_name = cell_ref::column_number_to_name(27)?;
assert_eq!(col_name, "AA");
~~~~

### Date conversion

Convert between `jiff::civil::Date` / `jiff::civil::DateTime` values and Excel
date serial numbers, or inspect number format codes to detect date formats.
These helpers account for Excel's 1900 leap-year offset, where March 1, 1900 is
serial `61`. They always use 1900 serials, also for workbooks with the 1904 date
system.

~~~~ rust
use sheetkit::cell::{
    date_to_serial, is_date_format_code, is_date_num_fmt, serial_to_date,
};

let date = jiff::civil::date(2025, 6, 15);
let serial = date_to_serial(date);
assert_eq!(serial_to_date(serial), Some(date));

assert!(is_date_num_fmt(14));
assert!(is_date_format_code("yyyy-mm-dd"));
~~~~

`date_to_serial` and `datetime_to_serial` accept years `-9999` through `9999`,
while `serial_to_date` and `serial_to_datetime` cover serial days `1` through
`2,958,465` (`1900-01-01` through `9999-12-31`). For full signatures and
TypeScript `DateValue` details, see
[Date conversion functions](../api-reference/advanced.md#date-conversion-functions-rust-only)
and the [Cell API reference](../api-reference/cell.md).


Examples
--------

Complete runnable projects in the repository demonstrate SheetKit across Rust,
Node.js, and the browser:

 -  **Rust** (`examples/rust/`): Standalone Cargo project. Run `cargo run` from
    inside the directory.
 -  **Node.js** (`examples/node/`): TypeScript project. Build the native module
    first, then run `npx tsx index.ts`.
 -  **Web** (`examples/web/`): Vite app running `@sheetkit/browser` inside a
    module Web Worker. Build the workspace packages with `pnpm -r build`, then
    run `pnpm --filter @sheetkit/example-web dev`.

The Rust and Node.js examples walk through workbook creation and saving,
reading and writing cell values, sheet management, row and column sizing and
insertion, styles, charts and images, data validation, comments, auto-filter,
`StreamWriter`, document properties, workbook protection, and password
encryption. The web example opens an `.xlsx` file in a Web Worker to list
sheets and preview rows, or builds and downloads a new workbook.
