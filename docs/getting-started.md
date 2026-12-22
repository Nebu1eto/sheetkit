Getting Started with SheetKit
=============================

SheetKit reads and writes Excel (`.xlsx`) files from Rust and TypeScript. A
single Rust core handles all SpreadsheetML processing, while napi-rs bindings
expose it to Node.js and a WebAssembly build targets browsers.


Why SheetKit?
-------------

SheetKit shares one Rust core across every supported runtime:

 -  **Rust execution**: One core handles parsing, formula evaluation, and
    serialization across Rust, Node.js, and WebAssembly targets.
 -  **Bulk buffer transfer**: Raw buffer transfer moves sheet rows between Rust
    and JavaScript without per-cell FFI calls.
 -  **Typed APIs**: Rust types and TypeScript definitions mirror each other
    with matching defaults and errors.
 -  **Broad SpreadsheetML coverage**: Supports 164 formula functions, 57 chart
    types, styles, pivot tables, encryption, and streaming I/O.


Installation
------------

### Rust library

Add SheetKit with `cargo add` (recommended).

~~~~ bash
cargo add sheetkit
~~~~

Or add the dependency directly to your `Cargo.toml` file.

~~~~ toml
[dependencies]
sheetkit = { version = "1.2.0" }
~~~~

Enable the `encryption` feature flag if you need password-protected `.xlsx`
files.

~~~~ bash
cargo add sheetkit --features encryption
~~~~

[View on crates.io]

[View on crates.io]: https://crates.io/crates/sheetkit

### Node.js library

Install `@sheetkit/node` with your package manager.

~~~~ bash
# npm
npm install @sheetkit/node

# yarn
yarn add @sheetkit/node

# pnpm
pnpm add @sheetkit/node
~~~~

SheetKit requires Node.js 24 or later. Prebuilt binaries ship for common
platforms, so you only need a Rust toolchain when building from source or
targeting an unsupported platform.

[View on npm]

[View on npm]: https://www.npmjs.com/package/@sheetkit/node

### Browser (WebAssembly)

Install `@sheetkit/browser` to run SheetKit in web pages and module Web Workers
on top of WebAssembly.

~~~~ bash
npm install @sheetkit/browser
~~~~

See the [Browser and Web Workers guide](./guide/browser.md) for bundler setup,
in-memory file helpers, and Web Worker examples.

### Deno and Bun

Because `@sheetkit/node` uses [napi-rs], it also runs in JavaScript runtimes
that support Node-API.

**Deno**

Deno supports napi-rs native addons when you grant the [`--allow-ffi`]
permission. Import `@sheetkit/node` using an `npm:` specifier (or map it in
`deno.json`), then run your script with `--allow-ffi`.

~~~~ bash
deno run --allow-ffi main.ts
~~~~

Save the following script as `main.ts` to verify the Deno setup.

~~~~ typescript
import { Workbook } from "npm:@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Hello from Deno");
await wb.save("output.xlsx");
~~~~

**Bun**

Bun supports [Node-API natively]. Install `@sheetkit/node` the same way as in
Node.js.

~~~~ bash
bun add @sheetkit/node
~~~~

Create a workbook in Bun with the same TypeScript API.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Hello from Bun");
await wb.save("output.xlsx");
~~~~

[napi-rs]: https://napi.rs/
[`--allow-ffi`]: https://docs.deno.com/runtime/fundamentals/security/#ffi-(foreign-function-interface)
[Node-API natively]: https://bun.com/docs/runtime/node-api

### CLI tool

Install the command-line tool to inspect sheets, read cells, and convert
workbooks to CSV.

~~~~ bash
cargo install sheetkit --features cli
~~~~

See the [CLI Guide](./guide/cli.md) for available subcommands and flags.


Quick start
-----------

### Creating a workbook and writing cells

Create an empty workbook, populate typed cells, read a value back, and save the
result to disk.

**Rust**

In Rust, wrap values in `CellValue` and save with `wb.save`.

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Write different value types
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Name".into()))?;
    wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))?;
    wb.set_cell_value("Sheet1", "C1", CellValue::Bool(true))?;
    wb.set_cell_value("Sheet1", "D1", CellValue::Empty)?;

    // Read a cell value
    let val = wb.get_cell_value("Sheet1", "A1")?;
    println!("A1 = {:?}", val); // CellValue::String("Name")

    // Save to file
    wb.save("output.xlsx")?;
    Ok(())
}
~~~~

**TypeScript**

In TypeScript, pass native JavaScript primitives directly and `await` the
asynchronous `save` call.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Write different value types
wb.setCellValue("Sheet1", "A1", "Name");
wb.setCellValue("Sheet1", "B1", 42);
wb.setCellValue("Sheet1", "C1", true);
wb.setCellValue("Sheet1", "D1", null); // Clear cell to empty

// Read a cell value
const val = wb.getCellValue("Sheet1", "A1");
console.log("A1 =", val); // "Name"

// Save to file
await wb.save("output.xlsx");
~~~~

### Opening an existing file

Open an existing `.xlsx` file, list its sheet names, and read cell `A1` from
the first sheet.

**Rust**

Open the workbook with `Workbook::open` and pass the first sheet name to
`get_cell_value`.

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("input.xlsx")?;

    // List all sheet names
    let names = wb.sheet_names();
    println!("Sheets: {:?}", names);

    // Read a cell from the first sheet
    let val = wb.get_cell_value(&names[0], "A1")?;
    println!("A1 = {:?}", val);

    Ok(())
}
~~~~

**TypeScript**

Await `Workbook.open`, then read `wb.sheetNames` and call `getCellValue`.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("input.xlsx");

// List all sheet names
console.log("Sheets:", wb.sheetNames);

// Read a cell from the first sheet
const val = wb.getCellValue(wb.sheetNames[0], "A1");
console.log("A1 =", val);
~~~~


Core concepts
-------------

### CellValue types

SheetKit uses a typed cell value model. Each cell holds one of seven value
types:

| Type    | Rust                                  | TypeScript                                            |
| ------- | ------------------------------------- | ----------------------------------------------------- |
| String  | `CellValue::String(String)`           | `string`                                              |
| Number  | `CellValue::Number(f64)`              | `number`                                              |
| Bool    | `CellValue::Bool(bool)`               | `boolean`                                             |
| Empty   | `CellValue::Empty`                    | `null`                                                |
| Date    | `CellValue::Date(f64)`                | `DateValue` (reads) / `DateValueInput` (writes)       |
| Formula | `CellValue::Formula { expr, result }` | `FormulaValue` (reads) / `FormulaValueInput` (writes) |
| Error   | `CellValue::Error(String)`            | `string` *(read-only)*                                |

In TypeScript, formula cells return different shapes depending on the read API:

 -  `getCellValue` returns a `FormulaValue` object containing the expression
    and cached result.
 -  `getRows` attaches a `formula` field to formula cells.
 -  `SheetData` returns the formula expression as the cell value.
 -  `getRowsRaw` stores the formula expression in `cellStringValues`.
 -  Write APIs accept `FormulaValueInput`.

See [Cell Operations](./api-reference/cell.md) for the full type definitions.

### Date values

Dates are stored as Excel serial numbers. Serial `1` represents `1900-01-01`,
and serial `61` represents `1900-03-01` (matching Excel's 1900 leap-year bug,
where serial `60` is the nonexistent `1900-02-29`).

A date-time serial adds the fraction of the day since midnight (`0.5` at noon)
to the whole-day serial. Dates before the epoch produce negative values (for
example, `1899-12-30T12:00:00` is `-0.5`), though reverse date conversion
rejects serials below `1`.

Calling `set_cell_value` / `setCellValue` with a plain date value automatically
applies a default date number format, unless the cell already has a date or time
format.

**Rust**

Write a date cell using `CellValue::Date`.

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();

// Excel serial 45292 = 2024-01-01
wb.set_cell_value("Sheet1", "A1", CellValue::Date(45292.0))?;
~~~~

**TypeScript**

Write a date cell by passing an object with `type: "date"` and a `serial`
number.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Excel serial 45292 = 2024-01-01
wb.setCellValue("Sheet1", "A1", { type: "date", serial: 45292 });
~~~~

In TypeScript, every `DateValue` returned on read (from `getCellValue`,
`evaluateFormula`, `SheetData`, and `toJSON`) includes three properties:

 -  `type`: Always `'date'`.
 -  `serial`: The numeric Excel serial value.
 -  `iso`: An ISO-8601 string (such as `"2024-01-01"`, `"2024-01-01T12:00:00"`,
    or `"+10000-01-01"` through `"+262142-12-31"`), or `null` when conversion
    fails.

The `iso` field is `null` for non-finite serials, serials below `1` or at
`95051806` and above, and values whose rounded time reaches `24:00:00`. Write
APIs accept `DateValueInput`, where `iso` is optional and ignored. Malformed
cell contents can still fail the read before conversion runs. See
[DateValue (TypeScript)](./api-reference/cell.md#datevalue-typescript).

### Cell references

Cell references use A1-style notation, combining a column letter with a 1-based
row number:

 -  `"A1"`: column A, row 1.
 -  `"B2"`: column B, row 2.
 -  `"AA100"`: column AA (column 27), row 100.

### Sheet names

Sheet names are case-sensitive strings in API calls, while formulas match them
in any letter case. A new workbook starts with a single sheet named `"Sheet1"`.

### 1-based vs 0-based indexing

SheetKit uses 1-based indexing for rows and columns, and 0-based indexing for
sheets:

 -  **Rows**: 1-based (row 1 is the first row).
 -  **Column numbers**: 1-based (column 1 is `"A"`).
 -  **Sheet indices**: 0-based (the first sheet has index `0`).

### Style system

Styles follow a register-then-apply pattern:

1.  Define a `Style` struct or object with font, fill, border, alignment, and
    number format options.
2.  Register it with `add_style` / `addStyle` to receive a numeric style ID.
3.  Apply that style ID to cells, rows, or columns.

Style deduplication is automatic. Registering two identical styles returns the
same ID.


Working with styles
-------------------

Register a reusable style once and apply its ID to target cells. Reusing style
IDs keeps `styles.xml` compact and avoids duplicate style records.

**Rust**

Define a `Style` struct, register it with `add_style`, and apply the returned
ID to cell `A1`.

~~~~ rust
use sheetkit::{
    CellValue, FillStyle, FontStyle, PatternType, Style, StyleColor, Workbook,
};

let mut wb = Workbook::new();
wb.set_cell_value("Sheet1", "A1", CellValue::String("Styled".into()))?;

let style_id = wb.add_style(&Style {
    font: Some(FontStyle {
        bold: true,
        size: Some(14.0),
        color: Some(StyleColor::Rgb("#FFFFFF".into())),
        ..Default::default()
    }),
    fill: Some(FillStyle {
        pattern: PatternType::Solid,
        fg_color: Some(StyleColor::Rgb("#4472C4".into())),
        bg_color: None,
        gradient: None,
    }),
    ..Default::default()
})?;

wb.set_cell_style("Sheet1", "A1", style_id)?;
wb.save("styled.xlsx")?;
~~~~

**TypeScript**

Register the style object with `addStyle`, apply it with `setCellStyle`, and
await `save`.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Styled");

const styleId = wb.addStyle({
  font: { bold: true, size: 14, color: "#FFFFFF" },
  fill: { pattern: "solid", fgColor: "#4472C4" },
});

wb.setCellStyle("Sheet1", "A1", styleId);
await wb.save("styled.xlsx");
~~~~


Working with charts
-------------------

Add a chart by specifying the anchor range (top-left and bottom-right cells),
chart type, and data series. Anchor cells place the chart on the sheet, while
`categories` and `values` select the plotted data. Keep category and value
ranges aligned so the chart renders as expected.

**Rust**

Populate sample revenue rows and attach a column chart anchored from `D1` to
`K15`.

~~~~ rust
use sheetkit::{CellValue, ChartConfig, ChartSeries, ChartType, Workbook};

let mut wb = Workbook::new();

// Prepare data
wb.set_cell_value("Sheet1", "A1", CellValue::String("Q1".into()))?;
wb.set_cell_value("Sheet1", "A2", CellValue::String("Q2".into()))?;
wb.set_cell_value("Sheet1", "A3", CellValue::String("Q3".into()))?;
wb.set_cell_value("Sheet1", "B1", CellValue::Number(1500.0))?;
wb.set_cell_value("Sheet1", "B2", CellValue::Number(2300.0))?;
wb.set_cell_value("Sheet1", "B3", CellValue::Number(1800.0))?;

// Add a column chart
wb.add_chart(
    "Sheet1",
    "D1",   // top-left anchor
    "K15",  // bottom-right anchor
    &ChartConfig {
        chart_type: ChartType::Col,
        title: Some("Quarterly Revenue".into()),
        series: vec![ChartSeries {
            name: "Revenue".into(),
            categories: "Sheet1!$A$1:$A$3".into(),
            values: "Sheet1!$B$1:$B$3".into(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: true,
        view_3d: None,
    },
)?;

wb.save("chart.xlsx")?;
~~~~

**TypeScript**

Create the same revenue series and column chart in TypeScript.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Prepare data
wb.setCellValue("Sheet1", "A1", "Q1");
wb.setCellValue("Sheet1", "A2", "Q2");
wb.setCellValue("Sheet1", "A3", "Q3");
wb.setCellValue("Sheet1", "B1", 1500);
wb.setCellValue("Sheet1", "B2", 2300);
wb.setCellValue("Sheet1", "B3", 1800);

// Add a column chart
wb.addChart("Sheet1", "D1", "K15", {
  chartType: "col",
  title: "Quarterly Revenue",
  series: [
    {
      name: "Revenue",
      categories: "Sheet1!$A$1:$A$3",
      values: "Sheet1!$B$1:$B$3",
    },
  ],
  showLegend: true,
});

await wb.save("chart.xlsx");
~~~~


StreamWriter for large files
----------------------------

`StreamWriter` writes completed row XML to a temporary file instead of keeping
all rows in memory. It buffers only the active row and keeps sheet metadata
(such as column settings and merged ranges) in memory. Each `write_row()` call
serializes a row as XML and appends it to the temporary file; on save, SheetKit
streams that file directly into the ZIP archive.

Write rows in ascending order, and set column widths before writing any rows.
After `apply_stream_writer`, you cannot read cell values directly from the
streamed sheet; save the workbook and reopen it to read the data.

Use this pattern for batch exports, ETL jobs, and pipelines that generate rows
incrementally.

**Rust**

Stream 10,000 rows into `LargeSheet` and apply the writer before saving.

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
let mut sw = wb.new_stream_writer("LargeSheet")?;

// Set column widths
sw.set_col_width(1, 20.0)?;
sw.set_col_width(2, 15.0)?;

// Write header
sw.write_row(1, &[
    CellValue::String("Item".into()),
    CellValue::String("Value".into()),
])?;

// Write 10,000 data rows
for i in 2..=10_001 {
    sw.write_row(i, &[
        CellValue::String(format!("Item_{}", i - 1)),
        CellValue::Number(i as f64 * 1.5),
    ])?;
}

// Apply the stream writer output to the workbook
wb.apply_stream_writer(sw)?;
wb.save("large.xlsx")?;
~~~~

**TypeScript**

Run the same streaming write loop in TypeScript and await `save`.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const sw = wb.newStreamWriter("LargeSheet");

// Set column widths
sw.setColWidth(1, 20);
sw.setColWidth(2, 15);

// Write header
sw.writeRow(1, ["Item", "Value"]);

// Write 10,000 data rows
for (let i = 2; i <= 10_001; i++) {
  sw.writeRow(i, [`Item_${i - 1}`, i * 1.5]);
}

// Apply the stream writer output to the workbook
wb.applyStreamWriter(sw);
await wb.save("large.xlsx");
~~~~


Working with encrypted files
----------------------------

SheetKit reads and writes password-protected `.xlsx` files. Enable the
`encryption` feature in Rust; Node.js bindings always include encryption
support.

File-level encryption protects the entire OOXML package, so the file cannot be
opened without the password. Plan password management and recovery workflows
before adopting encrypted exports in production.

**Rust**

Save a workbook with `save_with_password` and reopen it with
`open_with_password`.

~~~~ rust
use sheetkit::Workbook;

// Save with password
let wb = Workbook::new();
wb.save_with_password("encrypted.xlsx", "secret")?;

// Open with password
let wb2 = Workbook::open_with_password("encrypted.xlsx", "secret")?;
~~~~

**TypeScript**

Await both `saveWithPassword` and `Workbook.openWithPassword` (synchronous
`*Sync` counterparts are also available).

~~~~ typescript
import { Workbook } from "@sheetkit/node";

// Save with password
const wb = new Workbook();
await wb.saveWithPassword("encrypted.xlsx", "secret");

// Open with password
const wb2 = await Workbook.openWithPassword("encrypted.xlsx", "secret");
~~~~


Next steps
----------

Explore the rest of the documentation for detailed API references and design
notes:

 -  [API Reference](./api-reference/index.md): Method signatures, options, and
    error types for Rust and TypeScript.
 -  [Architecture](./architecture.md): Internal crate layout, XML parsing, and
    memory model.
 -  [Contributing](./contributing.md): Local build setup, test suites, and pull
    request checks.
