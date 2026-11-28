# Getting Started with SheetKit

SheetKit is a high-performance SpreadsheetML library for Rust and TypeScript.
The Rust core handles all Excel (.xlsx) processing, and napi-rs bindings bring the same performance to TypeScript with minimal overhead.

## Why SheetKit?

- **Native Performance**: Rust core with low-overhead Node.js bindings for large spreadsheets
- **Low FFI Overhead**: Raw buffer transfer between Node.js and Rust reduces boundary overhead
- **Type Safe**: Strongly typed APIs for both Rust and TypeScript
- **Feature Coverage**: 110+ formula functions, 43 chart types, and streaming writer support

## Installation

### Rust Library

Add SheetKit using `cargo add` (recommended):

```bash
cargo add sheetkit
```

Or manually add to your `Cargo.toml`:

```toml
[dependencies]
sheetkit = { version = "1.0.1" }
```

For encryption support:

```bash
cargo add sheetkit --features encryption
```

[View on crates.io](https://crates.io/crates/sheetkit)

### Node.js Library

Install via your preferred package manager:

```bash
# npm
npm install @sheetkit/node

# yarn
yarn add @sheetkit/node

# pnpm
pnpm add @sheetkit/node
```

Requires Node.js 24 or later.

Note: Prebuilt binaries are provided for common platforms. A Rust toolchain is needed only when building from source or when a prebuilt binary is unavailable.

[View on npm](https://www.npmjs.com/package/@sheetkit/node)

### Deno / Bun

SheetKit's Node.js bindings use [napi-rs](https://napi.rs/), which is compatible with other JavaScript runtimes that support Node-API. You can use the same `@sheetkit/node` package in Deno and Bun.

**Deno**

Deno supports napi-rs native addons via the [`--allow-ffi`](https://docs.deno.com/runtime/fundamentals/security/#ffi-(foreign-function-interface)) permission flag. Install the package with `npm:` specifier or add it to your import map, then run with the FFI permission enabled:

```bash
deno run --allow-ffi main.ts
```

```typescript
import { Workbook } from "npm:@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Hello from Deno");
await wb.save("output.xlsx");
```

**Bun**

Bun supports [Node-API natively](https://bun.com/docs/runtime/node-api). Install and use the package just like in Node.js:

```bash
bun add @sheetkit/node
```

```typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Hello from Bun");
await wb.save("output.xlsx");
```

### CLI Tool

For command-line operations (sheet inspection, data conversion, etc.):

```bash
cargo install sheetkit --features cli
```

See the [CLI Guide](./guide/cli.md) for usage examples.

## Quick Start

### Creating a Workbook and Writing Cells

**Rust**

```rust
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
```

**TypeScript**

```typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Write different value types
wb.setCellValue("Sheet1", "A1", "Name");
wb.setCellValue("Sheet1", "B1", 42);
wb.setCellValue("Sheet1", "C1", true);
wb.setCellValue("Sheet1", "D1", null); // clear/empty

// Read a cell value
const val = wb.getCellValue("Sheet1", "A1");
console.log("A1 =", val); // "Name"

// Save to file
await wb.save("output.xlsx");
```

### Opening an Existing File

**Rust**

```rust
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
```

**TypeScript**

```typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("input.xlsx");

// List all sheet names
console.log("Sheets:", wb.sheetNames);

// Read a cell from the first sheet
const val = wb.getCellValue(wb.sheetNames[0], "A1");
console.log("A1 =", val);
```

## Core Concepts

### CellValue Types

SheetKit uses a typed cell value model. Every cell holds one of these variants:

| Type    | Rust                                            | TypeScript               |
| ------- | ----------------------------------------------- | ------------------------ |
| String  | `CellValue::String(String)`                     | `string`                 |
| Number  | `CellValue::Number(f64)`                        | `number`                 |
| Bool    | `CellValue::Bool(bool)`                         | `boolean`                |
| Empty   | `CellValue::Empty`                              | `null`                   |
| Date    | `CellValue::Date(f64)`                          | `DateValue` (`{ type: 'date', serial: number, iso: string \| null }`; writes accept `DateValueInput` with optional `iso?: string \| null`) |
| Formula | `CellValue::Formula { expr, result }`           | `FormulaValue` from `getCellValue` (`getRows` adds `formula`; `SheetData` returns the expression as the cell value; `getRowsRaw` stores it in `cellStringValues`; writes accept `FormulaValueInput`) |
| Error   | `CellValue::Error(String)`                      | *(read-only)*            |

### Date Values

Dates are stored as Excel serial numbers, where serial 1 is 1900-01-01 and serial 61 is 1900-03-01 (accounting for Excel's 1900 leap-year bug, where serial 60 is the nonexistent 1900-02-29). A date-time serial is the date's whole-day serial plus the fraction of the day since midnight (0.5 at noon). For dates before the epoch, the result can be negative: `1899-12-30T12:00:00` becomes `-0.5`. The reverse date conversion rejects serials below 1.

`set_cell_value` / `setCellValue` automatically applies a date format when writing a plain date value.

**Rust**

```rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();

// Excel serial 45292 = 2024-01-01
wb.set_cell_value("Sheet1", "A1", CellValue::Date(45292.0))?;
```

**TypeScript**

```typescript
const wb = new Workbook();

// Excel serial 45292 = 2024-01-01
wb.setCellValue("Sheet1", "A1", { type: "date", serial: 45292 });
```

Every `DateValue` returned on read (native results such as `getCellValue` and `evaluateFormula`, as well as `SheetData` and `toJSON`) has `type: 'date'`, `serial: number`, and an own `iso: string | null` property. Both native reads and `SheetData`/`toJSON` produce the same `iso` strings (such as `"2024-01-01"`, `"2024-01-01T12:00:00"`, or `"+10000-01-01"` through `"+262142-12-31"`), and return `iso: null` when conversion fails (non-finite serials, serials below `1`, serials at `95051806` and above, or when the rounded time reaches `24:00:00`). Write APIs accept `DateValueInput` where `iso` is optional and ignored. Invalid stored cell values can fail the read before this conversion. See [DateValue (TypeScript)](./api-reference/cell.md#datevalue-typescript).

### Cell References

Cell references use A1-style notation: a column letter followed by a 1-based row number.

- `"A1"` -- column A, row 1
- `"B2"` -- column B, row 2
- `"AA100"` -- column AA (27th column), row 100

### Sheet Names

Sheet names are case-sensitive strings. A new workbook starts with a single sheet named `"Sheet1"`.

### 1-Based vs 0-Based Indexing

- **Rows**: 1-based (row 1 is the first row)
- **Column numbers**: 1-based (column 1 = "A")
- **Sheet indices**: 0-based (the first sheet has index 0)

### Style System

Styles follow a register-then-apply pattern:

1. Define a `Style` struct/object with font, fill, border, alignment, and number format options.
2. Register it with `add_style` / `addStyle` to get a numeric style ID.
3. Apply the style ID to cells, rows, or columns.

Style deduplication is automatic. Registering two identical styles returns the same ID.

## Working with Styles

The example below uses a reusable style definition, registers it once, and applies the returned style ID to target cells. This pattern keeps style records compact and avoids duplicated style entries in `styles.xml`.

**Rust**

```rust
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
    }),
    ..Default::default()
})?;

wb.set_cell_style("Sheet1", "A1", style_id)?;
wb.save("styled.xlsx")?;
```

**TypeScript**

```typescript
const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Styled");

const styleId = wb.addStyle({
  font: { bold: true, size: 14, color: "#FFFFFF" },
  fill: { pattern: "solid", fgColor: "#4472C4" },
});

wb.setCellStyle("Sheet1", "A1", styleId);
await wb.save("styled.xlsx");
```

## Working with Charts

Add a chart by specifying the anchor range (top-left and bottom-right cells), chart type, and data series.
Anchor cells control where the chart is placed on the sheet, while `categories` and `values` control which data is plotted. Keep category and value ranges aligned to avoid misleading chart output.

**Rust**

```rust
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
```

**TypeScript**

```typescript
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
```

## StreamWriter for Large Files

`StreamWriter` spools completed row XML to a temporary file instead of keeping all rows in memory; it buffers the current row and keeps sheet metadata such as column settings and merged ranges in memory. Each `write_row()` call serializes the row as XML and writes it through a buffer to the temporary file. When saved, the row data is streamed from the temp file directly into the ZIP archive.

Rows must be written in ascending order, and column widths must be set before writing any rows. After `apply_stream_writer`, cell values in the streamed sheet cannot be read directly -- save the workbook and reopen it to read the data.

Use this pattern for batch exports, ETL jobs, and other pipelines that produce row data incrementally.

**Rust**

```rust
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
```

**TypeScript**

```typescript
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
```

## Working with Encrypted Files

SheetKit can read and write password-protected .xlsx files. Enable the `encryption` feature in Rust; Node.js bindings always include encryption support.
This is file-level encryption for OOXML packages, so the file cannot be opened without the password. In production, plan password management and recovery workflows before enabling encrypted export/import paths.

**Rust**

```rust
use sheetkit::Workbook;

// Save with password
let wb = Workbook::new();
wb.save_with_password("encrypted.xlsx", "secret")?;

// Open with password
let wb2 = Workbook::open_with_password("encrypted.xlsx", "secret")?;
```

**TypeScript**

```typescript
import { Workbook } from "@sheetkit/node";

// Save with password
const wb = new Workbook();
wb.saveWithPassword("encrypted.xlsx", "secret");

// Open with password
const wb2 = Workbook.openWithPasswordSync("encrypted.xlsx", "secret");
```

## Next Steps

- [API Reference](./api-reference/index.md) -- Full documentation for every method and type.
- [Architecture](./architecture.md) -- Internal design and crate structure.
- [Contributing](./contributing.md) -- Development setup and contribution guidelines.
