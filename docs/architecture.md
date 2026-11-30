# SheetKit Architecture

## Overview

SheetKit is a high-performance SpreadsheetML library for Rust and TypeScript, designed for reading and writing Excel (.xlsx) files. The .xlsx format is OOXML (Office Open XML), which is a ZIP archive containing XML parts. SheetKit reads the ZIP, deserializes each XML part into typed Rust structs, exposes a high-level API for manipulation, and serializes everything back into a valid .xlsx file on save.

## Crate Structure

```mermaid
flowchart TD
  workspace["SheetKit Workspace"]
  workspace --> crates["crates/"]
  crates --> xml["sheetkit-xml<br/>XML schema types (serde-based)"]
  crates --> core["sheetkit-core<br/>Business logic"]
  crates --> facade["sheetkit<br/>Public facade (re-exports)"]
  workspace --> packages["packages/"]
  packages --> node["sheetkit<br/>Node.js bindings (napi-rs)"]
  packages --> wasmpkg["wasm<br/>WebAssembly build of the binding"]
  packages --> browserpkg["browser<br/>Browser package (shared wrapper)"]
```

### sheetkit-xml

Low-level XML data structures mapping to OOXML schemas. Each file corresponds to a major OOXML part:

| File | OOXML Part |
| --- | --- |
| `worksheet.rs` | Worksheet (sheet data, merge cells, conditional formatting, validations) |
| `shared_strings.rs` | SharedStrings (SST) |
| `styles.rs` | Stylesheet (fonts, fills, borders, number formats, XF records, DXF records) |
| `workbook.rs` | Workbook (sheets, defined names, calc properties, pivot caches) |
| `content_types.rs` | `[Content_Types].xml` |
| `relationships.rs` | `.rels` relationship files |
| `chart.rs` | Chart definitions (DrawingML charts) |
| `drawing.rs` | DrawingML (anchors, shapes, image references) |
| `comments.rs` | Comment data and authors |
| `doc_props.rs` | Core, App, and Custom document properties |
| `pivot_table.rs` | Pivot table definitions |
| `pivot_cache.rs` | Pivot cache definitions and records |
| `namespaces.rs` | OOXML namespace constants |

All types use `serde::Deserialize` and `serde::Serialize` derive macros with `quick-xml` attributes for XML element/attribute mapping.

### sheetkit-core

All business logic lives here. The central type is `Workbook` in `workbook.rs`, which owns the deserialized XML state and provides the public API.

**Core modules:**

| Module | Responsibility |
| --- | --- |
| `workbook.rs` | Opens ZIP, deserializes XML parts, manages mutable state, serializes and saves |
| `cell.rs` | `CellValue` enum (String, Number, Bool, Empty, Date, Formula, Error), public Rust date serial conversions (`jiff::civil::Date`/`DateTime` boundary over SheetKit's `date_serial.rs` arithmetic) |
| `sst.rs` | Shared Strings Table runtime with HashMap for O(1) string deduplication |
| `sheet.rs` | Sheet management: create, delete, rename, copy, set active, freeze/split panes, sheet properties, sheet protection |
| `row.rs` | Row operations: insert, delete, duplicate, set height, visibility, outline level, row style, iterators |
| `col.rs` | Column operations: set width, visibility, insert, delete, outline level, column style |
| `style.rs` | Style system: font, fill, border, alignment, number format, cell protection. StyleBuilder API with automatic XF deduplication |
| `conditional.rs` | Conditional formatting: 17 rule types (cell value, color scale, data bar, top/bottom, above/below average, duplicates, blanks, errors, text matching, etc.) using DXF records |
| `chart.rs` | Chart creation for 43 chart types (bar, line, pie, area, scatter, radar, stock, surface, doughnut, combo, 3D variants). Manages DrawingML anchors and relationships |
| `image.rs` | Image embedding (11 formats: PNG, JPEG, GIF, BMP, ICO, TIFF, SVG, EMF, EMZ, WMF, WMZ) with two-cell anchors in DrawingML |
| `validation.rs` | Data validation rules (dropdown, whole number, decimal, text length, date, time, custom formula) |
| `comment.rs` | Cell comments using VML drawing format |
| `table.rs` | Table and auto-filter support |
| `hyperlink.rs` | Hyperlinks: external and email use worksheet .rels, internal (sheet-to-sheet) use location attribute only |
| `merge.rs` | Merge and unmerge cell ranges |
| `doc_props.rs` | Core (dc:, dcterms:, cp:), App, and Custom document properties. DC namespace requires manual quick-xml Writer/Reader |
| `protection.rs` | Workbook-level protection with legacy password hash |
| `page_layout.rs` | Page margins, page setup, print options, header/footer |
| `defined_names.rs` | Named ranges (workbook-scoped and sheet-scoped) |
| `pivot.rs` | Pivot tables: cache definition, cache records, table definition, workbook pivot cache collection |
| `stream.rs` | StreamWriter: forward-only XML writer for generating large files without holding the full sheet in memory. Supports SST merging, freeze panes, row options, column style/visibility/outline |
| `error.rs` | Error types using thiserror |

**Formula subsystem** (`formula/`):

| File | Responsibility |
| --- | --- |
| `parser.rs` | Formula parser producing an AST. nom combinators read literals, references, and function names; nested expressions are kept on explicit heap stacks, so parsing does not recurse on the native stack. Handles operator precedence, cell references, range references, function calls, string/number/boolean literals |
| `ast.rs` | AST node types (BinaryOp, UnaryOp, FunctionCall, CellRef, RangeRef, Literal, etc.) |
| `eval.rs` | Formula evaluator. Uses `CellDataProvider` trait for workbook data access; `CellSnapshot` (HashMap) is a standalone provider. `calculate_all()` builds a dependency graph and uses Kahn's algorithm for topological sort |
| `functions/mod.rs` | Function dispatch table mapping function names to implementations |
| `functions/math.rs` | Math functions (SUM, AVERAGE, ABS, ROUND, etc.) |
| `functions/statistical.rs` | Statistical functions (COUNT, COUNTA, MAX, MIN, STDEV, etc.) |
| `functions/text.rs` | Text functions (CONCATENATE, LEFT, RIGHT, MID, LEN, TRIM, etc.) |
| `functions/logical.rs` | Logical functions (IF, AND, OR, NOT, IFERROR, etc.) |
| `functions/information.rs` | Information functions (ISBLANK, ISERROR, ISNUMBER, TYPE, etc.) |
| `functions/date_time.rs` | Date/time functions (DATE, TODAY, NOW, YEAR, MONTH, DAY, etc.) |
| `functions/lookup.rs` | Lookup functions (VLOOKUP, HLOOKUP, INDEX, MATCH, etc.) |

**Utilities** (`utils/`):

| File | Responsibility |
| --- | --- |
| `cell_ref.rs` | Cell reference parsing: "A1" to (row, col), column letter conversion, range parsing |
| `constants.rs` | Shared constants |

### sheetkit (facade)

Thin re-export crate. Its `lib.rs` contains `pub use sheetkit_core::*;` so that end users depend on `sheetkit` and get the full public API.

### sheetkit-node (packages/sheetkit)

Node.js bindings via napi-rs (v3, no compat-mode).

- `src/lib.rs` -- Single file containing all bindings. The `#[napi]` `Workbook` class wraps `sheetkit_core::workbook::Workbook` in an `inner` field. Methods delegate to `inner` and convert between Rust types and napi-compatible types.
- `#[napi(object)]` structs define JS-friendly data transfer types (e.g., `JsStyle`, `JsChartConfig`, `JsPivotTableOption`).
- `Either` enums from napi v3 handle polymorphic values (e.g., cell values that can be string, number, or boolean).
- `binding.js` / `binding.d.ts` -- Generated by `napi build --esm`. Low-level native addon exports.
- `index.ts` -- TypeScript source providing the public `Workbook` wrapper class that delegates to the native binding. Also re-exports all types.
- `buffer-codec.ts` -- Binary buffer decoder for efficient row data transfer from Rust to JS.
- `sheet-data.ts` -- `SheetData` class for lazy, zero-copy access to sheet cell data from a binary buffer.
- `open-options.ts` -- Converts the public open options into the binding's form.
- `platform.ts` -- The platform seam: every runtime-specific call the wrapper makes (UTF-8 measuring and decoding, zero-copy byte views, proxy detection, assertions) goes through this module. The Node.js implementation uses `Buffer`, `node:buffer`, `node:util/types`, and `node:assert`.
- Generated `.js` and `.d.ts` files are gitignored; tsdown handles both transpilation and declaration generation.

### Browser packages (packages/wasm, packages/browser)

The browser build reuses both halves of `@sheetkit/node` instead of adding a second binding. Three npm packages come out of one Rust binding crate and one set of wrapper sources:

```mermaid
flowchart LR
  crate["packages/sheetkit/src<br/>binding crate sheetkit-node"]
  wrapper["packages/sheetkit<br/>index.ts, buffer-codec.ts,<br/>sheet-data.ts, open-options.ts"]
  crate -->|"napi build"| native["native addon<br/>binding.js, binding.d.ts"]
  crate -->|"cargo build --target wasm32-wasip1"| wasm["@sheetkit/wasm<br/>sheetkit.wasm, emnapi loader"]
  wrapper -->|"with platform.ts (Node.js)"| node["@sheetkit/node"]
  native --> node
  wrapper -->|"copied, with src/platform.ts (web)"| browser["@sheetkit/browser"]
  wasm --> browser
```

- **`@sheetkit/wasm`** -- `scripts/build-wasm.ts` builds the `sheetkit-node` crate in release mode for `wasm32-wasip1`, linking emnapi's threadless WASI archive, and copies the result to `dist/sheetkit.wasm`. It writes `dist/binding.d.ts` from the native `binding.d.ts` with `Buffer` replaced by `Uint8Array`. `loader.ts` (`instantiate`) compiles the module, gives it a 64 MiB linear memory that can grow to 4 GiB, a WASI environment over the given file system (a new in-memory one by default), and the host's time zone as `TZ`, and instantiates it through emnapi with no worker threads. `open-flags.ts` translates the open flags that WASI passes to `openSync` into the values the file system takes, and `override.ts` builds the view of the file system that carries the translated `openSync`. `guard.ts` holds the trap latch and wraps every constructor, method, accessor, and static: after a trap, every later call throws. The loader also gates the entry points emnapi reaches on its own, the module's function table, its exports, and the callbacks emnapi schedules, so finalizers do not enter a trapped module, and a trap inside one latches. `guard.ts` also replaces the promise-returning methods with ones that call the synchronous variants, because the module has one thread. The package entry loads a default instance with top-level `await`; `configure` sets its options beforehand and `files` exposes its file system. Because `dist/binding.d.ts` comes from the `binding.d.ts` that `napi build` regenerates, `@sheetkit/wasm` dev-depends on `@sheetkit/node`, and `pnpm -r build` builds `@sheetkit/node`, `@sheetkit/wasm`, `@sheetkit/browser`, and then `examples/web`.
- **`@sheetkit/browser`** -- `scripts/copy-wrapper.ts` copies `index.ts`, `buffer-codec.ts`, `sheet-data.ts`, and `open-options.ts` from `packages/sheetkit` into `src/` and points their `./binding.js` imports at `@sheetkit/wasm`. `src/platform.ts` implements the platform seam with web APIs (`TextDecoder`, `Uint8Array`); its `isProxy` always returns false, because a browser cannot detect a proxy. The entry re-exports the wrapper and `files`. API parity is checked by compiling `packages/sheetkit/__test__/declarations/consumer.ts` against the browser declarations (`typecheck:declarations`).

`sheetkit-core` compiles for `wasm32-wasip1`, but `std::env::temp_dir` panics on that target, so anything that spools to a temporary file would trap. The binding calls `tempfile::env::override_temp_dir` with `TMPDIR` (or `/tmp`) once at module load; a Rust program that targets WASI directly has to make the same call before its first operation that spools.

On WebAssembly, native recursion runs on the JavaScript engine's call stack, which the module cannot size. The formula parser and operator-chain evaluation are iterative on every target, and on `target_family = "wasm"` the evaluator also sums a weight for each recursive frame it enters (`NATIVE_RECURSION_LIMIT` in `formula/eval.rs`, 2,600) and fails with a `nesting_depth` resource-limit error instead of exhausting the stack. See [Known Limitations](./guide/known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).

## Key Design Decisions

### XML Processing

Most XML parts are handled by `serde` derive macros with `quick-xml`. However, some OOXML parts use namespace prefixes that serde cannot handle correctly:

- **DC namespace** (`dc:`, `dcterms:`, `cp:` in core properties) -- serialized and deserialized using manual quick-xml Writer/Reader.
- **vt: namespace** (variant types in custom properties) -- also handled manually.

The XML declaration `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` is prepended manually to each serialized XML part before writing to the ZIP.

### ZIP Archive Handling

The `zip` crate handles reading and writing .xlsx archives. All ZIP entries use `SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)`. On `open()`, every XML part is read into memory and deserialized. On `save()`, every part is re-serialized into a new ZIP archive in a same-directory temporary file, which is then renamed over the destination. The rename makes the replacement atomic, but the file and directory are flushed to storage only when `SaveOptions::durable` is set.

### SharedStrings (SST)

The shared strings table is optional in .xlsx files. If `sharedStrings.xml` is not present in the archive, `Sst::default()` is used. At runtime, the SST maintains a `HashMap<String, usize>` for O(1) deduplication: when a string cell value is set, the SST returns an existing index if the string is already present, or inserts it and returns the new index.

### Style Deduplication

When `add_style()` is called, the style components (font, fill, border, alignment, number format, protection) are each checked against existing records. If all components match an existing XF (cell format) record, that record's index is returned without creating a duplicate. This keeps the styles.xml compact.

### CellValue and Date Detection

`CellValue` is an enum with variants: `String`, `Number`, `Bool`, `Empty`, `Date`, `Formula`, `Error`.

On read, date-style promotion is enabled by default (`DateInterpretation::NumFmt` in Rust; `dateInterpretation: 'numFmt'` in Node.js): numeric cells (`t="n"` or untyped) are checked against the applied number format, and if the format ID falls within known date format ranges (built-in IDs 14-22 and 45-47) or the custom format string contains date/time patterns, the cell is returned as `CellValue::Date(serial_number)` instead of `CellValue::Number`. With `DateInterpretation::CellType` (`dateInterpretation: 'cellType'` in Node.js), numeric cells stay `CellValue::Number` regardless of number format and only `t="d"` cells are returned as `CellValue::Date`. SheetKit's own `date_serial.rs` module handles Excel serial number arithmetic; `jiff` civil types are used at the public Rust conversion boundary (`date_to_serial`, `datetime_to_serial`, `serial_to_date`, `serial_to_datetime`) and for system clock and time-zone handling.

### Formula System

The formula system has two independent parts:

1. **Parser**: Parses formula strings into an AST. nom combinators read literals, references, and function names, and nested parentheses and function calls are kept on explicit heap stacks instead of native recursion, so deep nesting does not grow the native stack. The parser handles Excel formula syntax including operator precedence, nested function calls, absolute/relative cell references, range references, and all literal types.

2. **Evaluator**: Walks the AST and computes results. The `CellDataProvider` trait abstracts workbook data access so the evaluator does not directly borrow the workbook. The workbook's provider reads each referenced cell on demand by binary search on the sorted rows and cells. `calculate_all()` keeps computed results in a separate map and writes them back after evaluation, so no copy of the whole workbook is made.

   `calculate_all()` evaluates every formula cell in the workbook in dependency order. It builds a directed graph of cell dependencies, performs a topological sort using Kahn's algorithm, and evaluates cells from leaves to roots. Circular references are detected and reported as errors.

### Conditional Formatting

Conditional formatting rules reference DXF (Differential Formatting) records in styles.xml rather than full XF records. DXF records contain only the formatting properties that differ from the cell's base style. SheetKit supports 17 rule types including cell value comparisons, color scales, data bars, top/bottom N, above/below average, duplicates, unique values, blanks, errors, text matching, and formula-based rules.

### Pivot Tables

A pivot table in OOXML consists of 4 interconnected parts:

1. **pivotTable definition** (`pivotTable{n}.xml`) -- field layout, row/column/data/page fields
2. **pivotCacheDefinition** (`pivotCacheDefinition{n}.xml`) -- source range, field definitions
3. **pivotCacheRecords** (`pivotCacheRecords{n}.xml`) -- cached source data
4. **Workbook pivot caches** -- collection in workbook.xml linking cache IDs to definitions

Each pivot table gets its own dedicated cache. The cache definition specifies the source data range, and the cache records store a snapshot of that data.

### StreamWriter

`StreamWriter` provides a forward-only API for generating large .xlsx files. `StreamWriter` spools completed row XML to a temporary file instead of keeping all rows in memory; it buffers the current row and keeps sheet metadata such as column settings and merged ranges in memory. Each `write_row()` call serializes the row as XML and writes it through a `BufWriter` to a temporary file. When the stream is applied to the workbook, the buffer is flushed and a `StreamedSheetData` handle (containing the temp file and pre-built XML fragments for `<sheetViews>`, `<cols>`, `<mergeCells>`) is stored in the workbook. On each save, the worksheet XML is composed by writing the header, streaming the recorded row bytes from the temp file into the ZIP entry, and appending the footer -- the full sheet XML never exists in memory at once.

Key design decisions:

- **Inline strings (`t="inlineStr"`)** are used instead of the shared string table (SST). This eliminates SST index remapping and allows each row to be serialized independently.
- **Temp file buffering**: rows are written through a userspace `BufWriter` to a temporary file created with `tempfile::tempfile()`. Dropping an unapplied writer closes the file; applying the writer flushes the buffer and transfers the file to the workbook, which reads it on each save.
- **Cell values cannot be read from streamed sheets before save.** The workbook stores an empty placeholder `WorksheetXml` for sheet management; the actual data is only in the temp file. Save and reopen to read cells.

Constraints:

- Rows must be written in ascending order (no random access).
- Column widths, styles, visibility, outline levels, and freeze panes must be set before writing any rows.
- Supports freeze panes, row options (height, visibility, outline), and column-level style/visibility/outline.

### napi Bindings Design

The Node.js bindings follow the `inner` field pattern: the napi `Workbook` class contains a `sheetkit_core::workbook::Workbook` as its `inner` field. Each napi method unwraps arguments from JS types, calls the corresponding method on `inner`, and converts the result back to a JS-compatible type.

napi v3 `Either` types are used for polymorphic values instead of `JsUnknown`, providing type safety on both the Rust and TypeScript sides.

### Trust Levels

Each `Workbook` holds one resolved set of limits for its trust level: open, encryption, VBA, save, stream, traversal, formula, output, and the skipped-event budget. Opening resolves it from `OpenOptions`: under `Trust::Trusted`, every open, encryption, and VBA limit left at its untrusted default becomes unlimited, while other explicit values are kept. `Workbook::new()` starts trusted. `set_trust` resolves the set again from the limits requested at open, so explicit values survive a raise. Operations read the set when they start, so lazy sheet loads and auxiliary parts loaded after a raise use the new limits. A resource-limit error records at creation whether its limit is an untrusted default that trust lifts; that flag drives the trust hint. See [Trust Levels](./guide/trust-levels.md).

### How worksheets are read

A worksheet part is read in one pass with quick-xml's low-level event reader. Rows and cells inside `sheetData` are turned into the typed model directly. Everything before `sheetData` is collected into a small head document and everything after it into a tail document, and both are parsed with quick-xml's serde deserializer, as are a few unusual cells (fallback cells) that the direct reader hands over as fragments. The direct reader implements XML 1.0 text and attribute normalization and the schema order Excel writes, in which `conditionalFormatting` follows `sheetData`.

XML 1.1 worksheets and worksheets with `conditionalFormatting` before `sheetData` take the serde path: `sheetData` is spooled to a temporary file and parsed as its own document, and the rest of the worksheet as another. Both paths produce the same model and the same parse errors, because the direct reader reproduces serde's handling of each element, attribute, and text run, and differential tests compare the two paths. The serde path differs in two ways: it is slower, and it needs a writable temporary directory. If the temporary file cannot be created or written, reading the worksheet fails with an I/O error. SheetKit 1.0 read these worksheets without a temporary file.

When a document has several faults, the direct reader reports them in document order, except that the elements before `sheetData` are parsed when `sheetData` starts, so a syntax error located there is found before an earlier value error. The serde path parses `sheetData` when it ends and the rest of the worksheet last, so it can report a different one of several faults. On that path, a typed-element budget error can also show a different observed value.

#### Skipped-event budget

quick-xml's serde deserializer buffers XML events it has to set aside, for example the children of an element that appear after one of its lists has started. SheetKit bounds that buffer per scope. A worksheet has two scopes: its `sheetData` (after row-limit filtering), and the rest of the worksheet with `sheetData` replaced by an empty element. The shared-strings part and every other typed part are one scope each.

Start and end tags and text runs count as events; blank text, comments, and processing instructions do not. Once the first item of a list field has been read in an element, every later child of that element that is not an item of that list is set aside until the element ends, and the buffer then shrinks back. A push onto a buffer that already holds the limit fails with `deserializer buffered 4194304 events, limit exceeded` (with the [trust hint](./guide/trust-levels.md#the-error-hint)). The limit is 4,194,304 events for untrusted workbooks and none for trusted ones.

Every reader path counts exactly this way, so the same document passes or fails the same way on the direct and serde paths. Because `sheetData` is its own scope, a worksheet with `conditionalFormatting` before a large `sheetData` now opens; a whole-document parse used to set aside every `sheetData` event.

### How worksheets are written

A save writes `sheetData` directly: each row and cell is formatted into a buffer that is flushed into the ZIP entry as it grows. Every other worksheet element is written through quick-xml's serializer, field by field, in schema order, and so are cells with rich inline text. The direct output is exactly what quick-xml's serializer writes for the same model, which differential tests and a fuzz target check byte for byte.

Characters are handled in one pass for `sheetData`: values are escaped, and characters XML 1.0 cannot carry are removed as they are written. The serialized markup of the other elements goes through the save-time character filter, as before. The part-size limit is checked as bytes are written, so an oversized worksheet stops at the limit. A part that outgrows the ZIP32 range under trusted limits is written again with ZIP64. The stream writer keeps its own row format.

### Encrypted packages

Encrypted saves and opens use one streaming implementation of Agile and Standard decryption and Agile encryption. A trusted save writes the unencrypted package to a spooled temporary file, encrypts it in 4 KiB segments into the destination's temporary file, writes the compound-file container around it, and then fills in the encryption info and HMAC. A trusted open decrypts into memory up to 256 MiB and into a temporary file above that. An Agile package's HMAC over the whole encrypted stream is verified before any of the plaintext is parsed. Untrusted workbooks use the same code with in-memory buffers under their finite limits.

### Formula range reads

A range read first charges the formula limits by the range's area: `operation_range_cells` per cell and one `CellValue` slot of `per_formula_read_bytes` per cell, empty cells included. It then asks the `CellDataProvider` for the occupied cells of the area through `occupied_cells`. The workbook's provider answers with binary searches over its sorted rows and cells. Small areas are walked cell by cell instead. The values go to a sink chosen by the function: a sparse view for criteria functions and lookups, a number list for `SUM`-like functions, a counter for `COUNT`, or the one cell a scalar position needs.

The provider contract guarantees that a position it does not list reads as empty and holds no formula, so skipping it has no effect a full walk would have, and the charges are made before any cell is read in both cases. Results and errors are therefore those of a full walk, which differential tests confirm against a dense reference implementation under several limit sets.

## Data Flow

### Reading an .xlsx file

```mermaid
flowchart TD
  file[".xlsx file (ZIP archive)"] --> archive["zip::ZipArchive::new(reader)"]
  archive --> iterate["Iterate known XML part paths<br/>(e.g., xl/workbook.xml, xl/worksheets/sheet1.xml)"]
  iterate --> raw["zip_archive.by_name(path)<br/>raw XML bytes"]
  raw --> parse["quick_xml::de::from_str() or manual Reader<br/>sheetkit-xml typed struct"]
  parse --> wb["Assemble Workbook struct<br/>(sheets, styles, SST, relationships, drawings, charts)"]
```

### Manipulating data

```mermaid
flowchart TD
  call["User code calls Workbook API<br/>wb.set_cell_value('Sheet1', 'A1', CellValue::String('Hello'))"] --> locate["Workbook resolves target worksheet<br/>(sheet name to index)"]
  locate --> sst["SST.get_or_insert('Hello')<br/>returns string index in O(1)"]
  sst --> update["Worksheet row/cell state updated<br/>with SST index reference"]
```

### Writing an .xlsx file

```mermaid
flowchart TD
  save["Workbook.save_as('output.xlsx')"] --> parts["For each XML part"]
  parts --> serialize["quick_xml::se::to_string() or manual Writer<br/>serialize XML and prepend declaration"]
  serialize --> write["zip::ZipWriter::start_file(path, options)<br/>writer.write_all(xml_bytes)"]
  write --> finish["zip::ZipWriter::finish()<br/>output .xlsx file"]
```

## Testing Strategy

- **Unit tests**: Co-located with their modules using `#[cfg(test)]` inline test blocks. Each module tests its own functionality in isolation.
- **Rust test scale**: Current workspace runs exceed 2,000 Rust tests across `sheetkit-core`, `sheetkit-xml`, and facade/integration crates.
- **Node.js test structure**: Vitest suites live in multiple files under `packages/sheetkit/__test__/` (for example: `index.spec.ts`, `image-formats.spec.ts`, `sparkline.spec.ts`, `vml-comments.spec.ts`, `defined-names-sheet-protection.spec.ts`, `open-options-defaults.spec.ts`, `api-behavior.spec.ts`, `vba.spec.ts`).
- **Node.js test scale**: Current Node.js suite executes 540 tests.
- **Benchmark reference**: Keep performance claims aligned with the latest benchmark snapshots in `benchmarks/rust/RESULTS.md`, `benchmarks/rust-comparison/RESULTS.md`, and `benchmarks/node/RESULTS.md`.
- **Test output files**: Any `.xlsx` files generated during tests are gitignored to keep the repository clean.

## Buffer-Based FFI Transfer

### Problem

When reading a 50,000-row by 20-column sheet through the Node.js bindings, the original `getRows()` implementation created over 1,000,000 individual `JsRowCell` napi objects. Each object creation crosses the Rust/JS FFI boundary and allocates V8 heap memory. Combined with the Rust-side workbook data that remains in memory, this led to approximately 400MB of memory usage for a scenario that only requires about 50MB of actual cell data.

The root cause is that napi object creation does not scale: the overhead is proportional to the number of cells, not the size of the data. For a 1M-cell sheet, the napi overhead alone accounts for over 200MB of V8 heap allocations, plus approximately 72MB of Rust-side system allocator overhead from 3M+ individual heap allocations for cell references, type strings, and value strings.

### Solution

SheetKit uses a buffer-based FFI transfer strategy. Instead of creating one JS object per cell, the Rust side serializes the entire sheet's cell data into a single compact binary `Buffer`. This buffer crosses the FFI boundary in one call. On the JavaScript side, a codec layer decodes the buffer into whatever representation the caller needs.

```mermaid
flowchart TD
  rust["Rust Workbook (native)"] --> encode["sheet_to_raw_buffer()<br/>serialize cells to binary"]
  encode --> buffer["Buffer (single FFI transfer)"]
  buffer --> js["JS Workbook wrapper"]
  js --> rows["getRows()<br/>decode buffer into JsRowData[]"]
  js --> raw["getRowsBuffer()<br/>return raw Buffer"]
  js --> sheetdata["SheetData class<br/>O(1) random access over buffer"]
```

The decision rule is straightforward: if the payload scales with cell count, use buffer transfer. If the payload is fixed-size or small (single cell value, style config, sheet properties), use direct napi calls.

### Binary Buffer Format

All multi-byte values are little-endian. The buffer has four sections.

**Header** (16 bytes):

| Offset | Size | Field | Description |
| -------- | ------ | ------- | ------------- |
| 0 | 4 | magic | `0x534B5244` ("SKRD") |
| 4 | 2 | version | Protocol version (currently 1) |
| 6 | 4 | row_count | Number of rows in the buffer |
| 10 | 2 | col_count | Number of columns (bounding rectangle width) |
| 12 | 4 | flags | Bit 0: sparse flag. Bits 16-31: min_col offset |

**Row Index** (row_count * 8 bytes):

Each row entry is 8 bytes: a `u32` row number followed by a `u32` byte offset into the cell data section. Empty rows use the sentinel offset `0xFFFFFFFF`.

**String Table**:

| Field | Size | Description |
| ------- | ------ | ------------- |
| count | 4 | Number of strings |
| blob_size | 4 | Total size of the UTF-8 blob in bytes |
| offsets | count * 4 | Byte offset of each string within the blob |
| blob | blob_size | Concatenated UTF-8 string data |

Strings are referenced by index from cell payloads. The JavaScript side uses `TextDecoder` to decode UTF-8 slices directly from the buffer without copying.

**Cell Data**:

Each cell is encoded as a 1-byte type tag followed by an 8-byte payload. The type tags are:

| Tag | Type | Payload |
| ----- | ------ | --------- |
| 0x00 | Empty | unused (8 zero bytes) |
| 0x01 | Number | f64 IEEE 754 |
| 0x02 | String | u32 string table index + 4 padding bytes |
| 0x03 | Bool | u8 (0 or 1) + 7 padding bytes |
| 0x04 | Date | f64 Excel serial number |
| 0x05 | Error | u32 string table index + 4 padding bytes |
| 0x06 | Formula | u32 string table index (cached display value) + 4 padding bytes |
| 0x07 | RichString | u32 string table index (plain text) + 4 padding bytes |

The fixed 9-byte stride per cell enables O(1) random access in dense mode: the offset of cell at (row, col) is `cell_data_start + row_offset + col * 9`.

### Dense and Sparse Layouts

The traversal mode selects the layout. Sparse is the default; dense is requested with `mode: 'dense'` (Rust: `TraversalMode::Dense`).

- **Sparse layout** (default): Each row stores a `u16` cell count followed by variable-length entries. Each entry is 11 bytes: `u16` column index + `u8` type + 8-byte payload. Only non-empty cells are stored, so a few distant cells do not produce a large buffer.

- **Dense layout**: The cell data section is a flat `row_count * col_count * 9` byte grid. Every position in the bounding rectangle has a 9-byte slot, including empty cells. This enables O(1) direct offset addressing: `offset = row_index_offset + col * 9`.

The sparse flag is encoded in bit 0 of the header's flags field. The JavaScript decoder reads this flag and switches decoding strategy accordingly.

### Inline-String Format (v2)

`getRowsBufferV2` and the Node.js row readers (`getRows`, `getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`, `toHTML`) in their default sparse mode use a second layout with magic `0x534B5232` ("SKR2"). It is always sparse and has no string table: each cell is `u16` column + `u8` type + a variable payload, and string, error, formula, and rich-string cells carry `u32` length + UTF-8 bytes inline.

With string references enabled, a shared string that repeats is written inline only in its first cell. Each later cell with the same shared string index uses type `0x08` with a `u32` payload: the offset, within the cell data section, of the earlier `0x02` or `0x07` cell record that holds the text. The referencing cell takes that record's type and text, and the decoders decode the text once and reuse it. A buffer with at least one reference has version 3 in its header; a buffer without references keeps version 2, so its bytes are unchanged. Decoders reject type `0x08` in a version 2 buffer and a reference that does not name an earlier string record.

`getRowsBufferV2` enables string references only when called with `stringReferences: true` (Rust: `TraversalOptions::with_string_references(true)`), so by default it returns version 2 buffers that SheetKit 1.0 decoders also read. The Node.js row readers always enable them, because they decode the buffer with SheetKit's own decoders.

### Internal Optimizations

Three optimizations in the Rust XML layer reduce memory allocations during parsing, before buffer serialization even begins.

**CellTypeTag enum**: The XML `t` attribute on `<c>` elements (which indicates cell type: `s` for shared string, `n` for number, `b` for boolean, etc.) was previously stored as `Option<String>`. This allocated a heap `String` for every cell. It is now a 1-byte `CellTypeTag` enum with variants `None`, `SharedString`, `Number`, `Boolean`, `Error`, `Str`, `Date`, and `InlineString`. For 1M cells, this eliminates approximately 24MB of heap allocations.

**CompactCellRef**: The XML `r` attribute on `<c>` elements (the cell reference like "A1", "B2", "AA100") was previously a heap-allocated `String`. It is now a `CompactCellRef` struct containing a `[u8; 10]` inline byte array and a `u8` length field. Since cell references never exceed 10 characters (the maximum is "XFD1048576" at 10 bytes), this fits entirely on the stack or inline within the `Cell` struct, eliminating approximately 28MB of heap allocations per 1M cells.

**Column numbers as u32**: The `get_rows()` internal path previously converted column numbers to column name strings (e.g., 1 to "A", 27 to "AA") inside the Rust layer, allocating a `String` per cell. Column numbers are now returned as `u32` values internally, and name conversion happens only in the JavaScript decoder when needed. This eliminates approximately 5MB of string allocations per 1M cells.
