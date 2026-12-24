SheetKit Architecture
=====================

Overview
--------

SheetKit is a SpreadsheetML library for Rust and TypeScript that reads and
writes Excel (`.xlsx`) files. An `.xlsx` file is an Office Open XML (OOXML) ZIP
archive containing XML parts. SheetKit reads the archive, parses XML parts into
typed Rust structs, exposes a shared API for reading and editing workbooks, and
writes valid `.xlsx` files on save.


Crate structure
---------------

The workspace splits XML schema definitions, core workbook logic, the Rust
facade crate, and the JavaScript/WebAssembly bindings across `crates/` and
`packages/`.

~~~~ mermaid
flowchart TD
  workspace["SheetKit Workspace"]
  workspace --> crates["crates/"]
  crates --> xml["sheetkit-xml<br/>XML schema types and direct I/O"]
  crates --> core["sheetkit-core<br/>Business logic"]
  crates --> facade["sheetkit<br/>Public facade (re-exports)"]
  workspace --> packages["packages/"]
  packages --> node["sheetkit<br/>Node.js bindings (napi-rs)"]
  packages --> wasmpkg["wasm<br/>WebAssembly build of the binding"]
  packages --> browserpkg["browser<br/>Browser package (shared wrapper)"]
~~~~

### sheetkit-xml

`sheetkit-xml` holds low-level XML schema structs and direct streaming readers
and writers across 31 modules. The primary OOXML parts and XML helpers are
organized below:

| Module(s)                                                                                                                      | Role                                                                                                            |
| ------------------------------------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------------------------------- |
| `worksheet.rs`                                                                                                                 | Worksheet model (`sheetData`, merged cells, conditional formatting, data validations)                           |
| `sheet_reader.rs`, `sheet_writer.rs`                                                                                           | Direct event-based worksheet reader and direct `sheetData` writer                                               |
| `shared_strings.rs`, `sst_reader.rs`, `sst_writer.rs`                                                                          | Shared Strings Table (SST) schema and streaming reader/writer helpers                                           |
| `styles.rs`                                                                                                                    | Stylesheet (fonts, fills, borders, number formats, XF and DXF records)                                          |
| `workbook.rs`                                                                                                                  | Workbook (`xl/workbook.xml`: sheets, defined names, calc properties, pivot caches)                              |
| `content_types.rs`, `relationships.rs`                                                                                         | Package manifest (`[Content_Types].xml`) and `.rels` relationship files                                         |
| `chart.rs`, `drawing.rs`, `theme.rs`                                                                                           | DrawingML charts, anchors, shapes, image references, and theme colors                                           |
| `comments.rs`, `threaded_comment.rs`, `doc_props.rs`                                                                           | Legacy cell comments, threaded comments, and Core/App/Custom document properties                                |
| `pivot_table.rs`, `pivot_cache.rs`, `table.rs`, `slicer.rs`, `sparkline.rs`, `control.rs`                                      | Pivot tables, pivot caches, tables, slicers, sparklines, and form controls                                      |
| `raw.rs`, `worksheet_capture.rs`                                                                                               | Generic XML fragments, retained part text, and the capture of worksheet content that the model does not cover   |
| `namespaces.rs`, `namespace_resolver.rs`, `element_budget.rs`, `serde_emulation.rs`, `boolean.rs`, `cell_ref.rs`, `xstring.rs` | OOXML namespace constants, skip-buffer budgeting, XML normalization, cell reference parsing, and string helpers |

Most schema structs derive `serde::Deserialize` and `serde::Serialize` with
`quick-xml` attributes for XML element and attribute mapping, while
performance-critical or namespace-sensitive paths use manual `quick-xml`
readers and writers.

### sheetkit-core

All spreadsheet logic lives in `sheetkit-core`, organized into 6 module
directories (`workbook/`, `formula/`, `numfmt/`, `crypt/`, `output/`, `utils/`)
and 46 top-level `.rs` modules. The central `Workbook` type is implemented in
`workbook/`.

The table below summarizes the module directories and key module groups:

| Module / Directory                                                                                                                                           | Role                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `workbook/`                                                                                                                                                  | `Workbook` state, package I/O (`io.rs` with `io/open/` and `io/save/`), `open_options.rs`, `budget.rs`, deferred auxiliary hydration (`aux_parts.rs`), package source tracking (`source.rs`, `package_reader.rs`), sheet and structural edits (`sheet_ops/`), the walk over references (`ref_holders/`), drawing documents (`drawing_doc.rs`), chart references (`raw_chart.rs`), `data/` (calculation, properties, pivots, slicers, sparklines), and `features/` (comments, links, layout, names, protection, tables, rules, controls) |
| `cell.rs`, `date_serial.rs`, `cell_ref_shift.rs`, `sst.rs`                                                                                                   | `CellValue` enum, Excel date serial arithmetic with `jiff::civil::Date`/`DateTime` boundaries, reference shifting, and `HashMap`-backed O(1) SST deduplication                                                                                                                                                                                                                                                                                                                                                                          |
| `sheet.rs`, `row.rs`, `col.rs`, `merge.rs`, `workbook_paths.rs`                                                                                              | Sheet management, row/column operations and iterators, merged cell ranges, and OOXML part path resolution                                                                                                                                                                                                                                                                                                                                                                                                                               |
| `style.rs`, `color.rs`, `numfmt.rs` (with `numfmt/`), `rich_text.rs`, `theme.rs`, `conditional.rs`                                                           | Style system with automatic XF deduplication, color parsing, the number-format tokenizer and renderer, rich text runs, theme colors, and 17 conditional formatting rule types using DXF records                                                                                                                                                                                                                                                                                                                                         |
| `chart.rs`, `image.rs`, `shape.rs`, `sparkline.rs`, `slicer.rs`, `control.rs`                                                                                | 57 chart types, 11 image formats with DrawingML anchors, shapes, sparklines, slicers, and form controls                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| `comment.rs`, `threaded_comment.rs`, `vml.rs`, `table.rs`, `validation.rs`, `hyperlink.rs`, `defined_names.rs`, `doc_props.rs`, `page_layout.rs`, `pivot.rs` | Legacy VML comments, threaded comments, tables and auto-filters, data validation, hyperlinks, defined names, document properties, page layout, and pivot tables                                                                                                                                                                                                                                                                                                                                                                         |
| `stream.rs`, `stream_reader.rs`, `raw_transfer.rs`, `raw_transfer_v2.rs`, `raw_transfer_common.rs`, `raw_transfer_write.rs`, `traversal.rs`, `render.rs`     | Forward-only `StreamWriter`, bounded-memory `SheetStreamReader`, binary FFI buffer codecs (SKRD v1 and SKR2 v2/v3) with their shared sheet scan, sheet traversal limits, and SVG rendering                                                                                                                                                                                                                                                                                                                                              |
| `protection.rs`, `crypt/`, `cfb_util.rs`, `vba.rs`, `trust.rs`, `resource.rs`, `save.rs`, `error.rs`                                                         | Workbook/sheet protection, Agile/Standard encryption (`crypt/` behind `encryption`), checks of compound files, VBA extraction, trust profiles, `ResourceLimitError` enforcement, save options/limits, and the `Error` enum                                                                                                                                                                                                                                                                                                              |
| `output/`, `utils/`                                                                                                                                          | CSV export (`output/csv.rs`), output budgets (`output/budget.rs`), cell reference helpers (`utils/cell_ref.rs`), decimal rounding (`utils/decimal.rs`), text length limits (`utils/text_limits.rs`), shared constants, and XML character filtering (`utils/xml_output.rs`)                                                                                                                                                                                                                                                              |

The `formula/` directory implements parsing, budgeting, and evaluation across
these modules:

| File / Directory                     | Role                                                                                                                                                                |
| ------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `parser.rs`                          | `nom`-based formula parser producing an AST; keeps nested expressions on explicit heap stacks instead of native recursion                                           |
| `ast.rs`                             | AST node types (`BinaryOp`, `UnaryOp`, `FunctionCall`, `CellRef`, `RangeRef`, `Literal`, and related variants)                                                      |
| `eval.rs`                            | Formula evaluator using the `CellDataProvider` trait; `calculate_all()` builds a dependency graph and evaluates cells in topological order via Kahn's algorithm     |
| `value.rs`                           | Array values, and the modes in which a formula reads a range: one cell, or every element                                                                            |
| `names.rs`                           | Defined names, tables, and references over several sheets                                                                                                           |
| `stored_names.rs`                    | The form in which Excel stores a formula, such as `_xlfn.` prefixes, for formulas that a caller writes                                                              |
| `shared.rs`                          | Shared formulas: index of the groups on a sheet, text of each member, and conversion to ordinary formulas                                                           |
| `budget.rs`, `range_differential.rs` | Formula range read limits and differential tests comparing sparse and dense evaluations                                                                             |
| `functions/`                         | One table entry per function (`table.rs` and one `lookup` per family), which says how each argument takes ranges and arrays, and the function bodies: 480 functions |

### sheetkit (facade)

`sheetkit` is the public facade crate. Its `lib.rs` re-exports the supported
types and functions of `sheetkit-core` by name. Other items of `sheetkit-core`
and `sheetkit-xml` are internal unless this documentation names them.

### sheetkit-node (packages/sheetkit)

The Node.js binding uses napi-rs v3 (without compat-mode) and pairs Rust native
exports with a TypeScript wrapper:

 -  **`src/` (`lib.rs`, `conversions.rs`, `error.rs`, `stream.rs`,
    `types.rs`)**: Rust binding implementation. The `#[napi]` `Workbook` class
    wraps `sheetkit_core::workbook::Workbook` in an `inner` field; methods
    delegate to `inner` while the supporting modules handle `#[napi(object)]`
    structs, `Either` polymorphic values, `JsStreamWriter`, and
    `ResourceLimitError` mapping.
 -  **`binding.js` / `binding.d.ts`**: Generated by `napi build --esm` as the
    low-level native addon exports.
 -  **`index.ts`**: Public `Workbook` wrapper class that delegates to the
    native binding and re-exports public TypeScript types.
 -  **`buffer-codec.ts`**: Binary buffer decoder for transferring sheet cell
    data from Rust to JavaScript.
 -  **`sheet-data.ts`**: `SheetData` class providing lazy, zero-copy access
    over a binary cell buffer.
 -  **`open-options.ts`**: Normalizes public `OpenOptions` into the binding's
    internal representation.
 -  **`export-json.ts`, `export-csv.ts`, `export-html.ts`, `export-common.ts`,
    `import-json.ts`, `column-names.ts`**: The code behind `toJSON`, `toCSV`,
    `toHTML`, and `fromJSON`. These modules are internal.
 -  **`platform.ts`**: Platform seam routing every runtime-specific call (UTF-8
    measurement and decoding, zero-copy byte views, `Proxy` detection,
    assertions) through `Buffer`, `node:buffer`, `node:util/types`, and
    `node:assert`.
 -  **Generated build artifacts**: Compiled `.js` and `.d.ts` files are
    gitignored and produced by `tsdown`.

### Browser packages (packages/wasm, packages/browser)

The browser build reuses both halves of `@sheetkit/node` instead of maintaining
a second binding. One Rust binding crate and one TypeScript wrapper produce
three npm packages:

~~~~ mermaid
flowchart LR
  crate["packages/sheetkit/src<br/>binding crate sheetkit-node"]
  wrapper["packages/sheetkit<br/>index.ts, buffer-codec.ts,<br/>sheet-data.ts, open-options.ts"]
  crate -->|"napi build"| native["native addon<br/>binding.js, binding.d.ts"]
  crate -->|"cargo build --target wasm32-wasip1"| wasm["@sheetkit/wasm<br/>sheetkit.wasm, emnapi loader"]
  wrapper -->|"with platform.ts (Node.js)"| node["@sheetkit/node"]
  native --> node
  wrapper -->|"copied, with src/platform.ts (web)"| browser["@sheetkit/browser"]
  wasm --> browser
~~~~

 -  **`@sheetkit/wasm`**: Compiles and guards the WebAssembly module through
    five pieces:
     -  **Build (`scripts/build-wasm.ts`)**: Compiles `sheetkit-node` in
        release mode for `wasm32-wasip1`, links emnapi's threadless WASI
        archive, and copies the binary to `dist/sheetkit.wasm`. It derives
        `dist/binding.d.ts` from the native `binding.d.ts` with `Buffer`
        replaced by `Uint8Array`. Because `dist/binding.d.ts` depends on
        `napi build`, `@sheetkit/wasm` dev-depends on `@sheetkit/node`, and
        `pnpm -r build` builds `@sheetkit/node`, `@sheetkit/wasm`,
        `@sheetkit/browser`, and `examples/web` in order.
     -  **Instantiation (`loader.ts`)**: Compiles the module with a 64 MiB
        linear memory that can grow to 4 GiB, attaches a WASI environment over
        the selected file system (an in-memory file system by default), passes
        the host time zone as `TZ`, and instantiates it through emnapi without
        worker threads.
     -  **Open-flag translation (`open-flags.ts`, `override.ts`)**:
        `open-flags.ts` translates WASI open flags passed to `openSync` into
        values the file system expects, and `override.ts` exposes a file-system
        view with that translated `openSync`.
     -  **Trap latch (`guard.ts`)**: Wraps every constructor, method, accessor,
        and static member so any call after a trap throws. The loader also
        gates emnapi's internal entry points—the module's function table,
        exports, and scheduled callbacks—so finalizers cannot enter a trapped
        module and a trap inside a finalizer latches the instance. Because the
        module is single-threaded, `guard.ts` also rewrites promise-returning
        methods to invoke their synchronous variants.
     -  **Package entry**: Loads a default instance with top-level `await`;
        `configure` sets options beforehand and `files` exposes its file system.
 -  **`@sheetkit/browser`**: `scripts/copy-wrapper.ts` copies `index.ts` and
    the other wrapper modules except `platform.ts` from `packages/sheetkit`
    into `src/` and rewrites `./binding.js` imports to `@sheetkit/wasm`.
    `src/platform.ts` implements the platform seam using Web APIs
    (`TextDecoder`, `Uint8Array`), with `isProxy` always returning `false`
    because browsers cannot inspect proxies. TypeScript declaration parity is
    verified by compiling `packages/sheetkit/__test__/declarations/consumer.ts`
    against the browser declarations (`typecheck:declarations`).

`sheetkit-core` compiles for `wasm32-wasip1`, but `std::env::temp_dir` panics
on that target, so any temporary-file spool would trap. The binding calls
`tempfile::env::override_temp_dir` with `TMPDIR` (or `/tmp`) once at module
load; Rust programs targeting WASI directly must make the same call before any
operation that spools.

On WebAssembly, native recursion uses the JavaScript engine's call stack, which
the module cannot resize. The formula parser and operator-chain evaluation run
iteratively on all targets, and on `target_family = "wasm"` the evaluator
tracks recursive frame weight (`NATIVE_RECURSION_LIMIT` in `formula/eval.rs`,
2,600) and fails with a `nesting_depth` resource-limit error before exhausting
the stack. See
[Known Limitations](./guide/known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).


Core design decisions
---------------------

### XML processing

Most XML parts use `serde` derive macros with `quick-xml`. However, two OOXML
namespaces use prefixes that `serde` cannot map cleanly and are handled with
manual `quick-xml` readers and writers:

 -  **DC namespaces** (`dc:`, `dcterms:`, `cp:` in core document properties)
 -  **`vt:` namespace** (variant types in custom document properties)

Each serialized XML part gets the declaration
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` prepended manually
before writing to the ZIP archive.

### ZIP archive handling

The `zip` crate reads and writes `.xlsx` archives, using
`SimpleFileOptions::default().compression_method(CompressionMethod::Deflated)`
for all entries.

On `open()`, SheetKit reads `[Content_Types].xml`, `.rels` files,
`xl/workbook.xml`, `xl/styles.xml`, optional `xl/sharedStrings.xml`, and
`xl/theme/theme1.xml`. Under the default `ReadMode::Lazy` and
`AuxParts::Deferred`, selected worksheets stay package-backed until first
access and auxiliary parts remain deferred in `DeferredAuxParts`; under
`ReadMode::Eager`, selected worksheets are parsed immediately during open.

On `save()`, SheetKit first builds a save plan (`io/save/plan.rs`). Each part
family adds its parts to it: worksheets, styles, comments, drawings, pivot
tables, and so on. The plan owns every part path, content type, and
relationship, so two parts cannot claim one path, a relationship is written
only for a part that exists, and two saves of the same content give the same
bytes. SheetKit then writes the planned parts to a same-directory temporary
file and atomically renames it over the destination. Unchanged parts are copied
from the package source, modified sheets are written via `sheet_writer`, and
streamed sheets stream row bytes from their temp file. The file and directory
are flushed to storage only when `SaveOptions::durable` is set.

### Keeping content that is not modeled

Typed models cover only part of the OOXML schema. Four mechanisms keep the rest:

 -  **XML fragments** (`sheetkit_xml::raw::XmlFragment`) store one element
    subtree with its names, attributes, and text. Models hold fragments for
    elements they do not interpret, such as extension lists. Namespace prefixes
    that a fragment needs are declared on it, so it stays valid at its new
    place. Fragments may nest 128 levels deep and count against the
    parsed-element limit.
 -  **Part sources** (`raw::PartSource`) keep the original text of a part next
    to the model that was parsed from it. A save compares the model with that
    state and writes the original text when nothing changed.
 -  **Worksheet capture and overlay**: `worksheet_capture` collects the elements
    that the worksheet model does not name, with their position in the schema
    order. On save, `WorksheetOverlay` replaces only the parts of the sheet that
    SheetKit manages elsewhere (note drawing, tables, controls, and extension
    list).
 -  **Drawing documents** (`workbook/drawing_doc.rs`) never rebuild a drawing
    from a model. A `DrawingDoc` holds the text of the part and an index of its
    anchors. An edit inserts, removes, or changes single spans and leaves every
    other byte alone.

### References and structural edits

Inserting or removing rows and columns, and renaming or deleting a sheet, change
every place that names cells or sheets. `workbook/ref_holders.rs` contains the
one walk over these places: formulas, defined names, rules, links, notes,
drawings, charts, form controls, and elements that are kept as fragments. An
operation supplies a visitor that answers for each reference whether to keep,
replace, or remove it. The walk runs twice, first as a check that changes
nothing and then to apply the answers, so an edit that fails leaves the
workbook unchanged. A new place that stores a cell address must be added to
this walk. Pivot tables and the extensions of single rows, cells, and rules are
not part of it.

### SharedStrings (SST)

`xl/sharedStrings.xml` is optional in `.xlsx` files; when absent, SheetKit
initializes `Sst::default()`. At runtime, `SharedStringTable` maintains a
`HashMap<String, usize>` for O(1) deduplication: setting a string cell returns
an existing index if present, or inserts the string and returns its new index.

### Style deduplication

When `add_style()` runs, each style component (font, fill, border, alignment,
number format, protection) is checked against existing records, including the
properties that `Style` cannot express. If every
component matches an existing XF (cell format) record, SheetKit returns that
record's index instead of creating a duplicate, keeping `styles.xml` compact.

### CellValue and date detection

`CellValue` is an enum with variants `String`, `Number`, `Bool`, `Empty`,
`Date`, `Formula`, and `Error`.

On read, date-style promotion is enabled by default
(`DateInterpretation::NumFmt` in Rust; `dateInterpretation: 'numFmt'` in
TypeScript). Numeric cells (`t="n"` or untyped) whose style references a
built-in date format ID (`14..=22` or `45..=47`) or a custom format containing
date/time tokens are returned as `CellValue::Date(serial_number)`. The serial
counts from 1900 in every workbook; cells of a 1904 workbook are converted when
they are read and written, while formulas work on the stored serials. With
`DateInterpretation::CellType` (`dateInterpretation: 'cellType'`), numeric
cells stay `CellValue::Number` and only `t="d"` cells return `CellValue::Date`.
SheetKit's `date_serial.rs` handles Excel serial arithmetic, while `jiff` civil
types form the public Rust conversion boundary (`date_to_serial`,
`datetime_to_serial`, `serial_to_date`, `serial_to_datetime`) and handle time
zones.

### Formula system

The formula engine separates parsing and evaluation into two independent stages:

1.  **Parser**: Converts formula strings into an AST. `nom` combinators parse
    literals, references, and function names, while nested parentheses and
    function calls use explicit heap stacks so deep nesting never grows the
    native call stack.
2.  **Evaluator**: Evaluates the AST against a `CellDataProvider` trait so the
    evaluator never borrows the workbook directly. The workbook provider reads
    referenced cells on demand via binary search over sorted rows and cells.
    `calculate_all()` collects computed values in a separate map and writes
    them back after evaluation, avoiding a full workbook clone.

`calculate_all()` builds a directed dependency graph across all formula cells,
topologically sorts it using Kahn's algorithm, and evaluates from leaves to
roots while detecting circular references as errors. A formula with a construct
that the evaluator does not support is not evaluated when it has a stored
result. `evaluate_formula()` evaluates each referenced formula once, on demand
and without deep recursion, so a long chain of cells does not exhaust the
native stack.

Failures that Excel shows in a cell travel as `CellValue::Error` values. `Err`
is reserved for limits, circular references, and syntax errors, so `IFERROR`
cannot hide them.

### Conditional formatting

Conditional formatting rules reference Differential Formatting (`DXF`) records
in `styles.xml` rather than full XF records, storing only properties that
override the cell's base style. SheetKit supports 17 rule types including cell
value comparisons, color scales, data bars, top/bottom N, above/below average,
duplicates, unique values, blanks, errors, text matching, and formula
expressions.

### Pivot tables

An OOXML pivot table spans four linked parts:

1.  **`pivotTable` definition** (`pivotTable{n}.xml`): field layout and
    row/column/data/page fields
2.  **`pivotCacheDefinition`** (`pivotCacheDefinition{n}.xml`): source range
    and field definitions
3.  **`pivotCacheRecords`** (`pivotCacheRecords{n}.xml`): cached snapshot of
    source data
4.  **Workbook pivot caches**: collection in `xl/workbook.xml` linking cache
    IDs to definitions

Each pivot table owns a dedicated cache definition and record snapshot.

### StreamWriter

`StreamWriter` provides a forward-only API for generating large `.xlsx` files
without keeping all rows in memory. Each `write_row()` call serializes a row as
XML and writes it through a `BufWriter` to an anonymous temporary file created
by `tempfile::tempfile()`, while column metadata and merged ranges stay in
memory. Applying the writer to a workbook flushes the buffer and stores a
`StreamedSheetData` handle (the temp file plus pre-built XML fragments for
`<sheetViews>`, `<cols>`, and `<mergeCells>`). On save, the worksheet XML
writes its header, streams row bytes from the temp file into the ZIP entry, and
appends the footer.

Key constraints and behaviors:

 -  **Inline strings (`t="inlineStr"`)**: Avoids SST index remapping and lets
    each row serialize independently.
 -  **Deferred visibility**: The workbook holds an empty `WorksheetXml`
    placeholder for sheet management; cell values cannot be read back until the
    workbook is saved and reopened.
 -  **Sequential order**: Rows must be written in ascending order, and column
    widths, styles, visibility, outline levels, and freeze panes must be set
    before writing any rows.

### napi bindings design

The Node.js bindings wrap `sheetkit_core::workbook::Workbook` inside an `inner`
field on the napi `Workbook` class. Each method converts JS arguments into Rust
types, calls `inner`, and converts the return value back to JS. napi v3
`Either` types represent polymorphic cell and config values instead of
`JsUnknown`, preserving static types across Rust and TypeScript.

### Trust levels

Each `Workbook` stores one resolved set of limits for its trust level covering
open, encryption, VBA, save, stream, traversal, formula, output, and the
skipped-event budget. `OpenOptions` resolves these limits on open: under
`Trust::Trusted`, every open, encryption, and VBA limit still at its untrusted
default becomes unlimited while explicit values are kept. `Workbook::new()`
starts trusted. Calling `set_trust` re-resolves from the limits requested at
open, preserving explicit overrides, and subsequent lazy sheet loads and
auxiliary part reads apply the updated limits. Resource-limit errors record
whether the triggered limit was an untrusted default that raising trust
removes. See [Trust Levels](./guide/trust-levels.md).

### How worksheets are read

Worksheet parts are read in one pass using `quick-xml`'s low-level event reader
(`sheet_reader`). Rows and cells inside `sheetData` are built directly into the
typed model, while elements before `sheetData` (head) and after `sheetData`
(tail), plus occasional fallback cells, are parsed with `quick-xml`'s serde
deserializer. For parts with elements that the model does not name, a second
pass captures those elements as fragments. The direct reader implements XML 1.0
text/attribute normalization and Excel's standard schema order where
`conditionalFormatting` follows `sheetData`.

XML 1.1 worksheets and worksheets placing `conditionalFormatting` before
`sheetData` take the serde fallback path: `sheetData` is spooled to a temporary
file and parsed as its own document, and the rest of the worksheet as another.
Both paths yield identical models and parse errors (verified by differential
tests), though the serde path is slower and requires a writable temporary
directory.

When a worksheet contains multiple faults, the direct reader reports them in
document order, except that elements before `sheetData` are parsed when
`sheetData` starts, so a syntax error there appears before an earlier value
error. The serde path parses `sheetData` when it ends and the rest of the
worksheet last, which can surface a different error or a different observed
count on a typed-element budget failure.

#### Skipped-event budget

`quick-xml`'s serde deserializer buffers XML events it must set aside, such as
child elements appearing after a list field has started. SheetKit bounds this
buffer per scope: a worksheet has two scopes (`sheetData` after row-limit
filtering, and the rest of the worksheet with `sheetData` replaced by an empty
element), while `sharedStrings.xml` and every other typed part have one scope
each.

Start tags, end tags, and text runs count as events; whitespace-only text,
comments, and processing instructions do not. Pushing onto a buffer that has
already reached the limit fails with
`deserializer buffered 4194304 events, limit exceeded` (plus the
[trust hint](./guide/trust-levels.md#the-error-hint)). The limit is 4,194,304
events for untrusted workbooks and unlimited for trusted ones. Because
`sheetData` is its own scope, worksheets with `conditionalFormatting` before a
large `sheetData` open without buffering the entire `sheetData` event stream.

### How worksheets are written

On save, `sheet_writer` formats each row and cell in `sheetData` directly into
a buffer that flushes into the ZIP entry as it grows. Every other worksheet
element, along with cells containing rich inline text, is written field by
field in schema order through `quick-xml`'s serializer, matching full-serde
output byte for byte (verified by differential tests and fuzzing).

In `sheetData`, XML escaping and XML 1.0 invalid-character stripping happen in
a single pass; other elements pass through the save-time character filter. The
XML part-size limit is checked continuously as bytes are written, and any part
that exceeds the ZIP32 range under trusted limits is rewritten with ZIP64.
`StreamWriter` keeps its own row format.

### Encrypted packages

Encrypted saves and opens share a single streaming implementation supporting
Agile and Standard decryption and Agile encryption. A trusted save writes the
unencrypted package to a spooled temporary file, encrypts it in 4 KiB segments
into the destination's temporary file, wraps it in an OLE/CFB compound-file
container, and writes the encryption info and HMAC. A trusted open decrypts
into memory up to 256 MiB and spills to a temporary file above that; Agile
packages verify the HMAC over the entire encrypted stream before parsing any
plaintext. Untrusted workbooks run the same code with finite in-memory buffers.

### Formula range reads

A range read first charges formula limits: one `operation_range_cells` unit and
one `CellValue` slot of `per_formula_read_bytes` for each counted cell. A range
of up to 65,536 cells counts with its area, empty cells included, and a larger
one with its used cells. The read then requests occupied cells via
`CellDataProvider::occupied_cells`, which the workbook satisfies by
binary-searching its sorted rows and cells (small ranges walk cell by cell).
Returned values feed a function-specific sink: a sparse view for criteria and
lookup functions, a number list for `SUM`-family functions, a counter for
`COUNT`, or a single cell for scalar arguments. Because omitted positions are
defined to be empty with no formulas and limits are charged upfront, results
and errors match a full dense walk.


Data flow
---------

### Reading an .xlsx file

The diagram below traces how `Workbook::open()` / `Workbook.open()` reads core
parts upfront and defers worksheets and auxiliary parts under the default lazy
mode.

~~~~ mermaid
flowchart TD
  file[".xlsx file (ZIP archive)"] --> archive["zip::ZipArchive::new(reader)"]
  archive --> core["Parse core parts<br/>([Content_Types].xml, .rels, workbook.xml, styles.xml, sharedStrings.xml, theme1.xml)"]
  core --> mode{"ReadMode"}
  mode -->|"Lazy (default)"| defer["Keep worksheets package-backed (OnceLock)<br/>and defer auxiliary parts (DeferredAuxParts)"]
  defer --> hydrate["On first sheet access:<br/>sheet_reader (direct event reader + serde head/tail)"]
  mode -->|"Eager"| eager["Parse selected sheets immediately<br/>via sheet_reader"]
  hydrate --> wb["Hydrated Workbook state"]
  eager --> wb
~~~~

### Manipulating data

Cell edits resolve the target worksheet, deduplicate string values in the
shared string table, and update the worksheet state in memory.

~~~~ mermaid
flowchart TD
  call["Caller invokes cell write API<br/>wb.set_cell_value('Sheet1', 'A1', CellValue::String('Hello'))"] --> locate["Workbook resolves target worksheet<br/>(hydrating deferred sheet if needed)"]
  locate --> sst["SST.get_or_insert('Hello')<br/>returns string index in O(1)"]
  sst --> update["Worksheet row/cell state updated<br/>with SST index reference"]
~~~~

### Writing an .xlsx file

Saving creates a same-directory temporary ZIP archive, routes each part to its
writer or passthrough path, and atomically renames the file into place.

~~~~ mermaid
flowchart TD
  save["Workbook::save('output.xlsx') / wb.save('output.xlsx')"] --> temp["Create same-directory temp file<br/>and open zip::ZipWriter"]
  temp --> route{"Part state"}
  route -->|"Clean deferred/untouched part"| copy["Raw-copy compressed entry<br/>from package source"]
  route -->|"Streamed sheet"| stream["Write header + copy row bytes<br/>from temp spool + write footer"]
  route -->|"Modified/new worksheet"| writer["sheet_writer::write_worksheet()<br/>(direct sheetData + quick-xml serializer)"]
  route -->|"Other XML parts"| serde["quick-xml serializer or manual Writer<br/>(prepend XML declaration)"]
  copy --> finish["ZipWriter::finish()"]
  stream --> finish
  writer --> finish
  serde --> finish
  finish --> rename["Atomic rename over output.xlsx<br/>(flush to storage if SaveOptions::durable)"]
~~~~


Testing strategy
----------------

SheetKit verifies behavior across Rust, Node.js, WebAssembly, and real browsers:

 -  **Rust unit and integration tests**: Co-located `#[cfg(test)]` modules
    inside `sheetkit-xml` and `sheetkit-core`, plus integration tests in
    `crates/sheetkit/`, executed with
    `cargo test --workspace --features sheetkit-core/encryption`.
 -  **Differential and fuzz testing**: `workbook/io/reader_differential.rs`,
    `workbook/io/writer_differential.rs`, and `formula/range_differential.rs`
    verify parity between direct and serde XML paths and between sparse and
    dense range evaluations.
 -  **Package fidelity test**: `crates/sheetkit-core/tests/package_fidelity.rs`
    edits a workbook full of content that SheetKit does not model and fails
    when a save loses any of it.
 -  **Node.js Vitest suite**: Multi-spec test files under
    `packages/sheetkit/__test__/` covering core workbook APIs, styling, charts,
    streaming, buffer codecs, trust limits, encryption, and security invariants
    (`pnpm test`).
 -  **WebAssembly and browser suites**: Loader and runtime tests in
    `packages/wasm/__test__/` (`pnpm test:wasm` and
    `pnpm --filter @sheetkit/wasm test`), plus `@sheetkit/browser` tests
    running across Chromium, Firefox, and WebKit via Playwright
    (`pnpm test:browser`).
 -  **Benchmark references**: Performance measurements are tracked in
    `benchmarks/rust/RESULTS.md`, `benchmarks/rust-comparison/RESULTS.md`, and
    `benchmarks/node/RESULTS.md`.
 -  **Test artifacts**: `.xlsx` files generated by tests are gitignored (except
    `fixtures/`).


Buffer-based FFI transfer
-------------------------

### Problem

When reading a 50,000-row by 20-column sheet through the Node.js bindings,
creating an individual `JsRowCell` napi object per cell produces over 1,000,000
objects. Each object crosses the Rust/JS FFI boundary and allocates V8 heap
memory. Combined with the Rust-side workbook data in memory, that pattern
consumed roughly 400 MB of memory for a sheet holding about 50 MB of actual
cell data.

napi object creation does not scale linearly with cell count: for a 1M-cell
sheet, V8 heap allocations alone exceed 200 MB, alongside roughly 72 MB of Rust
allocator overhead from over 3M individual allocations for cell references,
type strings, and value strings.

### Solution

SheetKit transfers bulk sheet data using a compact binary buffer instead of
per-cell JS objects. Rust serializes the sheet's cell data into a single binary
`Buffer` (or `Uint8Array` on WebAssembly), which crosses the FFI boundary in
one call and is decoded lazily on the JavaScript side.

~~~~ mermaid
flowchart TD
  rust["Rust Workbook (native)"] --> encode["sheet_to_raw_buffer()<br/>serialize cells to compact binary"]
  encode --> buffer["Buffer (single FFI transfer)"]
  buffer --> js["JS Workbook wrapper"]
  js --> rows["getRows()<br/>decode buffer into JsRowData[]"]
  js --> raw["getRowsBuffer()<br/>return raw Buffer"]
  js --> sheetdata["SheetData class<br/>O(1) random access over buffer"]
~~~~

Payloads that scale with cell count use binary buffer transfer; small
fixed-size payloads (single cell values, style configs, sheet properties) use
direct napi calls. See
[Streaming and Performance](./guide/streaming-and-performance.md) and
[Streaming & Transfer API Reference](./api-reference/streaming-and-transfer.md).

### Binary buffer format

All multi-byte integers and floats are little-endian. The v1 (`SKRD`) buffer
contains four sections.

**Header** (16 bytes):

| Offset | Size | Field       | Description                                      |
| ------ | ---- | ----------- | ------------------------------------------------ |
| 0      | 4    | `magic`     | `0x534B5244` (`"SKRD"`)                          |
| 4      | 2    | `version`   | Protocol version (`1`)                           |
| 6      | 4    | `row_count` | Number of rows in the buffer                     |
| 10     | 2    | `col_count` | Number of columns (bounding rectangle width)     |
| 12     | 4    | `flags`     | Bit 0: sparse flag. Bits 16-31: `min_col` offset |

**Row Index** (`row_count * 8` bytes):

Each row entry is 8 bytes: a `u32` row number followed by a `u32` byte offset
into the cell data section. Empty rows use the sentinel offset `0xFFFFFFFF`.

**String Table**:

| Field       | Size        | Description                                |
| ----------- | ----------- | ------------------------------------------ |
| `count`     | 4           | Number of strings                          |
| `blob_size` | 4           | Total size of the UTF-8 blob in bytes      |
| `offsets`   | `count * 4` | Byte offset of each string within the blob |
| `blob`      | `blob_size` | Concatenated UTF-8 string data             |

Cell payloads reference strings by table index, and JavaScript decodes UTF-8
slices directly with `TextDecoder` without intermediate string copies.

**Cell Data**:

Each cell in v1 is encoded as a 1-byte type tag followed by an 8-byte payload:

| Tag    | Type         | Payload                                                           |
| ------ | ------------ | ----------------------------------------------------------------- |
| `0x00` | `Empty`      | Unused (8 zero bytes)                                             |
| `0x01` | `Number`     | `f64` IEEE 754                                                    |
| `0x02` | `String`     | `u32` string table index + 4 padding bytes                        |
| `0x03` | `Bool`       | `u8` (0 or 1) + 7 padding bytes                                   |
| `0x04` | `Date`       | `f64` Excel serial number                                         |
| `0x05` | `Error`      | `u32` string table index + 4 padding bytes                        |
| `0x06` | `Formula`    | `u32` string table index (cached display value) + 4 padding bytes |
| `0x07` | `RichString` | `u32` string table index (plain text) + 4 padding bytes           |

The fixed 9-byte stride per cell enables O(1) random access in dense mode:
`offset = cell_data_start + row_offset + col * 9`.

### Dense and sparse layouts

The traversal mode selects the layout. Sparse is the default; dense is
requested with `mode: 'dense'` (Rust: `TraversalMode::Dense`).

 -  **Sparse layout (default)**: Each row stores a `u16` cell count followed by
    11-byte entries (`u16` column index + `u8` type + 8-byte payload). Empty
    cells are omitted, keeping sparse sheets compact.
 -  **Dense layout**: The cell data section is a flat
    `row_count * col_count * 9` byte grid storing a 9-byte slot for every
    coordinate in the bounding rectangle, enabling direct O(1) offset
    addressing (`offset = row_index_offset + col * 9`).

Bit 0 of the header `flags` field indicates which layout is active so the
JavaScript decoder selects the matching strategy.

### Inline-string format (v2)

`getRowsBufferV2` and the default sparse paths of the Node.js row readers
(`getRows`, `getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`, `toHTML`) use a
second layout with magic `0x534B5232` (`"SKR2"`). This layout is always sparse
and omits the global string table: each cell stores `u16` column + `u8` type +
a variable-length payload, with `String`, `Error`, `Formula`, and `RichString`
cells embedding `u32` byte length + UTF-8 bytes inline.

When string references are enabled (`stringReferences: true` in TypeScript;
`TraversalOptions::with_string_references(true)` in Rust), a repeated shared
string is written inline only in its first cell. Subsequent cells sharing that
SST index emit type `0x08` with a `u32` payload pointing to the byte offset
within the cell data section of the earlier `0x02` or `0x07` record. Decoders
decode the referenced string once and reuse it across referencing cells.
Buffers containing at least one reference set header version `3`; buffers
without references keep header version `2`. Decoders reject type `0x08` in
version 2 buffers and any reference that does not point to an earlier string
record.

`getRowsBufferV2` leaves string references disabled by default so callers
receive version 2 buffers compatible with SheetKit 1.0 decoders. The built-in
Node.js row readers always enable string references because they decode buffers
internally.

### Internal optimizations

Three optimizations in the XML layer cut memory allocations during parsing
before buffer serialization starts:

 -  **`CellTypeTag` enum**: Replaced `Option<String>` for the `<c>` element's
    `t` attribute with a 1-byte enum (`None`, `SharedString`, `Number`,
    `Boolean`, `Error`, `Str`, `Date`, `InlineString`), eliminating roughly 24
    MB of heap allocations per 1M cells.
 -  **`CompactCellRef`**: Replaced heap-allocated `String` cell references
    (`"A1"`, `"XFD1048576"`) with an inline `[u8; 10]` array plus a `u8` length
    field inside `Cell`, eliminating roughly 28 MB of heap allocations per 1M
    cells.
 -  **`u32` column numbers**: Internal row traversal passes `u32` column
    indices instead of allocating column-letter `String`s (`"A"`, `"AA"`) in
    Rust, deferring name formatting to JavaScript only when requested and
    saving roughly 5 MB per 1M cells.
