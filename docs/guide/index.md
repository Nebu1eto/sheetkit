SheetKit User Guide
===================

SheetKit is a SpreadsheetML library for Rust and TypeScript. A single Rust core
processes Excel (`.xlsx`) files, and `napi-rs` bindings expose the same
functionality to Node.js and WebAssembly.


Getting started
---------------

Follow [Getting Started](../getting-started.md) to install `sheetkit` for Rust,
`@sheetkit/node` for Node.js, or `@sheetkit/browser` for WebAssembly. Prebuilt
binaries ship for supported `@sheetkit/node` OS and architecture targets, so
you need a Rust toolchain only when building from source on an unsupported
target.

For complete method signatures and option tables, see the
[API Reference](../api-reference/index.md).


Guides
------

The guides are grouped by feature area, runtime, compatibility, and version
migration.

### Core features

 -  [Basic operations](./basic-operations.md): Installation, workbook I/O,
    sheet management, cell operations, and row/column operations (including
    iterators and outline levels).
 -  [Styling](./styling.md): Style registration and deduplication, fonts, solid
    and gradient fills, borders, alignment, number formats, protection, theme
    colors, and rich text.
 -  [Data features](./data-features.md): Charts, images, shapes, slicers, form
    controls, sparklines, data validation, conditional formatting, merge cells,
    hyperlinks, tables, auto-filter, comments, threaded comments, and
    JSON/CSV/HTML conversion.
 -  [Layout and views](./layout-and-views.md): Freeze and split panes, page
    layout, sheet view options, sheet visibility, defined names, and document
    properties.
 -  [Formulas and analytics](./formulas-and-analytics.md): Formula evaluation,
    whole-column and whole-row references, blank cell handling, formula limits,
    and pivot tables.
 -  [Streaming and performance](./streaming-and-performance.md):
    `StreamWriter`, `SheetStreamReader`, bulk buffer transfer (`SheetData`,
    `getRowsBufferV2`, `setSheetDataBuffer`), API selection, and memory
    optimization.
 -  [Security and interoperability](./security-and-interop.md): Workbook and
    sheet protection, password encryption, round-trip fidelity, and VBA project
    extraction.
 -  [SVG rendering](./rendering.md): Worksheet-to-SVG rendering, render
    options, supported visual features, and current limitations.
 -  [Advanced features](./advanced.md): Overview of advanced capabilities,
    cell-reference and date utility functions, and end-to-end examples.

### Runtimes and tooling

 -  [Browser and Web Workers](./browser.md): Running `@sheetkit/browser` on
    WebAssembly in browsers and module Web Workers.
 -  [CLI](./cli.md): Inspecting workbooks, reading cells, and converting sheets
    to CSV from the command line.

### Trust and compatibility

 -  [Trust levels](./trust-levels.md): `untrusted` and `trusted` workbook
    defaults, resource limits, and per-operation overrides.
 -  [Excel compatibility](./excel-compatibility.md): Supported OOXML elements,
    formula functions, date systems, and Excel interoperability notes.
 -  [Known limitations](./known-limitations.md): Current feature gaps, format
    restrictions, and runtime constraints.

### Migration

 -  [Async-first migration (v0.5+)](./migration-async-first.md): `ReadMode`
    mapping, `OpenOptions` changes, streaming reader migration, raw buffer V2,
    and copy-on-write saves.
 -  [Migrating from v0.5.1 to 1.0](./migration-v1.md): Finite resource policies
    and structured errors, sparse traversal and output policies, and formula,
    save, encryption, macro, and OOXML changes.
 -  [Migrating to 1.1](./migration-v1-1.md): Opening, reading, writing, and
    saving changes, Node.js, Rust, CSV, and CLI updates, new options and
    limits, opt-in features, and untrusted input handling.
 -  [Migrating to 1.3](./migration-v1-3.md): Sheet protection, formula errors
    and cached results, number formats, colors, sheet renames, and other changed
    results, plus new and removed APIs.


Examples
--------

Complete runnable sample projects are available in `examples/rust/`,
`examples/node/`, and `examples/web/` in the repository.
