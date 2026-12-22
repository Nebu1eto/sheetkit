<h1>
  <img src="https://raw.githubusercontent.com/Nebu1eto/sheetkit/main/logo.svg" alt="SheetKit logo" width="40" height="40" align="absmiddle" />
  SheetKit
</h1>

[![crates.io](https://img.shields.io/crates/v/sheetkit?logo=rust)](https://crates.io/crates/sheetkit)
[![npm](https://img.shields.io/npm/v/%40sheetkit%2Fnode?logo=npm)](https://www.npmjs.com/package/@sheetkit/node)
[![Docs](https://img.shields.io/badge/docs-vitepress-059669)](https://sheetkit.dev/)
[![CI](https://github.com/Nebu1eto/sheetkit/actions/workflows/ci.yml/badge.svg)](https://github.com/Nebu1eto/sheetkit/actions/workflows/ci.yml)
[![License: MIT OR Apache-2.0](https://img.shields.io/badge/license-MIT%20OR%20Apache--2.0-blue.svg)](#license)

Read and write Excel (`.xlsx`) files in Rust, Node.js (via napi-rs), and
browsers or Web Workers (`@sheetkit/browser` and `@sheetkit/wasm`).

한국어 문서는 [README.ko.md]를 참고하세요.

SheetKit follows semantic versioning. When upgrading from v0.5.1, read the
[1.0 migration guide]. When upgrading
from 1.0, read the [1.1 migration guide], and then the [1.3 migration guide].

[README.ko.md]: https://github.com/Nebu1eto/sheetkit/blob/main/README.ko.md
[1.0 migration guide]: https://sheetkit.dev/guide/migration-v1
[1.1 migration guide]: https://sheetkit.dev/guide/migration-v1-1
[1.3 migration guide]: https://sheetkit.dev/guide/migration-v1-3


Features
--------

SheetKit supports core SpreadsheetML operations and workbook features:

 -  Reading and writing `.xlsx` files
 -  Rust core with Node.js bindings via napi-rs (also compatible with Deno and
    Bun) and WebAssembly builds for browsers
 -  Cell operations (string, number, boolean, date, formula)
 -  Sheet management (create, delete, rename, copy, active sheet)
 -  Row and column operations (insert, delete, resize, hide, outline)
 -  Style system (font, fill, border, alignment, number format, protection)
 -  57 chart types with 3D support
 -  Images in 11 formats (PNG, JPEG, GIF, BMP, ICO, TIFF, SVG, EMF, EMZ, WMF,
    WMZ)
 -  Conditional formatting (17 rule types)
 -  Data validation, comments, and auto-filter
 -  Formula evaluation (164 functions)
 -  Streaming writer and reader for large datasets
 -  Merged cells, hyperlinks, and freeze or split panes
 -  Page layout and print settings
 -  Document properties and workbook or sheet protection
 -  Pivot tables
 -  Defined names (named ranges)


Quick start
-----------

Create a workbook and write cells in Rust:

~~~~ rust
use sheetkit::{CellValue, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".into()))?;
    wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))?;
    wb.save("output.xlsx")?;
    Ok(())
}
~~~~

Create the same workbook in TypeScript with `@sheetkit/node`:

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", "Hello");
wb.setCellValue("Sheet1", "B1", 42);
await wb.save("output.xlsx");
~~~~


Installation
------------

Install the Rust crate with `cargo add` (recommended):

~~~~ bash
cargo add sheetkit
~~~~

Or add `sheetkit` to your `Cargo.toml`:

~~~~ toml
[dependencies]
sheetkit = "1.2.0"
~~~~

[View on crates.io].

Install `@sheetkit/node` for Node.js (requires Node.js 24 or later):

~~~~ bash
# npm
npm install @sheetkit/node

# yarn
yarn add @sheetkit/node

# pnpm
pnpm add @sheetkit/node
~~~~

[View on npm].

For browsers and Web Workers, install `@sheetkit/browser`, which exposes the
same API on WebAssembly:

~~~~ bash
npm install @sheetkit/browser
~~~~

See the [browser guide] for setup and bundler configuration.

[View on crates.io]: https://crates.io/crates/sheetkit
[View on npm]: https://www.npmjs.com/package/@sheetkit/node
[browser guide]: https://sheetkit.dev/guide/browser

### Deno / Bun

SheetKit's Node.js bindings use [napi-rs], so they also run on other JavaScript
runtimes that support Node-API:

 -  **Deno**: Supports napi-rs native addons with the [`--allow-ffi`]
    permission flag.
 -  **Bun**: Supports Node-API natively, so most napi-rs modules
    [work out of the box].

[napi-rs]: https://napi.rs/
[`--allow-ffi`]: https://docs.deno.com/runtime/fundamentals/security/#ffi-(foreign-function-interface)
[work out of the box]: https://bun.com/docs/runtime/node-api


Documentation
-------------

**[Documentation Site]** | [Korean (한국어)]

Documentation source files live in the [`docs/`] directory.

[Documentation Site]: https://sheetkit.dev/
[Korean (한국어)]: https://sheetkit.dev/ko/
[`docs/`]: https://github.com/Nebu1eto/sheetkit/tree/main/docs


Acknowledgments
---------------

SheetKit draws inspiration from [Excelize], the Go library for Excel files. We
appreciate the work of the Excelize maintainers and contributors.

[Excelize]: https://github.com/qax-os/excelize


License
-------

MIT OR Apache-2.0
