Workbook
========

The `Workbook` type represents an in-memory `.xlsx` package and exposes methods
for reading, saving, configuring trust levels, and streaming worksheet data.


Workbook I/O
------------

### `Workbook::new()` / `new Workbook()`

Create a new empty workbook containing a single sheet named `"Sheet1"`.

A new workbook starts with trust level `trusted`, so saves, formula
calculations, and outputs run without SheetKit's untrusted quantity limits.
Pass explicit limits when you populate a new workbook with external data. See
[Trust Levels](../guide/trust-levels.md).

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::new();
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
~~~~

### `Workbook::open(path)` / `Workbook.open(path)`

Open an existing `.xlsx` file from disk. Returns an error if the file cannot be
read or is not a valid `.xlsx` archive. Opened workbooks default to trust level
`untrusted` with finite resource limits.

**Rust:**

~~~~ rust
let wb = Workbook::open("report.xlsx")?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("report.xlsx");
~~~~

> **Note (Node.js):** `Workbook.open(path)` is async and returns
> `Promise<Workbook>`. Use `Workbook.openSync(path)` for synchronous execution.

### `wb.save(path)` / `wb.save(path)`

Save the workbook to a `.xlsx` file on disk. Overwrites the destination if it
already exists and compresses ZIP entries with Deflate.

**Rust:**

~~~~ rust
wb.save("output.xlsx")?;
~~~~

**TypeScript:**

~~~~ typescript
await wb.save("output.xlsx");
~~~~

> **Note (Node.js):** `wb.save(path)` is async and returns `Promise<void>`. Use
> `wb.saveSync(path)` for synchronous execution.

In `@sheetkit/node`, while an asynchronous save of a workbook is pending,
methods that change it throw
`workbook has an async save operation in progress`. `getComments` and
`getFormControls` throw it too, because they can load parts into the workbook.
Other getters and further saves work. `@sheetkit/browser` and `@sheetkit/wasm`
finish the save before they return the promise, so no call throws this error
there.

### `wb.save_with_options(path, limits, options)` / `wb.save(path, limits?, options?)`

Path saves write the workbook to a `.sheetkit-*` temporary file in the
destination directory and rename it over the destination. If the save fails or
the process exits before the rename, the previous file stays intact; a hard
kill can leave an orphan `.sheetkit-*` file behind.

By default, SheetKit does not ask the operating system to flush data to
storage. A power loss or OS crash shortly after a save can leave the previous
version, the new version, or (depending on the file system and mount options)
an empty or incomplete file.

Pass `durable: true` when a save must survive a power loss. SheetKit flushes
the temporary file to storage before the rename and, on Unix, syncs the parent
directory afterward. On macOS, the flush uses `F_FULLFSYNC` and adds several
milliseconds per save; on Windows, only the file is flushed because there is no
directory sync. If the directory sync fails, the error message states that the
new file is already in place. Network file systems and drives that ignore flush
requests can weaken either guarantee.

Use `wb.default_save_limits()` in Rust to apply the defaults for the workbook's
trust level, or pass `undefined` in Node.js to use those defaults.

**Rust:**

~~~~ rust
use sheetkit::SaveOptions;

wb.save_with_options("output.xlsx", wb.default_save_limits(), SaveOptions { durable: true })?;
~~~~

**TypeScript:**

~~~~ typescript
// Async
await wb.save("output.xlsx", undefined, { durable: true });

// Sync
wb.saveSync("output.xlsx", undefined, { durable: true });
~~~~

Encrypted saves accept the same option through
`save_with_password_with_options` in Rust and the trailing `options` argument
of `saveWithPassword` and `saveWithPasswordSync` in Node.js.

#### Symbolic links and the destination directory

When the destination is a symbolic link, a path save replaces the file the link
points to and keeps the link. The final target must have an extension of the
same workbook format as the path you passed (`report.xlsx` may point to
`2024/report.XLSX`, but not to `report.xlsm`, `.profile`, or a name without an
extension); otherwise the save fails with an I/O error before anything is
written. Existing non-regular files such as directories or FIFOs are refused
the same way.

Following links means anyone who can create files in the destination directory
can redirect which workbook file of that format your save replaces. SheetKit
trusts the destination directory by default. When saving into a directory
writable by other users, such as a shared export folder or `/tmp`, refuse
symbolic links. The save then fails if the destination is a link, and any link
planted after that check is replaced by the new file rather than written
through.

**Rust:**

~~~~ rust
use sheetkit::{SaveOptions, SaveSymlinkPolicy};

wb.save_with_symlink_policy(
    "/srv/shared/report.xlsx",
    wb.default_save_limits(),
    SaveOptions::default(),
    SaveSymlinkPolicy::Refuse,
)?;
~~~~

**TypeScript:**

~~~~ typescript
await wb.save("/srv/shared/report.xlsx", undefined, { followSymlinks: false });
~~~~

Encrypted saves accept the same policy through
`save_with_password_with_symlink_policy` in Rust and `followSymlinks` in the
`options` argument of `saveWithPassword` and `saveWithPasswordSync` in Node.js.

### `Workbook::open_from_buffer(data)` / `Workbook.openBuffer(data)`

Open a workbook from an in-memory byte buffer instead of a file path. Useful
for processing uploaded files or data received over the network.

**Rust:**

~~~~ rust
let data: Vec<u8> = std::fs::read("report.xlsx")?;
let wb = Workbook::open_from_buffer(&data)?;
~~~~

**TypeScript:**

~~~~ typescript
const data: Buffer = fs.readFileSync("report.xlsx");

// Async
const wb = await Workbook.openBuffer(data);

// Sync
const wb2 = Workbook.openBufferSync(data);
~~~~

> **Note (Node.js):** `Workbook.openBuffer(data)` is async and returns
> `Promise<Workbook>`. Use `Workbook.openBufferSync(data)` for synchronous
> execution.

### `wb.save_to_buffer()` / `wb.writeBuffer(limits?)`

Serialize the workbook to an in-memory byte buffer without writing to disk.
Useful for sending files as HTTP responses or passing data between services.

**Rust:**

~~~~ rust
let buf: Vec<u8> = wb.save_to_buffer()?;
// buf contains valid .xlsx data
~~~~

**TypeScript:**

~~~~ typescript
// Async
const buf: Buffer = await wb.writeBuffer();

// Sync
const buf2: Buffer = wb.writeBufferSync();
~~~~

> **Note (Node.js):** `wb.writeBuffer(limits?)` is async and returns
> `Promise<Buffer>`. Use `wb.writeBufferSync(limits?)` for synchronous
> execution.

### `wb.sheet_names()` / `wb.sheetNames`

Return the names of all sheets in workbook order. Chart, dialog, and macro
sheets are included, although their content cannot be read or edited; see
[Sheet management](./sheet.md#chart-dialog-and-macro-sheets).

**Rust:**

~~~~ rust
let names: Vec<&str> = wb.sheet_names();
~~~~

**TypeScript:**

~~~~ typescript
const names: string[] = wb.sheetNames;
~~~~

> **Note (TypeScript):** `sheetNames` is a read-only getter property, not a
> method.

### `wb.format()` / `wb.format`

Get the detected or assigned workbook format. The format determines which OOXML
content type is used for `xl/workbook.xml` on save. When a workbook is opened
from a file, the format is auto-detected from the content types in the package.
In TypeScript, `wb.getFormat()` returns the same value.

**Rust:**

~~~~ rust
use sheetkit::{Workbook, WorkbookFormat};

let wb = Workbook::open("report.xlsm")?;
let fmt: WorkbookFormat = wb.format();
assert_eq!(fmt, WorkbookFormat::Xlsm);
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("report.xlsm");
const fmt: WorkbookFormat = wb.format; // "xlsm"
~~~~

### `wb.set_format(format)` / `wb.format = ...`

Set the workbook format explicitly. This overrides the auto-detected format and
controls the content type emitted on save. TypeScript accepts the names of the
[`WorkbookFormat`](#workbookformat) table in any letter case and throws for
others.

**Rust:**

~~~~ rust
use sheetkit::{Workbook, WorkbookFormat};

let mut wb = Workbook::new();
wb.set_format(WorkbookFormat::Xlsm);
wb.save("macros.xlsm")?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = new Workbook();
wb.format = "xlsm";
await wb.save("macros.xlsm");
~~~~

### `wb.date_system()` / `wb.dateSystem`

Return the date system of the workbook: `DateSystem::V1904` / `"1904"` for files
that count days from 1904-01-01, and `DateSystem::V1900` / `"1900"` for all
others. Date values that the API returns and accepts are 1900 serials in both
systems; see [1904 date system](./cell.md#_1904-date-system). The date system
of a file cannot be changed.

**Rust:**

~~~~ rust
use sheetkit::{DateSystem, Workbook};

let wb = Workbook::new();
assert_eq!(wb.date_system(), DateSystem::V1900);
~~~~

**TypeScript:**

~~~~ typescript
const wb = new Workbook();
console.log(wb.dateSystem); // "1900"
~~~~

### `wb.trust()` / `wb.trust`

Return the workbook's trust level: `untrusted` for opened files unless
`OpenOptions` specifies otherwise, and `trusted` for `Workbook::new()` /
`new Workbook()`. The trust level selects the default limits of every
operation. See [Trust Levels](../guide/trust-levels.md).

**Rust:**

~~~~ rust
use sheetkit::{OpenOptions, Trust, Workbook};

let wb = Workbook::open_with_options("report.xlsx", &OpenOptions::new().trust(Trust::Trusted))?;
assert_eq!(wb.trust(), Trust::Trusted);
assert_eq!(Workbook::new().trust(), Trust::Trusted);
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("report.xlsx", { trust: "trusted" });
wb.trust; // "trusted"
new Workbook().trust; // "trusted"
~~~~

> **Note (TypeScript):** `trust` is a read-only getter of type `TrustLevel`
> (`'trusted' | 'untrusted'`). Change it with `setTrust`.

### `wb.set_trust(level)` / `wb.setTrust(level)`

Raise the trust level. Operations started afterward, including lazily loaded
sheets and auxiliary parts, use the limits of the new level. Limits set
explicitly at open keep their values, and checks made during open stay final.
Setting the current level again does nothing.

Lowering trust fails with
`workbook trust cannot be lowered from trusted to untrusted`
(`Error::InvalidArgument` in Rust; an error starting with `invalid argument:`
in Node.js) and leaves the workbook unchanged. In Node.js, passing a value
other than `'trusted'` or `'untrusted'` throws
`invalid argument: trust must be trusted or untrusted`, and calling `setTrust`
while an async save is running also throws.

**Rust:**

~~~~ rust
use sheetkit::{Trust, Workbook};

let mut wb = Workbook::open("upload.xlsx")?;
wb.set_trust(Trust::Trusted)?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("upload.xlsx");
wb.setTrust("trusted");
~~~~

### Default limits (Rust)

These methods return the limits used by operations without explicit limits,
resolved for the workbook's trust level. Build explicit limits from them with
struct update syntax so unset fields follow the workbook. In Node.js, every
limit object you pass starts from these defaults, and only the fields you set
override them.

The table lists each helper method, its return type, and the operations that
consume it.

| Method                       | Return type       | Used by                                                                 |
| ---------------------------- | ----------------- | ----------------------------------------------------------------------- |
| `default_open_limits()`      | `OpenLimits`      | Parts read after open, such as lazily loaded sheets                     |
| `default_crypt_limits()`     | `CryptLimits`     | Encrypted saves (requires the `encryption` feature)                     |
| `default_vba_limits()`       | `VbaLimits`       | `get_vba_modules`                                                       |
| `default_save_limits()`      | `SaveLimits`      | Saves without explicit limits                                           |
| `default_stream_limits()`    | `StreamLimits`    | New stream writers without explicit limits                              |
| `default_traversal_limits()` | `TraversalLimits` | Traversals without explicit limits (`get_rows`, raw buffers, rendering) |
| `default_formula_limits()`   | `FormulaLimits`   | Formula parsing, editing, and calculation without explicit limits       |

The following Rust example overrides `output_bytes` while inheriting the
remaining save limits from the workbook.

**Rust:**

~~~~ rust
use sheetkit::SaveLimits;

let limits = SaveLimits {
    output_bytes: 256 * 1024 * 1024,
    ..wb.default_save_limits()
};
wb.save_with_limits("output.xlsx", limits)?;
~~~~

### `WorkbookFormat`

This table lists the supported OOXML workbook formats across Rust and
TypeScript.

| Rust                   | TypeScript | Extension | Description                    |
| ---------------------- | ---------- | --------- | ------------------------------ |
| `WorkbookFormat::Xlsx` | `"xlsx"`   | `.xlsx`   | Standard spreadsheet (default) |
| `WorkbookFormat::Xlsm` | `"xlsm"`   | `.xlsm`   | Macro-enabled spreadsheet      |
| `WorkbookFormat::Xltx` | `"xltx"`   | `.xltx`   | Template                       |
| `WorkbookFormat::Xltm` | `"xltm"`   | `.xltm`   | Macro-enabled template         |
| `WorkbookFormat::Xlam` | `"xlam"`   | `.xlam`   | Macro-enabled add-in           |

### Extension-based save

When saving to a file path, SheetKit infers the target format from the
extension. Recognized extensions (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam`)
update the workbook format before writing; unrecognized extensions return an
error.

**Rust:**

~~~~ rust
let wb = Workbook::new();
// Format is inferred from the ".xlsm" extension
wb.save("output.xlsm")?;
assert_eq!(wb.format(), WorkbookFormat::Xlsm);
~~~~

**TypeScript:**

~~~~ typescript
const wb = new Workbook();
await wb.save("output.xlsm"); // format set to "xlsm" automatically
~~~~

When saving to a buffer with `save_to_buffer()` / `writeBuffer()`, SheetKit
uses the stored format as-is because there is no file extension. Set the format
with `set_format()` / `wb.format` beforehand.

### VBA preservation

Macro-enabled workbooks (`.xlsm`, `.xltm`) store a VBA project binary
(`xl/vbaProject.bin`). When you open and re-save a macro-enabled file, SheetKit
preserves the binary blob in memory and writes it back on save with no extra
API calls.

**Rust:**

~~~~ rust
// Open a macro-enabled file, modify data, and save with VBA macros preserved
let mut wb = Workbook::open("with_macros.xlsm")?;
wb.set_cell_value("Sheet1", "A1", CellValue::String("Updated".into()))?;
wb.save("with_macros.xlsm")?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("with_macros.xlsm");
wb.setCellValue("Sheet1", "A1", "Updated");
await wb.save("with_macros.xlsm"); // VBA preserved
~~~~

### `OpenOptions`

Options for controlling how a workbook is opened and parsed. All fields are
optional. The defaults listed in the table apply to `untrusted` workbooks. When
`trust` is `'trusted'`, any limit you omit (or set to its untrusted default)
becomes unlimited, while `maxUnzipSize` and `maxZipEntries` always apply as
given and `compressionRatioFloorBytes` keeps its value. See
[Trust Levels](../guide/trust-levels.md).

In Rust, each `limits.*` field also has a matching `OpenOptions` builder method
(such as `OpenOptions::trust`, `OpenOptions::max_entry_declared_bytes`, and
`OpenOptions::max_parsed_element_bytes`).

| Field (Rust / TS)                                                     | Rust Type             | TS Type                          | Default         | Description                                                                                                                                                      |
| --------------------------------------------------------------------- | --------------------- | -------------------------------- | --------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `trust`                                                               | `Trust`               | `'trusted' \| 'untrusted'?`      | `'untrusted'`   | Trust level of the opened workbook.                                                                                                                              |
| `read_mode` / `readMode`                                              | `ReadMode`            | `'lazy' \| 'eager' \| 'stream'?` | `'lazy'`        | Controls how much of the file is parsed during open.                                                                                                             |
| `aux_parts` / `auxParts`                                              | `AuxParts`            | `'deferred' \| 'eager'?`         | `'deferred'`    | Controls when auxiliary parts (comments, charts, images) are parsed.                                                                                             |
| `sheet_rows` / `sheetRows`                                            | `Option<u32>`         | `number?`                        | no row filter   | Maximum rows to read per sheet; finite open limits still apply when omitted. The first operation that can change a sheet loads all of its rows (see below).      |
| `sheets`                                                              | `Option<Vec<String>>` | `string[]?`                      | all             | Only parse sheets whose names are in this list; unselected sheets remain empty.                                                                                  |
| `max_unzip_size` / `maxUnzipSize`                                     | `Option<u64>`         | `number?`                        | 512 MiB         | Compatibility override setting both aggregate declared and actual ZIP byte limits.                                                                               |
| `max_zip_entries` / `maxZipEntries`                                   | `Option<usize>`       | `number?`                        | 4,096           | Compatibility override for archive entry count (caps central directory to 1 KiB per entry).                                                                      |
| `limits`                                                              | `OpenLimits`          | n/a                              | finite defaults | Rust only. Independent limits for input, entries, XML, ratio, retained bytes, and elements.                                                                      |
| `limits.outer_input_bytes` / `maxOuterInputBytes`                     | `u64`                 | `number?`                        | 128 MiB         | Bytes accepted from the outer ZIP or encrypted container.                                                                                                        |
| `limits.entry_declared_bytes` / `maxEntryDeclaredBytes`               | `u64`                 | `number?`                        | 256 MiB         | Size one archive entry may declare (ceiling 1 GiB when untrusted).                                                                                               |
| `limits.entry_actual_bytes` / `maxEntryActualBytes`                   | `u64`                 | `number?`                        | 256 MiB         | Bytes actually read from one archive entry (ceiling 1 GiB when untrusted).                                                                                       |
| `limits.aggregate_declared_bytes` / `maxAggregateDeclaredBytes`       | `u64`                 | `number?`                        | 512 MiB         | Sum of sizes declared by all entries (ceiling 4 GiB when untrusted; `maxUnzipSize` wins).                                                                        |
| `limits.aggregate_actual_bytes` / `maxAggregateActualBytes`           | `u64`                 | `number?`                        | 512 MiB         | Sum of bytes actually read from all entries (ceiling 4 GiB when untrusted; `maxUnzipSize` wins).                                                                 |
| `limits.compression_ratio` / `maxCompressionRatio`                    | `u64`                 | `number?`                        | 100             | Maximum uncompressed-to-compressed ratio above the floor (ceiling 1,000 when untrusted).                                                                         |
| `limits.compression_ratio_floor_bytes` / `compressionRatioFloorBytes` | `u64`                 | `number?`                        | 8 MiB           | Decompressed size threshold below which the compression-ratio check is skipped (`0` checks all entries; ceiling 1 GiB when untrusted).                           |
| `limits.retained_package_bytes` / `maxRetainedPackageBytes`           | `u64`                 | `number?`                        | 512 MiB         | Raw package bytes retained by the opened workbook (ceiling 2 GiB when untrusted).                                                                                |
| `limits.xml_bytes` / `maxXmlPartBytes`                                | `u64`                 | `number?`                        | 256 MiB         | Bytes read from one XML part, including parts loaded lazily.                                                                                                     |
| `limits.parsed_element_bytes` / `maxParsedElementBytes`               | `u64`                 | `number?`                        | 1 GiB           | Fixed size of retained XML list elements created during open or lazy sheet load.                                                                                 |
| `date_interpretation` / `dateInterpretation`                          | `DateInterpretation`  | `'cellType' \| 'numFmt'?`        | `'numFmt'`      | Controls how date-formatted number cells are surfaced while reading.                                                                                             |
| `require_authenticated_encryption` / `requireAuthenticatedEncryption` | `bool`                | `boolean?`                       | `false`         | Reject Standard Encryption files without an integrity check (`encryption` feature in Rust). See [File Encryption](./security-and-protection.md#file-encryption). |

`sheet_rows` / `sheetRows` limits reading only. An operation that can change a
sheet loads the complete sheet first, so a save keeps every row, and later
reads of that sheet return all rows. `calculate_all`, `copy_sheet`, and
renaming or deleting a sheet that other sheets refer to also load complete
sheets, and `add_pivot_table` loads the complete source sheet. Inserting,
removing, or duplicating rows or columns returns `InvalidArgument` in such a
workbook.

Details for `limits.parsed_element_bytes` / `maxParsedElementBytes` and
`compressionRatioFloorBytes`:

 -  `parsed_element_bytes` counts the fixed struct size of retained list
    elements (shared strings and runs, style records, relationships), excluding
    their heap-owned data, allocation overhead, and worksheet rows or cells. It
    also counts XML that is kept without a model, such as extension lists: 48
    bytes for each element, attribute, and text, plus the length of names and
    text. Namespace declarations copied from enclosing elements are included.
 -  When `untrusted`, `parsed_element_bytes` accepts values from 1 byte to 4
    GiB. Under `trusted`, omitting it or passing 1 GiB lifts the cap, while any
    other positive value (a positive safe integer in Node.js) stays in effect
    and may exceed 4 GiB.
 -  Exceeding `parsed_element_bytes` fails with a `retained_bytes`
    resource-limit error in the `xml` category.
 -  `compression_ratio_floor_bytes` has no effect on a trusted workbook unless
    a compression ratio is set explicitly; non-empty entries with zero
    compressed bytes are always rejected.

#### `ReadMode`

This table lists the available read modes for opening a workbook.

| Value      | Description                                                                                                                                                                                          |
| ---------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `'lazy'`   | Parse ZIP index and metadata only; sheet XML is parsed on first access. Default.                                                                                                                     |
| `'eager'`  | Parse all sheets and auxiliary parts during open.                                                                                                                                                    |
| `'stream'` | Uses the same open path as `'lazy'` in the current Rust implementation (deferred sheet XML hydration and skipped eager auxiliary-part parsing). Pair with `openSheetReader()` for forward streaming. |

#### `AuxParts`

This table controls when auxiliary parts such as comments, charts, and images
are parsed.

| Value        | Description                                    |
| ------------ | ---------------------------------------------- |
| `'deferred'` | Load auxiliary parts on first access. Default. |
| `'eager'`    | Parse all auxiliary parts during open.         |

#### `DateInterpretation`

OOXML stores dates as `t="n"` number cells with a date number format attached,
so the cell type attribute alone does not identify a date. All read paths
(`get_cell_value`, `get_rows` / `get_cols`, and the streaming reader) honor
this option identically.

| Value        | Description                                                                                                                                                                                                      |
| ------------ | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `'numFmt'`   | Default. Promote `t="n"` cells whose style references a built-in date format (IDs 14–22, 45–47) or a custom format containing date/time tokens (`y`, `m`, `d`, `h`, `s`) to a date cell. Matches Excel behavior. |
| `'cellType'` | Spec-literal. Only `t="d"` cells become dates; `t="n"` cells stay numbers regardless of format. Opt in when the raw cell type must be the source of truth.                                                       |

The following examples show how to opt into `cellType` interpretation in Rust
and TypeScript.

**Rust:**

~~~~ rust
use sheetkit::{DateInterpretation, OpenOptions, Workbook};

// Opt into spec-literal interpretation (default is NumFmt)
let opts = OpenOptions::new().date_interpretation(DateInterpretation::CellType);
let wb = Workbook::open_with_options("strict.xlsx", &opts)?;
~~~~

**TypeScript:**

~~~~ typescript
// Default behavior promotes Excel-authored date cells
const wb = await Workbook.open("excel_report.xlsx");

// Opt into spec-literal interpretation
const strict = await Workbook.open("strict.xlsx", {
  dateInterpretation: "cellType",
});
~~~~

### `Workbook::open_with_options(path, options)` / `Workbook.open(path, options?)`

Open a `.xlsx` file with custom parsing options. Behaves identically to
`Workbook::open` when options use their defaults.

**Rust:**

~~~~ rust
use sheetkit::{OpenOptions, Workbook};

// Read only the first 100 rows of the "Sales" sheet
let opts = OpenOptions::new()
    .sheet_rows(100)
    .sheets(vec!["Sales".to_string()]);
let wb = Workbook::open_with_options("report.xlsx", &opts)?;
~~~~

**TypeScript:**

~~~~ typescript
// Read only the first 100 rows of the "Sales" sheet
const wb = await Workbook.open("report.xlsx", {
  sheetRows: 100,
  sheets: ["Sales"],
});

// With ZIP safety limits
const wb2 = await Workbook.open("untrusted.xlsx", {
  maxUnzipSize: 500_000_000, // 500 MB
  maxZipEntries: 5000,
});
~~~~

> **Note (Node.js):** Use `Workbook.openSync(path, options?)` when synchronous
> execution is required.

### `Workbook::open_from_buffer_with_options(data, options)` / `Workbook.openBuffer(data, options?)`

Open a workbook from an in-memory buffer with custom parsing options.

**Rust:**

~~~~ rust
use sheetkit::{OpenOptions, Workbook};

let data = std::fs::read("report.xlsx")?;
let opts = OpenOptions::new().sheet_rows(50);
let wb = Workbook::open_from_buffer_with_options(&data, &opts)?;
~~~~

**TypeScript:**

~~~~ typescript
const data = fs.readFileSync("report.xlsx");
const wb = await Workbook.openBuffer(data, { sheetRows: 50 });
~~~~

> **Note (Node.js):** The `options` parameter is optional in all open methods.
> Use `Workbook.openBufferSync(data, options?)` for synchronous execution.

### `wb.openSheetReader(sheet, opts?)` (TypeScript only, async)

Open a forward-only streaming reader for the named sheet. Reads rows in batches
without loading the entire sheet into memory; pair with `readMode: "stream"`
for large workbooks.

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("large.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 500 });

// Async iterator yielding batches of JsRowData[]
for await (const batch of reader) {
  for (const row of batch) {
    console.log(row);
  }
}
~~~~

This table lists the available options for `openSheetReader`.

| Field       | Type      | Default | Description               |
| ----------- | --------- | ------- | ------------------------- |
| `batchSize` | `number?` | `1000`  | Number of rows per batch. |

**Returns:** `Promise<SheetStreamReader>`

### `wb.open_sheet_reader(sheet)` / `wb.open_sheet_reader_owned(sheet)` (Rust only)

Open a forward-only streaming reader in Rust. Use `open_sheet_reader` when the
reader lifetime can stay tied to `wb`, and `open_sheet_reader_owned` for FFI or
contexts requiring a self-contained reader.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::open("large.xlsx")?;

// Borrowed reader (lifetime tied to `wb`)
let reader = wb.open_sheet_reader("Sheet1")?;

// Owned reader (FFI-friendly, independent of `wb` lifetime)
let owned_reader = wb.open_sheet_reader_owned("Sheet1")?;
~~~~

The streaming reader enforces the same worksheet XML rules as other read APIs:

 -  Returns only rows that are direct children of `sheetData` and ignores
    content after the root element.
 -  Reports an error for worksheet XML ending before the root element closes,
    malformed or duplicate attributes, non-canonical cell references, or cells
    whose reference names a different row.
 -  Interprets cell values according to
    [How stored values are read](./cell.md#how-stored-values-are-read).

### `SheetStreamReader`

Forward-only streaming reader for worksheet data, created via
`wb.openSheetReader()`.

This table lists the methods on `SheetStreamReader`.

| Method                     | Return Type                    | Description                                                         |
| -------------------------- | ------------------------------ | ------------------------------------------------------------------- |
| `next(batchSize?)`         | `Promise<JsRowData[] \| null>` | Read the next batch, or `null` when done.                           |
| `close()`                  | `Promise<void>`                | Release resources (called automatically when `for await` finishes). |
| `[Symbol.asyncIterator]()` | `AsyncGenerator<JsRowData[]>`  | Async iterator yielding row batches.                                |

### `wb.getRowsBufferV2(sheet, options?)` (TypeScript only)

Serialize a sheet's cell data into a sparse v2 binary buffer with inline
strings. Unlike the v1 format (`getRowsBuffer`), v2 eliminates the global
string table so callers can decode rows incrementally. `options.limits` bounds
traversal the same way as `getRows`.

By default, every string is written inline with header version 2 (matching
SheetKit 1.0). Passing `stringReferences: true` stores each repeated shared
string once in its first cell and writes a 4-byte reference (cell type `0x08`)
in subsequent cells.

Buffers that contain string references carry header version 3; buffers without
repeated strings remain at version 2. `SheetData`, the bundled decoders, and
`setSheetDataBuffer` read both versions, whereas custom decoders must handle
cell type `0x08` or reject version 3 (SheetKit 1.0 decoders reject version 3).
Built-in readers (`getRows`, `getRowsRaw`, `getRowsIterator`, `toJSON`,
`toCSV`, `toHTML`) enable string references internally, and `getRowsBuffer`
(v1) ignores this option.

**TypeScript:**

~~~~ typescript
const bufV2 = wb.getRowsBufferV2("Sheet1");
const bufV3 = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
~~~~

In Rust, pass `TraversalOptions::default().with_string_references(true)` to
`sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_options`.

For the binary layout specification, see
[Architecture](../architecture.md#inline-string-format-v2) and
[Streaming and bulk transfer](./streaming-and-transfer.md).

**Returns:** `Buffer` (`Bytes`)

### `wb.set_sheet_data_buffer(sheet, buf, start_cell)` / `wb.setSheetDataBuffer(sheet, buf, startCell?)`

Decode a raw transfer buffer (`raw_transfer` v1 or `raw_transfer_v2` v2/v3) and
write its cells to `sheet`, placing the buffer's first cell at `start_cell`
(required in Rust; optional in TypeScript, defaulting to `"A1"`). Decoding uses
the workbook's traversal and formula limits, so a `trusted` workbook accepts
buffers larger than untrusted defaults. On error, the target sheet remains
unchanged. See [Streaming and bulk transfer](./streaming-and-transfer.md) for
buffer transfer workflows.

**Rust:**

~~~~ rust
let buf = std::fs::read("rows.bin")?; // written with getRowsBufferV2()
wb.set_sheet_data_buffer("Sheet1", &buf, "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setSheetDataBuffer("Sheet1", buf, "A1");
~~~~
