## Workbook I/O

The `Workbook` is the central type. It represents an in-memory `.xlsx` file and provides all operations for reading and writing spreadsheet data.

### `Workbook::new()` / `new Workbook()`

Create a new empty workbook containing a single sheet named "Sheet1".

**Rust:**

```rust
use sheetkit::Workbook;

let wb = Workbook::new();
```

**TypeScript:**

```typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
```

### `Workbook::open(path)` / `Workbook.open(path)`

Open an existing `.xlsx` file from disk. Returns an error if the file cannot be read or is not a valid `.xlsx` archive.

**Rust:**

```rust
let wb = Workbook::open("report.xlsx")?;
```

**TypeScript:**

```typescript
const wb = await Workbook.open("report.xlsx");
```

> Note (Node.js): `Workbook.open(path)` is async and returns `Promise<Workbook>`. Use `Workbook.openSync(path)` for synchronous behavior.

### `wb.save(path)` / `wb.save(path)`

Save the workbook to a `.xlsx` file on disk. Overwrites the file if it already exists.

**Rust:**

```rust
wb.save("output.xlsx")?;
```

**TypeScript:**

```typescript
await wb.save("output.xlsx");
```

> Note (Node.js): `wb.save(path)` is async and returns `Promise<void>`. Use `wb.saveSync(path)` for synchronous behavior.

### `wb.save_with_options(path, limits, options)` / `wb.save(path, limits, options)`

Path saves write the workbook to a `.sheetkit-*` temporary file in the destination directory and then rename it over the destination. If the save fails or the application crashes before the rename, the previous file stays intact; a hard kill can leave an orphan `.sheetkit-*` file behind. By default SheetKit does not ask the operating system to flush data to storage, so a power loss or OS crash shortly after a successful save can leave the previous version, the new one, or, depending on the file system and mount options, an empty or incomplete file.

Pass `durable: true` when a save must survive a power loss. SheetKit then flushes the temporary file to storage before the rename and, on Unix, syncs the parent directory after it. On macOS the flush uses `F_FULLFSYNC` and costs several milliseconds per save. Windows has no directory sync, so only the file is flushed there. If the directory sync fails, the save returns an error whose message states that the new file is already in place. Network file systems and drives that ignore flush requests can weaken either guarantee.

**Rust:**

```rust
use sheetkit::SaveOptions;

wb.save_with_options("output.xlsx", wb.default_save_limits(), SaveOptions { durable: true })?;
```

**TypeScript:**

```typescript
// Sync
wb.saveSync("output.xlsx", undefined, { durable: true });

// Async
await wb.save("output.xlsx", undefined, { durable: true });
```

Encrypted saves accept the same option through `save_with_password_with_options` in Rust and the trailing `options` argument of `saveWithPasswordSync` and `saveWithPassword` in Node.js.

#### Symbolic links and the destination directory

When the destination is a symbolic link, a path save replaces the file the link points to and keeps the link. The final target must have an extension of the same workbook format as the path you passed (`report.xlsx` may point to `2024/report.XLSX` but not to `report.xlsm`, `.profile`, or a name without an extension); otherwise the save fails with an I/O error before anything is written. A destination that exists but is not a regular file, such as a directory or a FIFO, is refused the same way.

Following links means that anyone who can create files in the destination directory can decide which workbook file of that format your save replaces. SheetKit trusts the destination directory. When you save into a directory that other users can write to, such as a shared export folder or `/tmp`, refuse symbolic links. The save then fails if the destination is a link, and a link planted after that check is replaced by the new file, never written through.

**Rust:**

```rust
use sheetkit::{SaveOptions, SaveSymlinkPolicy};

wb.save_with_symlink_policy(
    "/srv/shared/report.xlsx",
    wb.default_save_limits(),
    SaveOptions::default(),
    SaveSymlinkPolicy::Refuse,
)?;
```

**TypeScript:**

```typescript
await wb.save("/srv/shared/report.xlsx", undefined, { followSymlinks: false });
```

Encrypted saves take the same policy through `save_with_password_with_symlink_policy` in Rust and `followSymlinks` in the `options` argument of `saveWithPasswordSync` and `saveWithPassword` in Node.js.

### `Workbook::open_from_buffer(data)` / `Workbook.openBufferSync(data)`

Open a workbook from an in-memory byte buffer instead of a file path. Useful for processing uploaded files or data received over the network.

**Rust:**

```rust
let data: Vec<u8> = std::fs::read("report.xlsx")?;
let wb = Workbook::open_from_buffer(&data)?;
```

**TypeScript:**

```typescript
// Sync
const data: Buffer = fs.readFileSync("report.xlsx");
const wb = Workbook.openBufferSync(data);

// Async
const wb2 = await Workbook.openBuffer(data);
```

> Note (Node.js): `Workbook.openBuffer(data)` is async and returns `Promise<Workbook>`. Use `Workbook.openBufferSync(data)` for synchronous behavior.

### `wb.save_to_buffer()` / `wb.writeBufferSync()`

Serialize the workbook to an in-memory byte buffer without writing to disk. Useful for sending files as HTTP responses or passing data between services.

**Rust:**

```rust
let buf: Vec<u8> = wb.save_to_buffer()?;
// buf contains valid .xlsx data
```

**TypeScript:**

```typescript
// Sync
const buf: Buffer = wb.writeBufferSync();

// Async
const buf2: Buffer = await wb.writeBuffer();
```

> Note (Node.js): `wb.writeBuffer()` is async and returns `Promise<Buffer>`. Use `wb.writeBufferSync()` for synchronous behavior.

### `wb.sheet_names()` / `wb.sheetNames`

Return the names of all sheets in workbook order.

**Rust:**

```rust
let names: Vec<&str> = wb.sheet_names();
```

**TypeScript:**

```typescript
const names: string[] = wb.sheetNames;
```

> Note: In TypeScript, `sheetNames` is a getter property, not a method.

### `wb.format()` / `wb.format`

Get the detected or assigned workbook format. The format determines which OOXML content type is used for `xl/workbook.xml` on save. When a workbook is opened from a file, the format is auto-detected from the content types in the package.

**Rust:**

```rust
use sheetkit::{Workbook, WorkbookFormat};

let wb = Workbook::open("report.xlsm")?;
let fmt: WorkbookFormat = wb.format();
assert_eq!(fmt, WorkbookFormat::Xlsm);
```

**TypeScript:**

```typescript
const wb = await Workbook.open("report.xlsm");
const fmt: string = wb.format; // "xlsm"
```

### `wb.set_format(format)` / `wb.format = ...`

Set the workbook format explicitly. This overrides the auto-detected format and controls the content type emitted on save.

**Rust:**

```rust
use sheetkit::{Workbook, WorkbookFormat};

let mut wb = Workbook::new();
wb.set_format(WorkbookFormat::Xlsm);
wb.save("macros.xlsm")?;
```

**TypeScript:**

```typescript
const wb = new Workbook();
wb.format = "xlsm";
await wb.save("macros.xlsm");
```

### `wb.trust()` / `wb.trust`

Return the workbook's trust level: untrusted for opened files unless the open options say otherwise, trusted for `Workbook::new()` / `new Workbook()`. The level selects the default limits of every operation. See [Trust Levels](../guide/trust-levels.md).

**Rust:**

```rust
use sheetkit::{Trust, Workbook};

let wb = Workbook::open("report.xlsx")?;
assert_eq!(wb.trust(), Trust::Untrusted);
assert_eq!(Workbook::new().trust(), Trust::Trusted);
```

**TypeScript:**

```typescript
const wb = await Workbook.open("report.xlsx");
wb.trust; // 'untrusted'
new Workbook().trust; // 'trusted'
```

> Note: In TypeScript, `trust` is a read-only getter. Change it with `setTrust`.

### `wb.set_trust(level)` / `wb.setTrust(level)`

Raise the trust level. Operations started afterwards, including sheets and auxiliary parts loaded lazily, use the limits of the new level. Limits set explicitly at open keep their values, and checks made during open stay final. Setting the current level again does nothing.

Lowering trust fails with `workbook trust cannot be lowered from trusted to untrusted` (`Error::InvalidArgument` in Rust; in Node.js an error whose message starts with `invalid argument:`) and leaves the workbook unchanged. In Node.js, a value other than `'trusted'` or `'untrusted'` throws `invalid argument: trust must be trusted or untrusted`, and the call also throws while an asynchronous save of the workbook is running.

**Rust:**

```rust
use sheetkit::{Trust, Workbook};

let mut wb = Workbook::open("upload.xlsx")?;
wb.set_trust(Trust::Trusted)?;
```

**TypeScript:**

```typescript
const wb = await Workbook.open("upload.xlsx");
wb.setTrust("trusted");
```

### Default limits (Rust)

These methods return the limits that operations without explicit limits use, resolved for the workbook's trust level. Build explicit limits from them with struct update syntax so the fields you do not set follow the workbook, for example `FormulaLimits { operation_range_cells: 1_000_000, ..wb.default_formula_limits() }`.

| Method | Used by |
| --- | --- |
| `default_open_limits()` | Parts read after open, such as lazily loaded sheets |
| `default_crypt_limits()` | Encrypted saves (requires the `encryption` feature) |
| `default_vba_limits()` | `get_vba_modules` |
| `default_save_limits()` | Saves without explicit limits |
| `default_stream_limits()` | New stream writers without explicit limits |
| `default_traversal_limits()` | Traversals without explicit limits (`get_rows`, raw buffers, rendering) |
| `default_formula_limits()` | Formula parsing, editing, and calculation without explicit limits |

In Node.js, every limit object you pass starts from these defaults, and the fields you set replace only those fields.

### WorkbookFormat

| Rust | TypeScript | Extension | Description |
| --- | --- | --- | --- |
| `WorkbookFormat::Xlsx` | `"xlsx"` | `.xlsx` | Standard spreadsheet (default) |
| `WorkbookFormat::Xlsm` | `"xlsm"` | `.xlsm` | Macro-enabled spreadsheet |
| `WorkbookFormat::Xltx` | `"xltx"` | `.xltx` | Template |
| `WorkbookFormat::Xltm` | `"xltm"` | `.xltm` | Macro-enabled template |
| `WorkbookFormat::Xlam` | `"xlam"` | `.xlam` | Macro-enabled add-in |

### Extension-Based Save

When saving, the target format is automatically inferred from the file extension. If the file path ends with a recognized extension (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam`), the workbook format is updated before writing. Unrecognized extensions return an error.

**Rust:**

```rust
let mut wb = Workbook::new();
// Format is inferred from the ".xlsm" extension
wb.save("output.xlsm")?;
assert_eq!(wb.format(), WorkbookFormat::Xlsm);
```

**TypeScript:**

```typescript
const wb = new Workbook();
await wb.save("output.xlsm"); // format set to xlsm automatically
```

When using `save_to_buffer()` / `writeBufferSync()`, the stored format is used as-is since there is no file extension to infer from. Set the format explicitly with `set_format()` before calling buffer save.

### VBA Preservation

Macro-enabled workbooks (`.xlsm`, `.xltm`) contain a VBA project blob (`xl/vbaProject.bin`). When such a file is opened and re-saved, the VBA project is preserved transparently. No additional API calls are needed -- the binary blob is stored in memory and written back on save.

```rust
// Open a macro-enabled file, modify data, save -- VBA macros are preserved
let mut wb = Workbook::open("with_macros.xlsm")?;
wb.set_cell_value("Sheet1", "A1", CellValue::String("Updated".into()))?;
wb.save("with_macros.xlsm")?;
```

```typescript
const wb = await Workbook.open("with_macros.xlsm");
wb.setCellValue("Sheet1", "A1", "Updated");
await wb.save("with_macros.xlsm"); // VBA preserved
```

### `OpenOptions`

Options for controlling how a workbook is opened and parsed. All fields are optional. The limit defaults in this table apply to untrusted workbooks. With `trust` set to trusted, every limit you leave unset, or set to its untrusted default, is unlimited; `maxUnzipSize` and `maxZipEntries` apply as given, and `compressionRatioFloorBytes` keeps its value. See [Trust Levels](../guide/trust-levels.md).

| Field | Rust type | TypeScript type | Default | Description |
| --- | --- | --- | --- | --- |
| `trust` | `Trust` | `'trusted' \| 'untrusted'?` | `'untrusted'` | Trust level of the opened workbook. Rust also offers `OpenOptions::trust`. |
| `read_mode` / `readMode` | `ReadMode` | `'lazy' \| 'eager' \| 'stream'?` | `'lazy'` | Controls how much of the file is parsed during open. |
| `aux_parts` / `auxParts` | `AuxParts` | `'deferred' \| 'eager'?` | `'deferred'` | Controls when auxiliary parts (comments, charts, images) are parsed. |
| `sheet_rows` / `sheetRows` | `Option<u32>` | `number?` | no row filter | Maximum number of rows to read per sheet. Rows beyond this limit are discarded; the finite open limits still apply when omitted. |
| `sheets` | `Option<Vec<String>>` | `string[]?` | all | Only parse sheets whose names are in this list. Unselected sheets exist in the workbook but contain no data. |
| `max_unzip_size` / `maxUnzipSize` | `Option<u64>` | `number?` | 512 MiB | Compatibility override for aggregate declared and actual ZIP bytes. Sets both aggregate limits and wins over them; applies as given in both trust modes. |
| `max_zip_entries` / `maxZipEntries` | `Option<usize>` | `number?` | 4,096 | Compatibility override for the archive entry limit. The central directory is also limited to 1 KiB per allowed entry. Applies as given in both trust modes. |
| `limits` | `OpenLimits` | n/a | finite secure defaults | Rust only. Independent limits for input, entries, XML, compression ratio, retained package bytes, and parsed XML elements. Node.js sets the fields below as top-level options. |
| `limits.outer_input_bytes` / `maxOuterInputBytes` | `u64` | `number?` | 128 MiB | Bytes accepted from the outer ZIP or encrypted container. |
| `limits.entry_declared_bytes` / `maxEntryDeclaredBytes` | `u64` | `number?` | 256 MiB | Size one archive entry may declare. Ceiling 1 GiB when untrusted. Rust also offers `OpenOptions::max_entry_declared_bytes`. |
| `limits.entry_actual_bytes` / `maxEntryActualBytes` | `u64` | `number?` | 256 MiB | Bytes actually read from one archive entry. Ceiling 1 GiB when untrusted. Rust also offers `OpenOptions::max_entry_actual_bytes`. |
| `limits.aggregate_declared_bytes` / `maxAggregateDeclaredBytes` | `u64` | `number?` | 512 MiB | Sum of the sizes archive entries declare. Ceiling 4 GiB when untrusted. `maxUnzipSize` wins when both are given. Rust also offers `OpenOptions::max_aggregate_declared_bytes`. |
| `limits.aggregate_actual_bytes` / `maxAggregateActualBytes` | `u64` | `number?` | 512 MiB | Bytes actually read from all archive entries. Ceiling 4 GiB when untrusted. `maxUnzipSize` wins when both are given. Rust also offers `OpenOptions::max_aggregate_actual_bytes`. |
| `limits.compression_ratio` / `maxCompressionRatio` | `u64` | `number?` | 100 | Uncompressed-to-compressed ratio of one entry above `compressionRatioFloorBytes`. Ceiling 1,000 when untrusted. Rust also offers `OpenOptions::max_compression_ratio`. |
| `limits.retained_package_bytes` / `maxRetainedPackageBytes` | `u64` | `number?` | 512 MiB | Raw package bytes the opened workbook retains. Ceiling 2 GiB when untrusted. Rust also offers `OpenOptions::max_retained_package_bytes`. |
| `limits.xml_bytes` / `maxXmlPartBytes` | `u64` | `number?` | 256 MiB | Bytes read from one XML part, including parts loaded lazily. |
| `limits.parsed_element_bytes` / `maxParsedElementBytes` | `u64` | `number?` | 1 GiB | Fixed size of each retained list element that XML parsing creates during one open or one lazy sheet load (such as shared strings and their runs, style records, and relationships), excluding its heap-owned data and allocation overhead. Worksheet rows and cells are not counted. Must be from 1 byte to 4 GiB when untrusted; under trusted, omitting it or passing the 1 GiB untrusted default lifts the cap, while any other positive value (a positive safe integer in Node.js) remains in effect and may exceed 4 GiB. Exceeding it fails with a `retained_bytes` resource-limit error in the `xml` category. Rust also offers `OpenOptions::max_parsed_element_bytes`. |
| `limits.compression_ratio_floor_bytes` / `compressionRatioFloorBytes` | `u64` | `number?` | 8 MiB | Entries at or below this decompressed size skip the compression-ratio check; larger entries are checked as a whole. `0` checks every entry; hard ceiling 1 GiB when untrusted. Has no effect on a trusted workbook unless the ratio is set explicitly. Non-empty entries with zero compressed bytes always reject. |
| `date_interpretation` / `dateInterpretation` | `DateInterpretation` | `'cellType' \| 'numFmt'?` | `'numFmt'` | Controls how date-formatted number cells are surfaced while reading. |
| `require_authenticated_encryption` / `requireAuthenticatedEncryption` | `bool` | `boolean?` | `false` | Reject password-protected files that use Standard Encryption, which has no integrity check. Requires the `encryption` feature in Rust. See [File Encryption](./advanced.md#file-encryption). |

#### ReadMode

| Value | Description |
| ------- | ------------- |
| `'lazy'` | Parse ZIP index and metadata only. Sheet XML is parsed on first access. Default for Node.js. |
| `'eager'` | Parse all sheets and auxiliary parts during open. Same behavior as previous versions. |
| `'stream'` | In the current Rust implementation, it follows the same open-path behavior as `'lazy'`: deferred sheet XML hydration and skipped eager auxiliary-part parsing. Keep using this mode for forward compatibility and streaming-oriented intent, and pair it with `openSheetReader()` when needed. |

#### AuxParts

| Value | Description |
|-------|-------------|
| `'deferred'` | Auxiliary parts are loaded on first access. Default. |
| `'eager'` | All auxiliary parts are parsed during open. |

#### DateInterpretation

OOXML stores dates as `t="n"` number cells with a date number format attached, so the cell type alone never tells you that a value is a date. Choose how the reader should resolve that ambiguity. All read paths (`get_cell_value`, `get_rows` / `get_cols`, and the streaming reader) honor this option identically.

| Value | Description |
|-------|-------------|
| `'numFmt'` | Default. Promote `t="n"` cells whose style references a built-in date format (IDs 14-22, 45-47) or a custom format code containing date/time tokens (`y`, `m`, `d`, `h`, `s`) to a date cell. Matches how Microsoft Excel authors files in practice. |
| `'cellType'` | Spec-literal. Only `t="d"` cells become dates; `t="n"` cells remain numbers regardless of their number format. Opt in when the raw cell type must be the source of truth. |

```rust
use sheetkit::{DateInterpretation, OpenOptions, Workbook};

// Opt into spec-literal interpretation (default is NumFmt).
let opts = OpenOptions::new().date_interpretation(DateInterpretation::CellType);
let wb = Workbook::open_with_options("strict.xlsx", &opts)?;
```

```typescript
// Default behavior already promotes Excel-authored date cells.
const wb = await Workbook.open("excel_report.xlsx");

// Or opt into spec-literal interpretation.
const strict = await Workbook.open("strict.xlsx", {
  dateInterpretation: "cellType",
});
```

### `Workbook::open_with_options(path, options)` / `Workbook.open(path, options?)`

Open a `.xlsx` file with custom parsing options. When no options are provided, behaves identically to `Workbook::open`.

**Rust:**

```rust
use sheetkit::{Workbook, OpenOptions};

// Read only the first 100 rows of the "Sales" sheet
let opts = OpenOptions::new()
    .sheet_rows(100)
    .sheets(vec!["Sales".to_string()]);
let wb = Workbook::open_with_options("report.xlsx", &opts)?;
```

**TypeScript:**

```typescript
// Read only the first 100 rows of the "Sales" sheet
const wb = Workbook.openSync("report.xlsx", {
  sheetRows: 100,
  sheets: ["Sales"],
});

// With ZIP safety limits
const wb2 = await Workbook.open("untrusted.xlsx", {
  maxUnzipSize: 500_000_000,  // 500 MB
  maxZipEntries: 5000,
});
```

### `Workbook::open_from_buffer_with_options(data, options)` / `Workbook.openBufferSync(data, options?)`

Open a workbook from an in-memory buffer with custom parsing options.

**Rust:**

```rust
let data = std::fs::read("report.xlsx")?;
let opts = OpenOptions::new().sheet_rows(50);
let wb = Workbook::open_from_buffer_with_options(&data, &opts)?;
```

**TypeScript:**

```typescript
const data = fs.readFileSync("report.xlsx");
const wb = Workbook.openBufferSync(data, { sheetRows: 50 });
```

> Note (Node.js): The options parameter is optional in all open methods. Omitting it preserves backward compatibility.

### `wb.openSheetReader(sheet, opts?)` (TypeScript only)

Open a forward-only streaming reader for the named sheet. Reads rows in batches without loading the entire sheet into memory. Best used with `readMode: 'stream'`.

```typescript
const wb = await Workbook.open("large.xlsx", { readMode: "stream" });
const reader = await wb.openSheetReader("Sheet1", { batchSize: 500 });

// Async iterator: yields batches of JsRowData[]
for await (const batch of reader) {
  for (const row of batch) {
    console.log(row);
  }
}
```

**Options:**

| Field | Type | Default | Description |
|---|---|---|---|
| `batchSize` | `number?` | `1000` | Number of rows per batch. |

**Returns:** `Promise<SheetStreamReader>`

### `wb.open_sheet_reader(sheet)` / `wb.open_sheet_reader_owned(sheet)` (Rust)

Rust provides equivalent streaming reader APIs on `Workbook`:

```rust
use sheetkit::Workbook;

let wb = Workbook::open("large.xlsx")?;

// Borrowed reader (lifetime tied to `wb`)
let mut reader = wb.open_sheet_reader("Sheet1")?;

// Owned reader (FFI-friendly, not tied to `wb` lifetime)
let mut owned_reader = wb.open_sheet_reader_owned("Sheet1")?;
```

Use `open_sheet_reader` for normal Rust workflows and `open_sheet_reader_owned` for contexts where a self-contained reader object is required.

The reader returns only rows that are direct children of `sheetData`, ignores content after the root element, and reports worksheet XML that ends before the root element closes, malformed or duplicate attributes, non-canonical cell references, and a cell whose reference names another row as errors, as the other read APIs do. Cell values follow [How stored values are read](./cell.md#how-stored-values-are-read).

### `SheetStreamReader`

Forward-only streaming reader for worksheet data. Created via `Workbook.openSheetReader()`.

**Methods:**

| Method | Return Type | Description |
| --- | --- | --- |
| `next(batchSize?)` | `Promise<JsRowData[] \| null>` | Read the next batch. Returns `null` when done. |
| `close()` | `Promise<void>` | Release resources. Called automatically by `for await`. |
| `[Symbol.asyncIterator]()` | `AsyncGenerator<JsRowData[]>` | Async iterator yielding batches. |

### `wb.getRowsBufferV2(sheet, options?)` (TypeScript only)

Serialize a sheet's cell data into a v2 binary buffer with inline strings. Unlike the v1 format (`getRowsBuffer`), the v2 format eliminates the global string table, enabling incremental row-by-row decoding. The v2 format is always sparse, and `options.limits` bounds the traversal as it does for `getRows`.

By default every string is written inline and the header says version 2, the format SheetKit 1.0 produced. With `stringReferences: true`, a shared string that several cells use is stored once, in its first cell, and later cells hold a 4-byte reference to that cell (cell type `0x08`). A buffer that contains such references carries version 3 in its header; one without repeated strings stays at version 2. `SheetData`, the bundled decoders, and `setSheetDataBuffer` read both versions. A custom decoder must handle cell type `0x08` or reject version 3, and decoders from SheetKit 1.0 reject it. In Rust, pass `TraversalOptions::default().with_string_references(true)` to `sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_options`.

```typescript
const bufV2 = wb.getRowsBufferV2("Sheet1");
const compact = wb.getRowsBufferV2("Sheet1", { stringReferences: true });
```

The layout is described in [Architecture](../architecture.md#inline-string-format-v2).

**Returns:** `Buffer`

---
