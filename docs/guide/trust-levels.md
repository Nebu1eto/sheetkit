# Trust Levels

SheetKit opens files from unknown sources with finite limits on size, count, and work, so a hostile file cannot exhaust memory or CPU. Files you produced yourself or received from a source you trust can exceed those limits and still be legitimate. The trust level of a workbook selects which limits apply.

A workbook is either **untrusted** or **trusted**. Untrusted keeps SheetKit's finite default limits. Trusted lifts SheetKit's quantity limits and keeps Excel's specification limits, the safety checks, the depth limits that protect the stack, and every limit you set explicitly. Memory, disk, and time are then bounded only by the system.

## Defaults

| How the workbook was created | Trust level |
| --- | --- |
| Opened from a file or buffer (`open`, `openBuffer`, `openWithPassword`, and their variants) | Untrusted, unless the open options say `trusted` |
| `Workbook::new()` / `new Workbook()` | Trusted |

A new workbook holds only data your application writes into it, so SheetKit treats it as trusted. If that data comes from your users, pass explicit limits to the calls that process it (see [Explicit limits](#explicit-limits)). The limits of `fromJSON` itself do not depend on the trust level.

## Opening a file as trusted

**Rust:**

```rust
use sheetkit::{OpenOptions, Trust, Workbook};

let opts = OpenOptions::new().trust(Trust::Trusted);
let wb = Workbook::open_with_options("export.xlsx", &opts)?;
assert_eq!(wb.trust(), Trust::Trusted);
```

**TypeScript:**

```typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("export.xlsx", { trust: "trusted" });
wb.trust; // 'trusted'
```

The `trust` option is accepted by every open function, including the buffer and password variants. In Node.js any value other than `'trusted'` or `'untrusted'` throws `invalid argument: trust must be trusted or untrusted`. In Rust, `Trust` parses from `"trusted"` and `"untrusted"` with `str::parse`, and any other string returns `Error::InvalidArgument` with the same message.

## What trusted lifts

Every limit in this table has a finite default for untrusted workbooks and none for trusted ones, except where the Trusted column gives a value.

| Area | Limit | Untrusted default | Trusted |
| --- | --- | --- | --- |
| Open | Outer input | 128 MiB | unlimited |
| Open | Archive entries (and central directory, 1 KiB per entry) | 4,096 | unlimited |
| Open | Declared and actual bytes of one entry | 256 MiB | unlimited |
| Open | Declared and actual bytes of all entries | 512 MiB | unlimited |
| Open | Compression ratio of one entry | 100 | unlimited |
| Open | Bytes of one XML part, including lazy sheet loads | 256 MiB | unlimited |
| Open | Package bytes retained by the workbook | 512 MiB | unlimited |
| Open | Parsed XML list elements | 1 GiB | unlimited |
| Open | XML events buffered while skipping list content, per scope | 4,194,304 | unlimited |
| Encryption | Container input, stream count, declared stream bytes, read stream bytes, package bytes | 128 MiB, 256, 512 MiB, 128 MiB, 128 MiB | unlimited |
| Encryption | Key-derivation iterations | 1,000,000 per pass, 3,000,000 in total | unlimited |
| VBA | All 13 `VbaLimits` fields | finite (64 MiB input) | unlimited |
| Save | Output bytes, bytes of one XML part, rows, cells | 512 MiB, 128 MiB, 10,000,000, 10,000,000 | unlimited |
| Stream writer | Cells, row XML, output, configuration entries and bytes | 10,000,000, 16 MiB, 512 MiB, 100,000, 16 MiB | unlimited |
| Traversal | Cells and output bytes (`getRows`, raw buffers, `toJSON`, rendering) | 10,000,000, 512 MiB | unlimited |
| Output | CSV (Node.js `toCSV` and CLI `convert` default; Rust `serialize_csv` and `serialize_csv_with_policy` keep the existing 64 MiB cap — use `serialize_csv_with_limit` for an explicit limit) | 64 MiB | unlimited (default) |
| Output | SVG rendering | 64 MiB | unlimited |
| Output | HTML (`toHTML`) | 512 MiB | unlimited |
| Output | `SheetData` positional cells (`toArray`, `rows`) | 10,000,000 or 4 per occupied cell | unlimited |
| Getters | Repeated payload copies in one call (pictures, comments, threaded comments, conditional formats) | 256 MiB | unlimited |
| Styles | Style table entries scanned by `addStyle` and `setConditionalFormat` | 130,860 | unlimited |
| Formula | Nesting depth, binary chain depth | 64, 512 | 128, 4,096 |
| Formula | Tokens and syntax-tree nodes of one formula | 16,384, 16,384 | 65,536, 32,768 |
| Formula | All other `FormulaLimits` fields | see [Formula Limits](../api-reference/advanced.md#formula-limits) | unlimited |

The compression-ratio floor (8 MiB) keeps its value but has no effect while the ratio is unlimited.

## What trusted keeps

These checks run in both modes:

- **Package structure**: ZIP structure checks (end-record search window, overlapping entries, local headers that match the central directory, CRC and declared sizes), part-name and relationship checks, and the compound-file checks of encrypted files. A non-empty entry with no compressed data is still rejected, with the ZIP error `archive entry declares N bytes but holds no compressed data`.
- **Encryption integrity**: Agile files are verified against their HMAC before their content is parsed. `require_authenticated_encryption` / `requireAuthenticatedEncryption` still refuses Standard Encryption.
- **Save safety**: the symbolic-link policy, the refusal of non-regular destinations, atomic replacement, XML escaping, and the save-time character filter.
- **Depth limits**: XML table nesting (128), namespace declarations in scope (128), formula nesting (at most 128), binary operator chains (at most 4,096), and formula evaluation recursion (1,024). On WebAssembly, evaluation also stops at a weighted ceiling on native recursion; see [Known Limitations](./known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).
- **Formula input**: the text of one formula is limited to 32,768 bytes by default, which holds Excel's 8,192-character maximum.
- **Excel specification limits**: 1,048,576 rows by 16,384 columns, 32,767 characters in a cell, 31 characters in a sheet name, hyperlink targets of 2,084 characters, and the cell style table size. The stream writer's row count and the traversal row and column counts stay at the grid size.
- **Number formats**: a value whose number-format code is longer than 4,096 bytes is still formatted as `General`.
- **Input validation**: numbers, references, names, and style IDs are checked on write and at save, as before.
- **CLI terminal output**: `read` and `get` keep their 64 MiB output cap.

Microsoft's [Excel specifications and limits](https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3) lists Excel's grid size, characters per cell, formula length and cell styles. SheetKit's cell style limit (65,430) is slightly below Excel's published figure (65,490).

## Explicit limits

A limit you set explicitly applies in both modes. Trust only changes the values used when you set nothing.

- **Open options**: a limit set to a value other than its untrusted default keeps that value under trusted. A value equal to the untrusted default counts as unset and is lifted. `max_unzip_size` / `maxUnzipSize` and `max_zip_entries` / `maxZipEntries` always apply as given.
- **Ceilings**: untrusted workbooks reject explicit values above each limit's hard ceiling (listed in each API reference). Trusted workbooks have no ceilings, except for the depth limits and the row and column counts above.
- **Per-call limits in Node.js**: options such as the formula, save, traversal, stream, encryption, and VBA limits start from the workbook's own defaults, and the fields you pass replace only those fields.
- **Per-call limits in Rust**: the `*_with_limits` methods take a complete struct. Build it from the workbook's defaults so the fields you do not set follow its trust level: `default_formula_limits`, `default_save_limits`, `default_stream_limits`, `default_traversal_limits`, `default_vba_limits`, `default_crypt_limits` (with the `encryption` feature), and `default_open_limits`.

**Rust:**

```rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1_000_000,
    ..wb.default_formula_limits()
};
wb.calculate_all_with_limits(limits)?;
```

**TypeScript:**

```typescript
wb.calculateAll({ operationRangeCells: 1_000_000 });
```

The methods without explicit limits (`calculate_all`, `save`, `get_rows`, and so on) use the workbook's defaults. Building limits from `FormulaLimits::secure_default()` or `SaveLimits::default()` gives the untrusted values even on a trusted workbook.

For CSV output, Node.js `toCSV` and CLI `convert` default to a 64 MiB CSV-output cap on untrusted workbooks and have no default CSV-output cap on trusted workbooks. Node.js `toCSV` still honors an explicit `maxOutputBytes` on trusted workbooks, and caps an explicit `maxOutputBytes` at 64 MiB on untrusted workbooks. In Rust, `serialize_csv` and `serialize_csv_with_policy` keep the existing 64 MiB cap; pass an explicit limit to `serialize_csv_with_limit(rows, policy, limit)`, or `u64::MAX` for no cap.

## Raising trust after open

Inspect a file untrusted first, then raise its trust when your checks pass:

**Rust:**

```rust
use sheetkit::{Trust, Workbook};

let mut wb = Workbook::open("upload.xlsx")?;
// ... check the sender, the sheet names, the size ...
wb.set_trust(Trust::Trusted)?;
wb.calculate_all()?;
```

**TypeScript:**

```typescript
const wb = await Workbook.open("upload.xlsx");
// ... check the sender, the sheet names, the size ...
wb.setTrust("trusted");
wb.calculateAll();
```

Trust can only be raised. Setting the current level again does nothing. Lowering fails with `workbook trust cannot be lowered from trusted to untrusted` (`Error::InvalidArgument` in Rust; Node.js throws with the message `invalid argument: workbook trust cannot be lowered from trusted to untrusted`) and leaves the workbook unchanged. In Node.js, `setTrust` also throws while an asynchronous save of the workbook is running.

Raising trust applies to every operation started afterwards: sheets and auxiliary parts loaded lazily after the call, formula operations, traversal and output, saves (including encrypted saves), new stream writers, and VBA extraction. Limits you set explicitly at open keep their values. Checks that ran during open are final: the input size, the entry count, the declared sizes, and the parts read at open were checked under the limits that applied then. A file that failed to open untrusted must be opened again with `trust: 'trusted'` / `Trust::Trusted`.

## The error hint

When a limit stops an operation and the limit is an untrusted default that trusted lifts, the error message ends with:

```text
; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
```

Rust and Node.js append the same text. In Rust, `ResourceLimitError::suggests_trust()` returns `true` for these errors; the Node.js `ResourceLimitError` has no such field, so check the message. The suggestion is decided by the limit value alone, so an error for a limit you set explicitly to the untrusted default value also shows this suggestion. Limits that trusted keeps, such as the grid size, never show it.

The skipped-event budget of the XML reader is reported as an XML error (`deserializer buffered 4194304 events, limit exceeded`) rather than a resource-limit error. It carries the same suffix, but `suggests_trust()` does not apply to it. In Node.js, the CSV, HTML, and `SheetData` positional limit errors raised in JavaScript carry the suffix when their limit equals the untrusted default.

## Command line

The CLI takes a global `--trusted` flag, accepted before or after the subcommand, that opens the input file as trusted for every subcommand. See [CLI](./cli.md#trusted-input).

## Runtime limits under trusted

Lifting SheetKit's limits leaves the limits of the platform:

- **Memory and disk.** A trusted workbook can use as much memory and temporary disk as its content needs.
- **Key derivation.** An Agile file with a very large iteration count is derived to the end, which can take a long time.
- **Raw row buffers.** `getRowsBuffer`, `getRowsBufferV2`, and the Rust raw-transfer functions use 32-bit offsets. A sheet whose buffer would pass 4 GiB fails with `row buffer <what> exceeds the 4 GiB range of its format`.
- **JavaScript.** V8's maximum string length and array size and Node.js's maximum `Buffer` length still apply. Exceeding them raises a `RangeError` or a native error.
- **ZIP64.** A trusted save writes an entry above 4 GiB, or an archive above the ZIP32 range, with ZIP64 fields. Readers without ZIP64 support cannot open such a file. Microsoft Excel 16.115 for Mac opened a 4.94 GB file of this kind on 2026-11-18. Files that do not need ZIP64 are written exactly as before.

## Large encrypted workbooks

A trusted workbook can be saved with a password and opened again when the encrypted package is larger than 4 GiB. Encryption and decryption are streamed in 4 KiB segments:

- **Saving** writes the unencrypted package to a temporary file (kept in memory up to 256 MiB), then encrypts it into the destination's temporary file. Plan for about twice the package size in free temporary disk.
- **Opening** decrypts into memory up to 256 MiB and into a temporary file above that, about the package size on disk. An Agile package is checked against its HMAC before any of it is parsed.
- **Untrusted workbooks** keep the previous behavior: the 128 MiB defaults and 2 GiB ceilings, processed in memory.

Standard Encryption can be read but not written; SheetKit always saves with Agile Encryption. On 2026-11-18, Microsoft Excel 16.115 for Mac opened a 4.94 GB encrypted workbook saved by SheetKit, and its first and last cell values matched what was written. Other applications have not been checked. Details are in [Known Limitations](./known-limitations.md#large-encrypted-workbooks-need-temporary-disk-space).
