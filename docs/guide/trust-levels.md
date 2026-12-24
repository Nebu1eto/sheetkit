Trust Levels
============

SheetKit opens files from unknown sources with finite limits on size, count,
and work so hostile files cannot exhaust memory or CPU. Legitimate files that
you generate internally or receive from a trusted system can exceed those
limits. Each workbook carries a trust level that selects which limit profile
applies:

 -  **`untrusted`**: Applies SheetKit's finite default quantity limits. This is
    the default for opened files.
 -  **`trusted`**: Lifts SheetKit's quantity limits while keeping Excel
    specification limits, structural and safety checks, stack depth bounds, and
    any explicit limits you pass. Memory, disk, and time are then bounded only
    by the system. This is the default for newly created workbooks.

Open a file as `trusted` when it comes from your own systems or another trusted
source and hits a default limit. Keep the default `untrusted` level for user
uploads and other files of unknown origin.


Defaults
--------

The default trust level depends on how the workbook is created or opened:

| Source                                                                                | Trust level                                          |
| ------------------------------------------------------------------------------------- | ---------------------------------------------------- |
| Opened from a file or buffer (`open`, `openBuffer`, `openWithPassword`, and variants) | `untrusted`, unless `trust` is set to `trusted`      |
| `Workbook::new()` / `new Workbook()`                                                  | `trusted`                                            |
| CLI                                                                                   | `untrusted`, or `trusted` when `--trusted` is passed |

A new workbook starts `trusted` because your application supplies its contents.
If you populate a new workbook with untrusted user input, pass explicit limits
to save or calculation calls (see [Explicit limits](#explicit-limits)).
`fromJSON` keeps the same default limits regardless of trust level.


Opening a file as trusted
-------------------------

Pass `Trust::Trusted` in Rust or `{ trust: "trusted" }` in TypeScript when
opening a file or buffer from a trusted source:

**Rust:**

~~~~ rust
use sheetkit::{OpenOptions, Trust, Workbook};

let opts = OpenOptions::new().trust(Trust::Trusted);
let wb = Workbook::open_with_options("internal-report.xlsx", &opts)?;
assert_eq!(wb.trust(), Trust::Trusted);
~~~~

`OpenOptions::trust` applies to all open functions that take `OpenOptions`
(`open_with_options`, `open_from_buffer_with_options`,
`open_with_password_with_options`, and
`open_from_buffer_with_password_with_options`). `Trust` parses `"trusted"` and
`"untrusted"` via `FromStr`; any other string returns `Error::InvalidArgument`
with `trust must be trusted or untrusted`.

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("internal-report.xlsx", { trust: "trusted" });
wb.trust; // 'trusted'
~~~~

The `trust` option is accepted by `open`, `openSync`, `openBuffer`,
`openBufferSync`, `openWithPassword`, `openWithPasswordSync`,
`openBufferWithPassword`, and `openBufferWithPasswordSync`. Any value other
than `'trusted'` or `'untrusted'` throws
`invalid argument: trust must be trusted or untrusted`.


What trusted lifts
------------------

Every limit in this table has a finite default for untrusted workbooks and
becomes unlimited (or higher, where a numeric value is shown) under `trusted`:

| Area          | Limit                                                                                         | Untrusted default                                                | Trusted            |
| ------------- | --------------------------------------------------------------------------------------------- | ---------------------------------------------------------------- | ------------------ |
| Open          | Outer input (`maxOuterInputBytes`)                                                            | `128 MiB`                                                        | Unlimited          |
| Open          | Archive entries (`maxZipEntries`) and central directory (1 KiB per entry)                     | `4,096` (`4 MiB`)                                                | Unlimited          |
| Open          | Declared and actual bytes of one entry                                                        | `256 MiB`                                                        | Unlimited          |
| Open          | Declared and actual bytes of all entries                                                      | `512 MiB`                                                        | Unlimited          |
| Open          | Compression ratio (`maxCompressionRatio`)                                                     | `100`                                                            | Unlimited          |
| Open          | One XML part (`maxXmlPartBytes`), including lazy sheet loads                                  | `256 MiB`                                                        | Unlimited          |
| Open          | Retained package bytes (`maxRetainedPackageBytes`)                                            | `512 MiB`                                                        | Unlimited          |
| Open          | Parsed XML list elements (`maxParsedElementBytes`)                                            | `1 GiB`                                                          | Unlimited          |
| Open          | Skipped XML events buffered per scope                                                         | `4,194,304`                                                      | Unlimited          |
| Encryption    | Container input, stream count, declared/read stream bytes, package bytes                      | `128 MiB`, `256`, `512 MiB` / `128 MiB`, `128 MiB`               | Unlimited          |
| Encryption    | Key-derivation iterations                                                                     | `1,000,000` per pass, `3,000,000` total                          | Unlimited          |
| VBA           | All 13 `VbaLimits` fields                                                                     | Finite (`64 MiB` input)                                          | Unlimited          |
| Save          | Output bytes, one XML part, rows, cells                                                       | `512 MiB`, `128 MiB`, `10,000,000`, `10,000,000`                 | Unlimited          |
| Stream writer | Cells, row XML, output, config entries, config bytes                                          | `10,000,000`, `16 MiB`, `512 MiB`, `100,000`, `16 MiB`           | Unlimited          |
| Traversal     | Cells and output bytes (`getRows`, raw buffers, `toJSON`, rendering)                          | `10,000,000`, `512 MiB`                                          | Unlimited          |
| Output        | CSV output (Node.js `toCSV` and CLI `convert` defaults)                                       | `64 MiB`                                                         | Unlimited          |
| Output        | SVG rendering                                                                                 | `64 MiB`                                                         | Unlimited          |
| Output        | HTML (`toHTML`)                                                                               | `512 MiB`                                                        | Unlimited          |
| Output        | `SheetData` positional cells (`toArray`, `rows`)                                              | `10,000,000` or 4 per occupied cell                              | Unlimited          |
| Getters       | Repeated payload copies per call (pictures, comments, threaded comments, conditional formats) | `256 MiB`                                                        | Unlimited          |
| Styles        | Style table entries scanned by `addStyle` and `setConditionalFormat`                          | `130,860`                                                        | Unlimited          |
| Formula       | Nesting depth and binary chain depth                                                          | `64`, `512`                                                      | `128`, `4,096`     |
| Formula       | Tokens and syntax-tree nodes per formula                                                      | `16,384`, `16,384`                                               | `65,536`, `32,768` |
| Formula       | All other lifted `FormulaLimits` fields                                                       | See [Formula Limits](../api-reference/formula.md#formula-limits) | Unlimited          |

The compression-ratio floor (`8 MiB`, `compressionRatioFloorBytes`) keeps its
value in both modes, though it has no effect while `maxCompressionRatio` is
unlimited. Rust's `serialize_csv` and `serialize_csv_with_policy` always keep
the `64 MiB` cap (see [Explicit limits](#explicit-limits)).


What trusted keeps
------------------

Trust only changes quantity budgets. The following checks and specification
limits remain active in both modes:

 -  **Package structure**: ZIP structure checks (end-record search window,
    overlapping entries, local headers matching the central directory, CRC and
    declared sizes), part-name and relationship checks, and CFB checks for
    encrypted files. A non-empty entry without compressed data is still
    rejected with `archive entry declares N bytes but holds no compressed data`.
 -  **Encryption integrity**: Agile files are verified against their HMAC
    before content parsing. `require_authenticated_encryption` /
    `requireAuthenticatedEncryption` still rejects Standard Encryption.
 -  **Save safety**: The symbolic-link policy, refusal of non-regular
    destinations, atomic replacement, XML escaping, and the save-time character
    filter.
 -  **Depth limits**: XML table nesting (`128`), namespace declarations in
    scope (`128`), formula nesting (`128`), binary operator chains (`4,096`),
    and formula evaluation recursion (`1,024`). On WebAssembly, evaluation also
    enforces a weighted cap on native recursion; see
    [Known Limitations](./known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).
 -  **Formula arrays**: one array in a formula has at most `2,097,152`
    elements.
 -  **Formula input**: `per_formula_input_bytes` defaults to `32,768` bytes in
    both modes (enough for Excel's `8,192`-character limit in UTF-8). Pass an
    explicit `FormulaLimits` value when you need longer formula text.
 -  **Excel specification limits**: `1,048,576` rows by `16,384` columns
    (`StreamLimits` row count `1,048,576` and `TraversalLimits` row and column
    counts `1,048,576` × `16,384` stay at the grid size), `32,767` characters
    (UTF-16 code units) per cell, `31` characters per sheet name, `2,084`
    characters for hyperlink targets and display text (`255` for tooltips), and
    `65,430` cell styles.
 -  **Number formats**: Values whose number-format code exceeds `4,096` bytes
    format as `General`.
 -  **Input validation**: Numbers, cell references, defined names, and style
    IDs are validated on write and at save.
 -  **CLI terminal output**: `read` and `get` keep their `64 MiB` output cap.

Microsoft's [Excel specifications and limits] lists Excel's grid size,
characters per cell, formula length, and cell styles. SheetKit's cell style
limit (`65,430`) is slightly below Excel's published figure (`65,490`).

[Excel specifications and limits]: https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3


Explicit limits
---------------

An explicit limit always applies in both trust modes. You can still run an
individual operation under a tighter bound on a `trusted` workbook.

 -  **Open options**: A field set to a value different from its untrusted
    default keeps that value under `trusted`; a field equal to the untrusted
    default counts as unset and is lifted. `max_unzip_size` / `maxUnzipSize`
    and `max_zip_entries` / `maxZipEntries` always apply as given.
 -  **Ceilings**: Untrusted workbooks reject explicit values above each limit's
    hard ceiling (listed in the API reference). Trusted workbooks have no
    ceilings except the depth limits and grid dimensions above.
 -  **Per-call limits in Node.js**: Options for formula, save, traversal,
    stream, encryption, and VBA operations start from the workbook's defaults,
    and fields you pass override only those fields. `getRowsBuffer`,
    `getRowsBufferV2`, and `getFormulaCells` also start from the workbook's
    defaults.
 -  **Per-call limits in Rust**: The `*_with_limits` methods take a full
    struct. Build from `wb.default_formula_limits()`,
    `wb.default_save_limits()`, `wb.default_stream_limits()`,
    `wb.default_traversal_limits()`, `wb.default_vba_limits()`,
    `wb.default_crypt_limits()` (with the `encryption` feature), or
    `wb.default_open_limits()` so unset fields follow the workbook's trust
    level.

Build custom Rust limits from the workbook's defaults:

~~~~ rust
use sheetkit::{FormulaLimits, SaveLimits};

let formula = FormulaLimits {
    operation_range_cells: 1_000_000,
    ..wb.default_formula_limits()
};
wb.calculate_all_with_limits(formula)?;

let save = SaveLimits {
    output_bytes: 256 * 1024 * 1024,
    ..wb.default_save_limits()
};
wb.save_with_limits("output.xlsx", save)?;
~~~~

In TypeScript, pass only the fields you want to override:

~~~~ typescript
const wb = await Workbook.open("internal-report.xlsx", { trust: "trusted" });
wb.calculateAll({ operationRangeCells: 1_000_000 });
~~~~

Methods without explicit limits (`calculate_all`, `save`, `get_rows`, and
similar calls) use the workbook's defaults. Constructors such as
`FormulaLimits::secure_default()` and `SaveLimits::default()` always return
untrusted defaults, even if passed to a trusted workbook.

CSV output limits differ slightly by runtime and command:

| Runtime / Command                                  | Untrusted default | Trusted default | Explicit limit behavior                                                                            |
| -------------------------------------------------- | ----------------- | --------------- | -------------------------------------------------------------------------------------------------- |
| Node.js `toCSV`                                    | `64 MiB`          | Unlimited       | Honors `maxOutputBytes` on trusted; caps explicit values at `64 MiB` on untrusted                  |
| CLI `convert`                                      | `64 MiB`          | Unlimited       | Controlled by `--trusted`                                                                          |
| Rust `serialize_csv` / `serialize_csv_with_policy` | `64 MiB`          | `64 MiB`        | Always `64 MiB`; use `serialize_csv_with_limit(rows, policy, limit)` (or `u64::MAX` for unlimited) |


Raising trust after open
------------------------

You can open a file as `untrusted`, inspect its metadata, and raise its trust
level before running heavier operations:

**Rust:**

~~~~ rust
use sheetkit::{Trust, Workbook};

let mut wb = Workbook::open("upload.xlsx")?;
// Inspect sheet names, document properties, and dimensions first
wb.set_trust(Trust::Trusted)?;
wb.calculate_all()?;
~~~~

**TypeScript:**

~~~~ typescript
const wb = await Workbook.open("upload.xlsx");
// Inspect sheet names, document properties, and dimensions first
wb.setTrust("trusted");
wb.calculateAll();
~~~~

Trust elevation follows these rules:

 -  Setting the current trust level again does nothing.
 -  Lowering trust fails with
    `workbook trust cannot be lowered from trusted to untrusted`
    (`Error::InvalidArgument` in Rust; `invalid argument: ...` in Node.js) and
    leaves the workbook unchanged. In Node.js, `setTrust` also throws while an
    async save of the workbook is running.
 -  Raising trust applies to all operations started afterward: lazy sheet
    loads, auxiliary parts, getters, traversal, CSV/HTML/SVG/JSON output,
    formula parsing and calculation, saves (including encrypted saves), new
    stream writers, and VBA extraction.
 -  Explicit limits set at open retain their values after raising trust.
 -  Checks completed during open (input size, entry count, declared sizes, and
    parts read at open) are final. A file that fails to open untrusted must be
    reopened with `Trust::Trusted` / `trust: 'trusted'`.
 -  Existing `StreamReader` and `StreamWriter` instances keep the limits they
    were created with.


The error hint
--------------

When an operation fails because a limit equals its untrusted default and
`trusted` lifts that limit, the error message ends with:

~~~~ text
; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
~~~~

For example, opening a workbook with `4,097` ZIP entries under the default
untrusted profile fails with:

~~~~ text
resource limit exceeded: operation=workbook_open category=archive dimension=entry_count limit=4096 observed=4097 stage=inspect; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
~~~~

The hint follows these rules:

 -  Both Rust and Node.js append the same suffix whenever the effective limit
    equals the untrusted default, even if you passed that value explicitly.
    Limits that `trusted` keeps (such as Excel grid dimensions) never show it.
 -  In Rust, `ResourceLimitError::suggests_trust()` returns `true` for these
    errors; in Node.js, check the error message on `ResourceLimitError`.
 -  The XML reader's skipped-event error
    (`deserializer buffered 4194304 events, limit exceeded`) is an XML error
    rather than a `ResourceLimitError`, so it carries the suffix without
    `suggests_trust()`.
 -  Node.js errors raised on CSV, HTML, and `SheetData` positional limits
    include the suffix when their effective limit equals the untrusted default.


Command line
------------

The CLI accepts a global `--trusted` flag before or after the subcommand to
open the input file as trusted across every subcommand. See
[CLI](./cli.md#trusted-input).


Runtime limits under trusted
----------------------------

When SheetKit lifts its quantity limits, platform and format constraints still
apply:

 -  **Memory and disk**: A trusted workbook uses as much RAM and temporary disk
    space as its data requires.
 -  **Key derivation**: An Agile-encrypted file with a large spin count is
    derived to completion, which can take significant time.
 -  **Raw row buffers**: `getRowsBuffer`, `getRowsBufferV2`, and the Rust
    raw-transfer functions use 32-bit offsets. A sheet whose serialized buffer
    exceeds `4 GiB` fails with
    `row buffer <what> exceeds the 4 GiB range of its format`.
 -  **JavaScript**: V8's maximum string length and array size and Node.js's
    maximum `Buffer` length still apply and raise `RangeError` or a native
    error if exceeded.
 -  **ZIP64**: A trusted save writes ZIP64 fields for entries larger than
    `4 GiB` or archives exceeding the ZIP32 range. Readers without ZIP64
    support cannot open these files. Microsoft Excel 16.115 for Mac opened a
    4.94 GB file written this way; files within ZIP32 bounds are written as
    before.


Large encrypted workbooks
-------------------------

Trusted workbooks can save with a password and reopen encrypted packages larger
than `4 GiB`. Encryption and decryption stream in `4 KiB` segments:

 -  **Saving**: Writes the unencrypted package in memory up to `256 MiB` and
    spools to a temporary file above that, then encrypts into a temporary file
    at the destination before replacing the target. Plan for about twice the
    package size in free temporary disk space.
 -  **Opening**: Decrypts in place into memory up to `256 MiB` and into a
    temporary file above that, requiring roughly the package size in temporary
    disk space. Agile packages are verified against their HMAC before parsing.
 -  **Untrusted workbooks**: Keep the `128 MiB` defaults and `2 GiB` ceilings,
    processed in memory.

Standard Encryption files can be read, while SheetKit always saves using Agile
Encryption. Microsoft Excel 16.115 for Mac opened a 4.94 GB encrypted workbook
saved by SheetKit with matching first and last cell values; other applications
have not been checked. Details are in
[Known Limitations](./known-limitations.md#large-encrypted-workbooks-need-temporary-disk-space).
