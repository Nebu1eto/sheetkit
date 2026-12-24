Migrating to 1.1
================

SheetKit 1.1 tightens how it reads, writes, and evaluates files from untrusted
sources, while raising default limits so large legitimate workbooks continue to
work. Most applications upgrade without code changes. This guide lists every
observable change from 1.0.x, who it affects, and what to update across the
Rust crates, `@sheetkit/node`, and the CLI.

If you are upgrading from 0.5.1, read
[Migrating from 0.5.1 to 1.0](./migration-v1.md) first.


What to check first
-------------------

Most applications upgrade without code changes. Check whether your code relies
on any of these changes first:

 -  **Opened files are untrusted; new workbooks are trusted.** Files you open
    default to `untrusted` and keep finite limits. Workbooks created with
    `Workbook::new()` or `new Workbook()` start as `trusted` and lift most
    quantity limits (keeping Excel specification limits, depth bounds, and
    finite per-formula defaults), so pass explicit operation limits when
    populating a new workbook from untrusted data. Open trusted files with
    `trust: 'trusted'` (`OpenOptions::new().trust(Trust::Trusted)` in Rust);
    see [Trust levels](#trust-levels).
 -  **Formula limits are much higher.** `calculateAll` and other formula
    operations accept much larger workbooks by default. Pass lower limits when
    evaluating formulas in untrusted files; see
    [Untrusted input](#untrusted-input).
 -  **Whole-column and whole-row references calculate.** `SUM(A:A)` and
    `SUM(1:1)` evaluate to a value instead of returning a parse error or
    `#VALUE!`.
 -  **Blank cells in formulas follow Excel.** Criteria, lookups, comparisons,
    and single-value range positions now match Excel behavior; see
    [Blank cells in formulas](#blank-cells-in-formulas).
 -  **Invalid cell values in ordinary cells fail every read.** Readers now
    reject out-of-range shared-string indexes and non-finite numbers in
    ordinary cells (`getCellValue` and the row stream reader already rejected
    out-of-range shared-string indexes in 1.0.1, while bulk readers could
    return empty strings or non-finite numbers). Malformed cached formula
    results can still be omitted without failing the read.
 -  **Padded text keeps its whitespace.** Shared strings, inline strings,
    comments, and formula text preserve padding around non-whitespace text
    within XML normalization rules. Whitespace-only text is not preserved on
    every read path, and ordinary worksheet reads still trim `<v>`.
 -  **Node.js rows keep column positions.** Sparse `SheetData` rows index from
    `minCol` with `null` for gaps, sparse CSV emits an empty field for each
    missing column from column A, and sparse HTML starts at the first buffered
    column and may collapse gaps with `colspan`.
 -  **Stream writer styles are checked at save.** Saving fails with
    `style not found` if a streamed cell, row, or column references a style ID
    that has not been registered.
 -  **Hyperlink and conditional format references.** Hyperlink cells accept any
    A1 spelling and store the canonical form. Conditional format ranges are
    validated, and whole-column and whole-row ranges are stored in Excel's
    explicit bounds form (`A1:A1048576`, `A1:XFD1`).
 -  **Rust struct literals.** `OpenLimits`, `FormulaLimits`, and `OpenOptions`
    (and `SharedItems` and `PivotTableDefinition` in `sheetkit-xml`) add new
    public fields. Exhaustive struct literals written for 1.0.1 no longer
    compile; see [Rust API](#rust-api).
 -  **Dates use `jiff` instead of `chrono`.** Public Rust date conversion
    functions and `CellValue` `From` impls now use `jiff::civil::Date` and
    `jiff::civil::DateTime` (covering years `-9999` through `9999`),
    `serial_to_date` / `serial_to_datetime` return `None` after `9999-12-31`,
    and `TODAY()` / `NOW()` resolve the local time zone through `jiff`. See
    [Rust API](#rust-api).
 -  **Date cells, `DATE`, and Node.js `DateValue`.** Newly written
    `StreamWriter` dates and cached formula dates emit `t="d"` only for serials
    in `1900` through `9999` whose rounded time is below `24:00:00`, falling
    back to plain numeric cells otherwise. Unchanged `t="d"` cells in opened
    workbooks keep their type, `DATE` returns `#NUM!` before serial `0`, and
    native Node.js `DateValue` results always include `iso: null` on conversion
    failure; see
    [Date cells and cached formula dates](#date-cells-and-cached-formula-dates),
    [`DATE` before serial 0](#date-before-serial-0), and
    [Date values and input types](#date-values-and-input-types).
 -  **Stricter package checks.** Some malformed ZIP structures, invalid part
    names, and multi-owner shared parts that 1.0 opened now fail to open.
 -  **CSV quoting.** Default CSV output also quotes fields containing `;` or
    TAB; see [CSV and CLI output](#csv-and-cli-output).
 -  **Saved bytes.** The direct worksheet row-and-cell writer produces the same
    XML as the serde writer for the same worksheet model, while 1.1 changes
    text serialization, chart and drawing roots, pivot cache records,
    content-type entries, and compressed output depending on the deflate
    backend; see [Saved archive bytes](#saved-archive-bytes).
 -  **Charts.** Row and column edits now succeed in workbooks containing charts
    read from a file, and newly serialized chart and drawing parts use prefixed
    root elements; see [Charts](#charts).


Trust levels
------------

Every workbook carries a trust level: `untrusted` or `trusted`. `untrusted`
enforces all finite default limits. `trusted` lifts most quantity limits while
keeping Excel specification limits, safety checks, depth bounds, and finite
per-formula defaults. Passing a value equal to the untrusted default at open is
treated as omitted, except for explicit ZIP-entry and unzip-size overrides. The
full breakdown is in [Trust Levels](./trust-levels.md).

### Defaults

The table below shows the default trust level for each workbook creation path.

| Workbook                             | 1.1 trust level | Effect compared with 1.0                                                                                           |
| ------------------------------------ | --------------- | ------------------------------------------------------------------------------------------------------------------ |
| Opened from a file or buffer         | `untrusted`     | Same limits as 1.0, plus the changes on this page                                                                  |
| `Workbook::new()` / `new Workbook()` | `trusted`       | Lifts most default quantity limits on saves, formulas, traversal, and outputs (finite per-formula defaults remain) |

A new workbook holds only data written by your application, so 1.1 marks it
`trusted`. When populating a new workbook from external data (for example via
`fromJSON`), pass explicit limits to formula, save, and traversal calls.

To open a file from a trusted source as trusted, pass `Trust::Trusted` in Rust,
`{ trust: 'trusted' }` in Node.js, or `--trusted` in the CLI:

~~~~ rust
use sheetkit::{OpenOptions, Trust, Workbook};

let wb = Workbook::open_with_options(
    "export.xlsx",
    &OpenOptions::new().trust(Trust::Trusted),
)?;
~~~~

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('export.xlsx', { trust: 'trusted' });
~~~~

**Impact:** Code that assumes workbooks created with `new Workbook()` enforce
1.0's default limits.

**Action:** Pass explicit limits to save, formula, and traversal calls when
loading untrusted data into a new workbook.

### Raising trust after open

`Workbook::set_trust(Trust::Trusted)` / `wb.setTrust('trusted')` raises the
trust level of an open workbook, and `Workbook::trust()` / `wb.trust` reads the
current level. Trust can only increase: setting the current level again is a
no-op, and lowering trust fails with
`workbook trust cannot be lowered from trusted to untrusted`
(`Error::InvalidArgument` in Rust, `invalid argument: ...` in Node.js).

Operations started afterward—including lazily loaded sheets, auxiliary parts,
saves, and calculations—use the trusted limits. Open-time checks remain final,
so a file that failed to open as `untrusted` must be reopened as `trusted`.

### New Node.js open options

Node.js now exposes every open limit defined in Rust's `OpenLimits`. Alongside
`maxParsedElementBytes` (see [Opening](#opening)), 1.1 adds `trust` and six
fields matching Rust `OpenLimits`:

| Node.js                     | Rust                                   | Untrusted default | Ceiling (untrusted) |
| --------------------------- | -------------------------------------- | ----------------- | ------------------- |
| `trust`                     | `OpenOptions::trust`                   | `'untrusted'`     | n/a                 |
| `maxEntryDeclaredBytes`     | `OpenLimits::entry_declared_bytes`     | 256 MiB           | 1 GiB               |
| `maxEntryActualBytes`       | `OpenLimits::entry_actual_bytes`       | 256 MiB           | 1 GiB               |
| `maxAggregateDeclaredBytes` | `OpenLimits::aggregate_declared_bytes` | 512 MiB           | 4 GiB               |
| `maxAggregateActualBytes`   | `OpenLimits::aggregate_actual_bytes`   | 512 MiB           | 4 GiB               |
| `maxCompressionRatio`       | `OpenLimits::compression_ratio`        | 100               | 1,000               |
| `maxRetainedPackageBytes`   | `OpenLimits::retained_package_bytes`   | 512 MiB           | 2 GiB               |

Under `trust: 'trusted'`, omitting any of the six numeric options or setting it
to its untrusted default applies the trusted profile (unlimited). Any other
value must be a positive JavaScript safe integer and remains enforced. When
provided, `maxUnzipSize` overrides both aggregate byte limits. Invalid values
(`NaN`, infinity, fractions, negative numbers, or unsafe integers) throw
`invalid argument: <name> must be a finite non-negative safe integer`, and `0`
throws a resource-limit error.

### Per-call limits start from the workbook

How per-call limits inherit workbook defaults changed in 1.1:

 -  In Rust, methods without `_with_limits` (`calculate_all`, `save`,
    `get_rows`, and others) use the workbook's trust-level defaults, exposed
    via `default_open_limits()`, `default_crypt_limits()`,
    `default_vba_limits()`, `default_save_limits()`, `default_stream_limits()`,
    `default_traversal_limits()`, and `default_formula_limits()`. Build custom
    limits from those defaults, for example
    `FormulaLimits { operation_range_cells: 1_000_000, ..wb.default_formula_limits() }`
    or `SaveLimits { output_bytes: n, ..wb.default_save_limits() }`.
 -  Constructors such as `SaveLimits::default()` and
    `FormulaLimits::secure_default()` still return 1.0's untrusted defaults.
    Passing them to a `_with_limits` method enforces those explicit bounds even
    on a trusted workbook.
 -  In Node.js, partial limit objects passed to formula, save, encrypted save,
    stream writer, traversal, raw buffer, and VBA methods now fill omitted
    fields from the workbook's own defaults rather than fixed untrusted
    defaults.
 -  Without an explicit `maxOutputBytes`, `toCSV` defaults to 64 MiB on
    untrusted workbooks and unlimited on trusted workbooks (`toHTML` defaults
    to 512 MiB on untrusted workbooks and unlimited on trusted workbooks). Even
    when set explicitly on an untrusted workbook, `toCSV`'s `maxOutputBytes`
    stays capped at 64 MiB.
 -  Node.js `setSheetDataBuffer` and the new Rust method
    `Workbook::set_sheet_data_buffer(sheet, buf, start_cell)` decode buffers
    under the workbook's traversal and formula limits, allowing larger buffers
    on trusted workbooks.
 -  Rust adds `serialize_csv_with_limit(rows, policy, limit)` (`u64::MAX` for
    unlimited output); `serialize_csv` and `serialize_csv_with_policy` keep the
    64 MiB limit.

**Impact:** Rust code passing `SaveLimits::default()` on trusted workbooks, or
Node.js code passing partial limit objects while expecting fixed 1.0 defaults
for omitted fields.

**Action:** Start Rust overrides from `..wb.default_*_limits()`. Specify every
field explicitly in Node.js when you need fixed bounds regardless of trust
level.

### Limit error messages

Errors triggered by an untrusted default that `trusted` would lift now end with
this suffix:

~~~~ text
; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
~~~~

 -  Explicitly setting a limit to the untrusted default value also produces
    this suffix. Rust exposes this via `ResourceLimitError::suggests_trust()`.
 -  The skipped-event XML budget error
    (`deserializer buffered 4194304 events, limit exceeded`) carries the same
    suffix.
 -  The CLI prints
    `hint: if the file comes from a trusted source, rerun with --trusted` on
    the next line when a limit liftable by `--trusted` stops a command.
 -  When a worksheet exceeds the per-part XML save limit, the error's
    `observed` value reports the byte count written when writing stopped rather
    than the total worksheet size, because worksheets stream straight into the
    archive.

**Impact:** Code comparing full error-message strings.

**Action:** Check `Error::ResourceLimitExceeded` in Rust or
`isResourceLimitError(error)` in Node.js instead of matching exact message
strings.

### CLI `--trusted`

Every CLI subcommand accepts `--trusted`, before or after the subcommand name,
to open the input file as trusted. When a limit liftable by `--trusted` stops
execution, the CLI prints the error followed by
`hint: if the file comes from a trusted source, rerun with --trusted`. See
[CLI](./cli.md#trusted-input).

### Large encrypted workbooks

Trusted workbooks can save and open password-encrypted packages larger than 4
GiB by streaming packages above 256 MiB through temporary files instead of
holding multiple copies in memory. Saving requires roughly twice the package
size in temporary disk space, and opening requires roughly once the package
size. Untrusted workbooks keep 1.0 behavior and limits. See
[Large encrypted workbooks](./trust-levels.md#large-encrypted-workbooks).


Opening and reading files
-------------------------

### Boolean values in XML

Boolean attributes accept the same spellings as in 1.0: `true`, `1`, `True`,
`TRUE`, `t`, `Yes`, `YES`, `yes`, `y` and `false`, `0`, `False`, `FALSE`, `f`,
`No`, `NO`, `no`, `n`. Leading and trailing XML whitespace is now ignored, and
empty optional boolean attributes read as unset. Any other value still fails to
open.

**Impact:** None for existing valid files; files with padded boolean attributes
now open.

**Action:** No action needed.

### Whitespace and line ends in text

Shared strings (including those without `xml:space="preserve"`), inline
strings, comments, and formula text preserve padding around non-whitespace text
within XML normalization rules. Whitespace-only text is not preserved on every
read path, and ordinary worksheet reads still trim `<v>`. In 1.0.1, the row
stream reader already preserved padding in inline strings and formulas, and the
shared-string reader preserved it during raw scans. Standard XML rules apply on
read: CRLF line endings become LF, and raw tabs or newlines inside attribute
values become spaces.

**Impact:** Files with leading or trailing whitespace, and code that relied on
SheetKit trimming text or returning CRLF.

**Action:** Trim strings explicitly where needed, and update tests expecting
CRLF to expect LF.

### Invalid cell values

Readers now reject out-of-range shared-string indexes and non-finite numbers in
ordinary cells across every read path (`getRows` / `get_rows`, `getCols` /
`get_cols`, `toJSON`, `toCSV`, `toHTML`, `getRowsBuffer` and other raw buffers,
`getCellValue` / `get_cell_value`, and the row stream reader). In 1.0.1,
`getCellValue` and the row stream reader already rejected out-of-range
shared-string indexes while bulk readers returned empty strings, and all
readers could return non-finite numbers. Malformed cached formula results can
still be omitted without failing the read.

**Impact:** Code reading malformed files through bulk read APIs.

**Action:** Handle read errors explicitly and fix the source file.

### Corrected cell values

Several cell patterns now read the way Excel displays them:

 -  Inline rich-text strings read as concatenated text across all readers (in
    1.0.1, `getCellValue` / `get_cell_value`, `get_rows`, and `get_cols`
    returned an empty string).
 -  Boolean cells containing `true` read as `true` across all readers (in
    1.0.1, `getCellValue` / `get_cell_value`, `get_rows`, `get_cols`, and the
    row stream reader returned `false`).
 -  Error-typed cells whose value is not a recognized Excel error code read as
    strings across all readers (in 1.0.1, `getCellValue` / `get_cell_value`,
    the row stream reader, and raw buffers returned an error value).
 -  Empty `<v></v>` elements in ordinary numeric, date, or shared-string cells
    read as empty (in 1.0.1, `getCellValue` / `get_cell_value` and the row
    stream reader errored on empty numeric cells). Empty boolean values still
    read as `false`, and empty text values can read as empty strings.
 -  The row stream reader rejects the same malformed structures as other
    readers, ending the stream on error.

**Impact:** Files containing these cell patterns and tests asserting 1.0 read
values.

**Action:** Update test expectations. See
[How stored values are read](../api-reference/cell.md#how-stored-values-are-read).

### `_xHHHH_` escapes

Cell strings and legacy note (comment) text decode `_xHHHH_` escapes the way
Excel displays them, so `lit_x0041_` reads as `litA`. Threaded-comment text
does not use `ST_Xstring` decoding.

**Impact:** Text saved by SheetKit 1.0 containing literal `_x..._` patterns
without escaping now reads differently in 1.1.

**Action:** Inspect files containing literal `_x..._` patterns and re-save them
with 1.1 if the literal text must round-trip unchanged. SheetKit 1.1 escapes
literal sequences as `_x005F_x0041_` on save (see [Saved text](#saved-text)).

### XML structure limits

Files exceeding these fixed limits fail to open:

 -  more than 128 namespace declarations in scope on a single element;
 -  element nesting deeper than 65,535 levels;
 -  table part nesting deeper than 128 levels.

Ordinary workbooks stay well below these bounds.

### ZIP structure checks

Opening enforces stricter ZIP archive validation:

 -  The end-of-central-directory (EOCD) record must start within the last
    65,557 bytes of the file (the maximum ZIP comment window). Files with
    larger trailing payloads fail with `Could not find EOCD`.
 -  Overlapping or byte-sharing entries are rejected.
 -  A central directory larger than 1 KiB per allowed entry fails (4 MiB at the
    untrusted default of 4,096 entries). Trusted opens lift the default entry
    limit and central-directory cap, while explicit finite entry limits
    (`maxZipEntries` in Node.js, or `max_zip_entries` or non-default
    `limits.archive_entries` in Rust) keep the proportional central-directory
    cap active.
 -  Entries with more than one ZIP64 extra field fail.
 -  Entries inflating past their declared uncompressed size fail with a ZIP
    error (in 1.0.1, exceeding the byte or compression-ratio budget first
    reported a resource-limit error).
 -  Concatenated archives no longer fall back to an earlier archive in the file.

**Impact:** Corrupt files, files with appended trailing data, and error
handlers matching resource-limit errors for oversized ZIP entries.

**Action:** Raise `maxZipEntries` / `max_zip_entries` (or
`limits.archive_entries` in Rust) if legitimate archives have large central
directories, and match ZIP errors instead of resource-limit errors for
inflated-size mismatches. See
[Known Limitations](./known-limitations.md#zip-structure-is-checked-before-any-part-is-read).

### Part names and relationships

 -  ZIP entry names containing `:`, `\`, control characters, a leading `/`, or
    `.` / `..` path segments fail to open.
 -  Relationships pointing workbook, styles, shared strings, or theme targets
    to a different existing part fail to open.
 -  Fixed parts stored under non-canonical letter casing are now located and
    read: `xl/sharedStrings.xml`, `xl/styles.xml`, `xl/theme/theme1.xml`,
    `xl/workbook.xml`, `docProps/core.xml`, `[Content_Types].xml`,
    `_rels/.rels`, `xl/_rels/workbook.xml.rels`, `docProps/app.xml`, and
    `docProps/custom.xml` (for example, `xl/SharedStrings.xml`). In 1.0,
    case-variant shared-strings parts were ignored, losing their strings.
    Saving writes canonical paths and updates references.
 -  Two entries whose names differ only by letter case still fail to open.

**Impact:** Files produced by tools that write nonstandard ZIP paths or letter
casing.

**Action:** Case-variant fixed parts open automatically. Re-save files with
invalid path characters or mismatched relationships using a standard-compliant
tool.

### Parts shared by several sheets

A comments, VML drawing, or threaded-comments part referenced by multiple
sheets or multiple relationship types now fails to open with
`shared by multiple owners`.

**Impact:** Nonstandard files from third-party tools; Excel always writes one
part per sheet.

**Action:** Regenerate affected files so each sheet owns its own part.

### Auxiliary parts that are not valid UTF-8 XML

Comments, threaded comments, the person list, and tables decode as strict UTF-8
XML. Invalid parts cause their getters and editors to throw, while
document-property, person-list, pivot, picture, and chart getters return empty
results. Saving preserves unreadable parts byte for byte instead of dropping
them after lazy hydration as 1.0.1 did.

**Impact:** Files containing non-UTF-8 (such as UTF-16) or malformed auxiliary
XML parts.

**Action:** Convert non-UTF-8 parts to UTF-8 before opening. See
[Known Limitations](./known-limitations.md#auxiliary-parts-must-be-utf-8-and-well-formed)
for affected methods.

### Encrypted files and VBA projects

 -  Duplicate names (case-insensitive) inside a compound-file storage fail to
    open.
 -  Repeated FAT sectors fail to open.
 -  VBA `dir` streams nested deeper than storage level 3 are not found.
 -  Agile encryption requires exact Office hash-algorithm names.

**Impact:** Damaged files and nonstandard encrypted or macro-enabled workbooks.

**Action:** Re-save affected files in Excel or another Office-compatible
application.

### Theme colors

A theme color value that is not six hex digits reads as `null` / `None` from
`getThemeColor` / `get_theme_color` instead of returning raw text as 1.0 did.

### Form controls

Form controls inside XML comments or CDATA sections are no longer reported.

### Worksheets read through the general path

Worksheets matching Excel and SheetKit's standard layout (XML 1.0, schema
element order) now use a direct reader. Two worksheet forms fall back to
`quick-xml`'s general serde reader: XML 1.1 documents, and worksheets placing
`conditionalFormatting` before `sheetData`. Both paths return identical values
and parse errors, though the general path is slower, may report a different
fault first when a sheet has multiple errors, and can report a different
`observed` count on parsed-element limit errors. When spooling `sheetData`, the
general reader requires a writable temporary directory (set `TMPDIR` on Unix if
needed; in 1.0.1 only row-limited reads spooled).

See [Architecture](../architecture.md#how-worksheets-are-read).

**Impact:** Nonstandard worksheets written by external tools, and tests
asserting exact error text on multi-fault malformed sheets.

**Action:** No code changes needed unless `TMPDIR` is unwritable; match error
types instead of exact error messages.


Writing and saving
------------------

### Hyperlink references

`setCellHyperlink` / `set_cell_hyperlink` accepts any A1 spelling (`b2`,
`$B$2`, `$b2:c$3`) and stores the canonical form (`B2`, `B2:C3`).
`getCellHyperlink` and `deleteCellHyperlink` accept any spelling. In 1.0,
setting `b2` after `B2` created a second link; in 1.1 it replaces the existing
link:

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.setCellHyperlink('Sheet1', 'B2', { linkType: 'external', target: 'https://example.com' });
wb.setCellHyperlink('Sheet1', '$b$2', { linkType: 'external', target: 'https://example.org' });
wb.getCellHyperlink('Sheet1', 'B2')?.target; // 'https://example.org' (one link)
~~~~

These inputs are now rejected:

 -  empty targets;
 -  control characters (including TAB) in external or email targets;
 -  email targets not starting with `mailto:`;
 -  targets or display text longer than 2,084 UTF-16 code units, or tooltips
    longer than 255;
 -  ranges whose start cell is below or to the right of their end cell;
 -  non-cell/range references such as `Sheet1!A1`.

**Impact:** Code that manually normalized hyperlink references or passed
unvalidated targets and tooltips.

**Action:** Remove manual normalization code and handle validation errors on
untrusted input.

### Conditional format ranges

`setConditionalFormat` / `set_conditional_format` now validates `sqref`,
whereas 1.0 accepted any string. Each space-separated token must be a cell,
cell range, whole-column range, or whole-row range. Whole columns and whole
rows are stored in Excel's explicit bounds form, while cells and cell ranges
stay as given:

| Input                       | Stored form   |
| --------------------------- | ------------- |
| `A:A`                       | `A1:A1048576` |
| `A:C`, `$A:$C`              | `A1:C1048576` |
| `1:1`                       | `A1:XFD1`     |
| `2:5`                       | `A2:XFD5`     |
| `B5`, `A1:B10`, `A1:B10 D1` | unchanged     |

`getConditionalFormats` returns the stored form, and `deleteConditionalFormat`
accepts either form:

~~~~ typescript
wb.setConditionalFormat('Sheet1', 'A:A', rules);
wb.getConditionalFormats('Sheet1')[0].sqref; // 'A1:A1048576' (1.0: 'A:A')
wb.deleteConditionalFormat('Sheet1', 'A:A'); // deletes the rule
~~~~

Invalid strings such as `Sheet1!A1`, `A`, `1`, `A:1`, `0:0`, `1048577:1048577`,
`XFE:XFE`, `A1;B2`, `=A1`, and `""` fail with an invalid-reference error.

**Impact:** Code passing sheet-qualified or invalid `sqref` strings, or
comparing `getConditionalFormats` output directly against whole-column/row
input strings.

**Action:** Fix invalid range strings and compare read-back ranges against the
stored form.

### Values rejected on write

These values now fail on write instead of being written:

 -  `NaN` and infinite numbers in workbook cells (`StreamWriter` already
    rejected them in 1.0.1);
 -  error values that are not recognized Excel error codes (such as `#FOO`);
 -  rich text whose runs exceed 32,767 UTF-8 bytes combined;
 -  font sizes of `0` or less;
 -  negative page margins;
 -  shape line widths above 1,584 pt;
 -  in Rust, `set_sheet_data` with `start_row = 0` whenever the outer array
    contains at least one row (in 1.0.1, two or more empty rows could bypass
    the check; an empty outer array still skips origin validation);
 -  in Rust, `sheetkit_core::sheet::set_default_col_width` with `NaN` or
    negative widths including `-INFINITY` (returns
    `Error::ColumnWidthExceeded`, matching `set_col_width`'s `0.0..=255.0`
    range; no Node.js wrapper exists).

**Impact:** Code passing unvalidated values to write APIs.

**Action:** Validate inputs before writing or handle write errors explicitly.

### Defined names

`setDefinedName` / `set_defined_name` rejects empty or whitespace-only values,
names matching a table name, and partial R1C1 references such as `RC`, `R1C`,
or `RC2` (1.0.1 already rejected full `R1C1` references and `R` / `C`). See
[Defined Names](../api-reference/advanced.md#defined-names).

### Stream writer styles

In 1.0, stream-written style IDs were written unchecked. In 1.1,
`applyStreamWriter` / `apply_stream_writer` still accepts yet-to-be-registered
style IDs, and every save method (`save`, `saveWithPassword`, `writeBuffer`,
plus sync and Rust variants) validates them before writing any bytes. If any
streamed cell, row, or column uses a missing style ID, the save fails with
`style not found: <max_missing_id>` and leaves any existing target file
unchanged.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
const writer = wb.newStreamWriter('Report');
writer.writeRowWithStyle(1, ['Total'], 1); // style 1 not registered yet
wb.applyStreamWriter(writer);              // succeeds

wb.addStyle({ font: { bold: true } });     // registers style 1
await wb.save('report.xlsx');              // would fail with 'style not found: 1' if omitted
~~~~

Style indexes already inside loaded files are preserved unchanged, as in 1.0.

**Impact:** Code that passed unregistered style IDs to `StreamWriter` and
relied on 1.0 saving them unchecked.

**Action:** Register every streamed style ID with `addStyle` / `add_style`
before calling save.

### Date cells and cached formula dates

Only two write paths create new `t="d"` cells: `StreamWriter`
(`CellValue::Date` and cached formula date results) and workbook write APIs
storing a cached formula date result. Plain dates written with `set_cell_value`
/ `setCellValue` continue to write numeric cells with a date style, as in 1.0.1.

In 1.1, newly written dates use `t="d"` only when the serial formats as
`YYYY-MM-DDTHH:MM:SS` (rounded to the nearest second): finite serials with
`floor(serial)` in `1..=2958465` (years `1900` through `9999`) whose rounded
time is below `24:00:00`. Other finite date serials write as plain numeric
cells without a `t` attribute, keeping any style (`s`) and formula (`<f>`).
Unchanged `t="d"` cells in opened workbooks retain `t="d"` on save (`<v>` keeps
its original XML on raw copy, or the parsed value on rewrite). Non-finite date
serials fail before writing with `Error::StreamNonFiniteValue` (or `TypeError`
in `fromJSON` under `formulas: 'allow'`; `formulas: 'text'` stores formula text
without validating cached results, and `formulas: 'reject'` rejects the formula
object).

Without a date number format, or when opened with
`DateInterpretation::CellType` / `dateInterpretation: 'cellType'`, fallback
numeric dates read back as numbers (`CellValue::Number` in Rust, `number` in
Node.js), and cached formula results read back as
`{ valueType: 'number', numberValue }`. `SheetData` returns the formula
expression as the cell value and `getRowsRaw` stores it in `cellStringValues`.
With a date number format under the default `NumFmt` mode, both ordinary cells
and exposed cached results promote back to dates.

The table below compares unstyled streamed and cached formula dates between
1.0.1 and 1.1.

| Input (unstyled cell)                                    | 1.0.1 bytes and read-back                                                                | 1.1 bytes and read-back                                                         |
| -------------------------------------------------------- | ---------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------- |
| `StreamWriter` `Date(2958465.5)`                         | `<c r="A1" t="d"><v>9999-12-31T12:00:00</v></c>` -> `Date(2958465.5)`                    | unchanged                                                                       |
| `StreamWriter` `Date(2958466)`                           | `t="d"` with `<v>+10000-01-01T00:00:00</v>` -> `Date`                                    | `<c r="A1"><v>2958466</v></c>` -> `Number(2958466)`                             |
| `StreamWriter` `Date(0.5)`, `Date(-1)`, `Date(95051806)` | `t="d"` with numeric `<v>` -> `Date`                                                     | no `t`, same `<v>` -> `Number`                                                  |
| `StreamWriter` `Date(45458.9999999)` (rounds to `24:00`) | `t="d"` with `<v>45458.9999999</v>` -> `Date`                                            | `<c r="A1"><v>45458.9999999</v></c>` -> `Number(45458.9999999)`                 |
| Formula `1` with cached `Date(2958466)`                  | `<c r="A1" t="d"><f>1</f><v>+10000-01-01T00:00:00</v></c>` -> `Formula { result: Date }` | `<c r="A1"><f>1</f><v>2958466</v></c>` -> `Formula { result: Number(2958466) }` |

**Impact:** Unstyled streamed dates or cached formula dates with
`floor(serial)` outside `1..=2958465` or times rounding to `24:00:00`, which
now read back as numbers unless date-style promotion applies.

**Action:** Apply a date style if you rely on `DateInterpretation::NumFmt`
promotion, or handle numeric read-back. Only `set_cell_value` / `setCellValue`
automatically applies a date style to plain date values (and not to cached
formula dates); `set_cell_values` / `setCellValues`, `set_row_values` /
`setRowValues`, `set_sheet_data` / `setSheetData`, `set_sheet_data_buffer` /
`setSheetDataBuffer`, `fromJSON`, and `StreamWriter` do not.

### Saved text

Text serialization follows XML 1.0 and `ST_Xstring` rules:

 -  XML-invalid characters are written as `_x0001_`-style escapes in cell
    strings and legacy note (comment) text, and stripped from other XML fields
    (including threaded-comment text).
 -  Literal `_x0041_`-style text in `ST_Xstring` fields is saved as
    `_x005F_x0041_` so it round-trips unchanged.
 -  Carriage returns in character data write as `&#13;`, and tabs, line feeds,
    and carriage returns in attributes write as numeric character references
    (XML comments, CDATA, and processing instructions pass through after
    stripping XML-invalid characters).
 -  Shared strings containing only carriage returns (such as `"\r"`) retain
    `xml:space="preserve"` and round-trip instead of reading back empty as in
    1.0.
 -  `StreamWriter` escapes control characters instead of dropping them.

Escaped text in cell strings and legacy notes round-trips; characters stripped
from other fields are not restored. See
[Text and Error Value Rules](../api-reference/cell.md#text-and-error-value-rules).

### Saving through symbolic links

When the save destination is a symbolic link, its final target must share the
same workbook file extension as the path you pass. Directories and non-regular
files are rejected. Pass `followSymlinks: false` in Node.js or
`SaveSymlinkPolicy::Refuse` in Rust to forbid symbolic links altogether. See
[Symbolic links and the destination directory](../api-reference/workbook.md#symbolic-links-and-the-destination-directory).

**Impact:** Code saving through a symbolic link pointing to a file with a
different extension.

**Action:** Match the target file's extension or save directly to the real path.

### Other save changes

 -  Before raw-copying an unchanged worksheet from a lazily opened workbook,
    SheetKit re-verifies it if the source-file fingerprint changed; the save
    fails if re-verification fails or if a post-copy fingerprint check detects
    modification.
 -  Duplicate content-type entries are merged.
 -  Images whose MIME type differs from their extension's default receive a
    content-type override.
 -  `deleteChart` preserves a chart part still referenced by another drawing.
 -  Comment and VML parts with invalid names are renamed on save.
 -  Trusted saves requiring ZIP64 (for example, entries exceeding 4 GiB) write
    minimum extraction version 4.5 on every entry whose central record requires
    ZIP64, including offset-only entries.

### Pivot tables

Pivot tables written by SheetKit open in Excel without repair. Pivot
definitions include `dataCaption="Values"`, shared items declare value types
matching Excel, and every pivot cache record stores an `<x>` index into the
field's shared items rather than an inline number.

Tools that read pivot cache records directly must resolve `<x>` indexes.

### Style table size

On untrusted workbooks, `addStyle` / `add_style` and `setConditionalFormat` /
`set_conditional_format` fail with `cell styles exceeded` without mutating the
workbook when any scanned style table exceeds 130,860 entries (twice SheetKit's
65,430-style cap). See [Styles](../api-reference/style.md).

### ZIP timestamps

Newly written ZIP entries use the fixed modification time `1980-01-01 00:00`,
even when another dependency enables the `zip` crate's `time` feature.
Untouched worksheets raw-copied from lazily opened workbooks retain their
compressed payload and valid source modification time while rebuilding their
ZIP headers.

### Saved archive bytes

Worksheet rows and cells now stream directly into the archive, matching the
serde writer's XML for the same worksheet model. Other parts still differ from
1.0.1 because 1.1 updates text serialization, chart and drawing roots, pivot
cache records, and content-type entries.

Compressed bytes can also differ depending on the `flate2` deflate backend
active in your dependency graph (default Rust backend or `zlib-rs`, which
depends on write chunking). Both produce valid deflate streams that decompress
to the same XML. Trusted saves add ZIP64 headers only to entries and archives
exceeding the 4 GiB ZIP32 range; smaller files remain ZIP32.

**Impact:** Tests comparing or hashing raw `.xlsx` archive bytes.

**Action:** Compare decompressed XML parts or reopened workbook values instead
of raw ZIP bytes.


Charts
------

### Row and column edits in workbooks with charts

In 1.0, inserting or deleting rows or columns in any workbook containing a
chart read from a file (including SheetKit's own output) failed with
`XML deserialization error: ... missing field 'c:chart'`.

In 1.1, `insertRows`, `removeRow`, `duplicateRow`, `insertCols`, and
`removeCol` (and their Rust equivalents) update series references in loaded
charts the same way as charts added with `addChart`: series names, categories,
values, X values, Y values, and bubble sizes for the chart types in
[Charts](../api-reference/chart.md). Only the reference text updates; the rest
of the chart XML is preserved byte for byte. Charts referencing other sheets
stay untouched, and an unreadable chart part aborts the edit without modifying
the workbook.

Chart title references, multi-level category references, data label ranges,
error bar ranges, and Excel 2013 extension references remain unshifted, and
deleting a series's entire category column writes `#REF!` into its category
reference. See [Known Limitations](./known-limitations.md#structural-edits).

### Chart and drawing roots in saved files

1.0 wrote chart parts with an unprefixed `chartSpace` root and drawing parts
with an unprefixed `wsDr` root in no namespace, which Excel rejects. Newly
serialized 1.1 chart and drawing parts use `c:chartSpace` and `xdr:wsDr` in
their proper namespaces, allowing Excel to open column, line, pie, scatter, and
combo charts without repair and preserving series formulas even after row and
column edits. Retained raw XML parts keep their original roots, including
legacy unprefixed chart roots after series-reference edits.

SheetKit reads both forms, so 1.0 files still open. External tools inspecting
saved XML should match both prefixed and unprefixed roots by local name rather
than namespace.


Formulas
--------

### Whole-column and whole-row references

The formula engine parses and calculates whole-column and whole-row references
such as `A:A`, `$A:$C`, `Sheet1!A:B`, `'My Sheet'!$B:$B`, `1:1`, `$2:3`, and
`Sheet1!1:3`. In 1.0, `evaluate_formula` returned a parse error and
`calculate_all` stored `#VALUE!`. Out-of-bounds forms (`XFE:XFE`, `0:0`) and
mixed forms (`A:B1`, `1:2A`) remain parse errors.

~~~~ typescript
wb.setCellFormula('Sheet1', 'D1', 'SUM(A:A)');
wb.calculateAll(); // 1.0: #VALUE!, 1.1: sum of column A
~~~~

Range evaluation visits only occupied cells regardless of trust level, while
formula limits still charge ranges by total area (including blank cells):

 -  **Untrusted:** At 32 bytes per cell on 64-bit builds, one whole column
    (1,048,576 cells) charges 1,048,576 toward `operation_range_cells` and 32
    MiB toward `per_formula_read_bytes`. Default limits allow roughly 8 whole
    columns per formula and 256 per calculation before throwing a
    resource-limit error with the [trust hint](#limit-error-messages).
    Whole-sheet ranges (`A1:XFD1048576`) are rejected up front.
 -  **Trusted:** Area and read-byte limits are lifted, so whole-column and
    whole-sheet references calculate without hitting resource limits.

Since 1.3, a range of more than 65,536 cells counts with its used cells only;
see [Limits of large ranges](./migration-v1-3.md#limits-of-large-ranges).

In Rust, custom `sheetkit_core::formula::CellDataProvider` implementations
should implement `occupied_cells` to avoid scanning blank cells in large
ranges; the default returns `OccupiedCells::Unsupported` and falls back to
reading every coordinate. See [Formula Evaluation](../api-reference/formula.md).

**Impact:** Calculations on sheets with whole-column or whole-row references
change from `#VALUE!` to calculated values, and untrusted workbooks with many
whole-column references can hit resource limits.

**Action:** Open trusted workbooks with `trust: 'trusted'` / `Trust::Trusted`,
or raise `FormulaLimits` for untrusted files if needed.

### Blank cells in formulas

Blank-cell handling across criteria, lookups, comparisons, and single-value
range positions now matches Excel. The table below compares prior SheetKit
behavior against 1.1 and Excel.

| Formula                                              | Cells                                | Before           | 1.1 and Excel        |
| ---------------------------------------------------- | ------------------------------------ | ---------------- | -------------------- |
| `COUNTIF(r,"*")`, `COUNTIF(r,"<b")`                  | `r` is blank                         | 1, 1             | 0, 0                 |
| `COUNTIF(r,"<>5")`                                   | `r` is blank                         | 0                | 1                    |
| `COUNTIF(r,"")`, `COUNTIF(r,"=")`, `COUNTIF(r,"<>")` | `r` holds a formula returning `""`   | 0, 1, 0          | 1, 0, 1              |
| `COUNTIF(r,"<=")`                                    | `r` is blank                         | 1                | 0                    |
| `COUNTIF(r,">0")`                                    | `r` is `TRUE`                        | 1                | 0                    |
| `COUNTIF(A1:A30,ZZ1)`                                | `ZZ1` blank, one `0` in range        | 16               | 1                    |
| `COUNTBLANK(A3)`                                     | `A3` holds a formula returning `""`  | 0                | 1                    |
| `VLOOKUP(5,AH1:AI12,2)`                              | `AH`: 1, 2, blank, 4, 5, then blanks | `"a12"`          | `"a5"`               |
| `MATCH(0,AH1:AH12,0)`                                | no `0`, some blanks                  | 3                | `#N/A`               |
| `MATCH(ZZ1,AP1:AP5,0)`                               | `ZZ1` blank, `AP3` = 0               | 1                | 3                    |
| `=BE1:BE5*2` in row 3, in row 7                      | `BE3` = 3                            | 2, 2             | 6, `#VALUE!`         |
| `=Sheet2!HA1:HC5+0` in `HB2`                         | `Sheet2!HB2` = 22                    | 11               | 22                   |
| `=N(BE1:BE5)`, `=EDATE(BF1:BF5,1)` in row 3          |                                      | 1, 45031         | 1, `#VALUE!`         |
| `=CONCAT(BE1:BE5)`                                   | 1, blank, 3, `"x"`, 5                | `"1"`            | `"13x5"`             |
| `=ZZ1`, `=INDEX(AP1:AP5,1)`                          | blank                                | empty            | 0                    |
| `=CA1&"x"`                                           | `CA1` holds `=ZZ1`                   | `"x"`            | `"0x"`               |
| `=ZZ1=""`, `=ZZ1=FALSE`                              | `ZZ1` blank                          | `FALSE`, `FALSE` | `TRUE`, `TRUE`       |
| `AND(ZZ1:ZZ5)`, `OR(ZZ1)`                            | blanks                               | `TRUE`, `FALSE`  | `#VALUE!`, `#VALUE!` |
| `IMSUM(AR1:AR3)`                                     | `"1+i"`, blank, `"2"`                | `#NUM!`          | `"3+i"`              |

Underlying rules:

 -  **Criteria** (`COUNTIF`, `SUMIF`, `AVERAGEIF`, and `*IFS`): `""` matches
    blank cells and empty text, `"="` matches only blank cells, and `"<>"`
    matches every non-blank cell. Operators `<`, `>`, `<=`, and `>=` with no
    operand match nothing. With an operand, blank cells match only `<>`. A
    criterion referencing a blank cell evaluates as `0` (or `""` for a cell
    containing `""`). Booleans match numeric criteria only via `<>`.
 -  **Lookups**: a blank lookup value evaluates as `0`. Blank cells never
    match, and approximate lookups (`VLOOKUP`, `HLOOKUP`, `MATCH` with `1` or
    `-1`, `LOOKUP`) skip over them.
 -  **Formula cells**: formulas evaluating to blank store `0`, including when
    read by other formulas. Comparisons treat blanks as `0`, `""`, or `FALSE`
    depending on the other operand.
 -  **Ranges in single-value positions**: `calculate_all` applies implicit
    intersection using the formula cell's row or column (both for rectangles)
    and returns `#VALUE!` when there is no intersection. `N` and `T` take the
    first cell, Analysis ToolPak functions (`EDATE`, `DEC2BIN`, `IMREAL`, etc.)
    return `#VALUE!` for multi-cell ranges, and `CONCAT` reads every cell.
    `evaluate_formula`, having no host cell, continues to read the first cell
    of the range.
 -  **Other functions**: `COUNTBLANK` counts empty text. `AND`, `OR`, and `XOR`
    with no values return `#VALUE!`. `IMSUM` and `IMPRODUCT` treat blank cells
    as `0`.

**Impact:** Calculation results and test expectations for formulas referencing
blank cells.

**Action:** Recalculate cached results stored with 1.0 and update test
expectations. Remaining differences from Excel are listed in
[Excel Compatibility](./excel-compatibility.md#differences-found-with-excel-16-118).

### `DATE` before serial 0                               {#date-before-serial-0}

`DATE` now returns `#NUM!` when the resulting date is before `1899-12-31`
(serial `0`), whereas 1.0.1 returned negative serial numbers.

| Formula                              | 1.0.1            | 1.1       |
| ------------------------------------ | ---------------- | --------- |
| `DATE(1900,1,-5)`                    | date serial `-5` | `#NUM!`   |
| `DATE(1900,0,30)`, `DATE(1900,1,-1)` | date serial `-1` | `#NUM!`   |
| `DATE(1900,1,0)`                     | serial `0`       | unchanged |
| `DATE(1900,2,28)` / `DATE(1900,3,1)` | `59` / `61`      | unchanged |

**Impact:** Formulas or tests relying on negative serials from `DATE`.

**Action:** Update formulas and tests to handle `#NUM!`.


Node.js API
-----------

### `SheetData` rows

Rows decoded from sparse buffers preserve column positions: in sparse
`SheetData` rows, `getRow`, `toArray`, and `rows` place each value at
`column - minCol` (index `0` is `minCol`; add `minCol` to get the 1-based
column number), filling empty cells with `null`. In 1.0, sparse rows packed
occupied values contiguously.

~~~~ typescript
import { SheetData, Workbook } from '@sheetkit/node';

// Row 1 has values in A1 and C1; the sheet's first column is A.
const wb = new Workbook();
wb.setCellValue('Sheet1', 'A1', 'a');
wb.setCellValue('Sheet1', 'C1', 'c');

const sheet = new SheetData(wb.getRowsBuffer('Sheet1'));
sheet.getRow(1);
// 1.0: ['a', 'c']
// 1.1: ['a', null, 'c']
~~~~

`toArray()` and `rows()` throw a resource-limit error if the positional grid
would exceed `maxPositionalCells` (by default, the greater of 10,000,000 slots
or four slots per occupied cell).

**Impact:** Code iterating `SheetData` rows as packed value arrays.

**Action:** Add `minCol` to the array index to compute 1-based column numbers
and skip `null` gaps, or use `occupiedRows()` on sparse sheets with distant
cells.

### CSV and HTML

`toCSV` and `toHTML` preserve column positions on sparse sheets. CSV emits a
field for every column starting from column A. Sparse HTML starts at the first
buffered column and may represent consecutive gaps with a single empty
`colspan` cell.

~~~~ typescript
// A1 = 'a', C1 = 'c'
wb.toCSV('Sheet1');
// 1.0: 'a,c'
// 1.1: 'a,,c'
~~~~

**Impact:** Tests comparing sparse CSV or HTML byte for byte, and workarounds
that manually padded missing columns.

**Action:** Update expected output and remove manual padding workarounds.

### `getRowsBufferV2` and string references

`getRowsBufferV2` emits version 2 buffers by default as in 1.0. Passing
`stringReferences: true` in Node.js `TraversalOptions` (or
`TraversalOptions::with_string_references(true)` to
`sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_options` in Rust)
deduplicates repeated shared strings into a 4-byte reference (`0x08` cell type)
and writes header version 3 when at least one reference appears. Buffers
without repeated strings stay at version 2.

~~~~ typescript
const bufV2 = wb.getRowsBufferV2('Sheet1');                              // header version 2
const bufV3 = wb.getRowsBufferV2('Sheet1', { stringReferences: true }); // header version 3 if strings repeat
~~~~

`SheetData`, built-in decoders, and `setSheetDataBuffer` read both versions;
`getRows`, `getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`, and `toHTML`
request string references internally without changing return values.

**Impact:** Custom binary decoders and SheetKit 1.0 decoders reading v2 buffers
when `stringReferences` is enabled.

**Action:** Keep the default (`false`) for 1.0 compatibility, or update custom
decoders to handle cell type `0x08` and header version 3. See
[Architecture](../architecture.md).

### `setSheetDataBuffer` and the decoders

 -  Empty-cell records in sparse v1 buffers no longer delete existing cells;
    empty-cell records are ignored in all formats.
 -  Zero-length buffers, boolean bytes other than `0` or `1`, and empty-row
    markers in dense v1 or v2 buffers now throw.
 -  Rust and TypeScript decoders accept identical buffer inputs: every
    string-table entry must be valid UTF-8, and an empty buffer consists solely
    of the 16-byte header.
 -  Buffers backed by a `SharedArrayBuffer` are copied before decoding so
    concurrent Worker writes cannot mutate the buffer mid-read; ordinary
    Buffers still decode zero-copy.

**Impact:** Code building raw buffers manually or using empty-cell records to
clear cells.

**Action:** Call `setCellValue` with `null` to clear a cell, and verify buffer
encoders follow the rules above.

### `SheetData` options

`new SheetData(buffer, { maxPositionalCells })` configures the positional-array
cell limit. It accepts a positive JavaScript safe integer or `Infinity`
(unlimited) and throws a `TypeError` for any other value. The default is the
greater of 10,000,000 slots or four slots per occupied cell; `Workbook` methods
`toJSON`, `toCSV`, and `toHTML` pass `Infinity` on trusted workbooks.

### Date values and input types

 -  **Native `DateValue` results always include `iso`.** Every native
    `DateValue` (`getCellValue`, `evaluateFormula`, and `formula.result.date`
    in `getRows`, `getRowsIterator`, `getCols`, and `SheetStreamReader`) now
    includes an own `iso: null` property when formatting fails (for example,
    `{ type: 'date', serial: 95051806, iso: null }` instead of omitting `iso`
    as in 1.0.1). Ordinary date cells in `getCols` and `SheetStreamReader`
    still omit `value` on conversion failure, and `getRows` / `getRowsIterator`
    still leave `value` unset.

 -  **`SheetData` and `toJSON` match native `iso` text.** `SheetData` and
    `toJSON` now produce the exact same `iso` strings (`YYYY-MM-DD` or
    `YYYY-MM-DDTHH:MM:SS`) as native reads, with an unpadded leading `+` for
    years `10000` through `262142`. Non-finite serials, serials below `1`,
    serials at `95051806` and above, and times rounding to `24:00:00` return
    `iso: null` (1.0.1 sliced `Date.prototype.toISOString()`, producing
    truncated strings after year `9999` or for some serials at or above
    `95051806`).

    | Serial                                | 1.0.1 `SheetData` `iso`                                                                               | 1.1 (same as native)     |
    | ------------------------------------- | ----------------------------------------------------------------------------------------------------- | ------------------------ |
    | `2958465` / `2958465.5`               | `9999-12-31` / `9999-12-31T12:00:00`                                                                  | unchanged                |
    | `2958466`                             | truncated text                                                                                        | `+10000-01-01`           |
    | `2958466.5`                           | truncated text                                                                                        | `+10000-01-01T12:00:00`  |
    | `95051805.9999942` (last convertible) | truncated text                                                                                        | `+262142-12-31T23:59:59` |
    | `95051806` and above                  | sliced JS `toISOString()` when rounded time < `24:00:00` and within JS `Date` range; otherwise `null` | `null`                   |


 -  **Date inputs without `iso`.** `@sheetkit/node` exports `DateValueInput`
    (`iso?: string | null`), `FormulaValueInput`, `FormulaResultValueInput`,
    and `CellValueInput`. `setCellValue`, `setCellValues`, `setRowValues`,
    `setSheetData`, `fromJSON`, and `JsStreamWriter` (`writeRow`, `writeRows`,
    `writeRowWithStyle`) accept these input types and ignore `iso` on write
    (`fromJSON` still requires an explicit `iso` to be `null`, `undefined`, or
    a string of at most 64 UTF-8 bytes). The output type `DateValue` keeps
    `iso: string | null`, and `JsStreamWriter` now accepts explicit `iso: null`
    directly.

~~~~ typescript
wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45000 });
~~~~

**Impact:** Code checking `'iso' in value`, `Object.hasOwn(value, 'iso')`, or
snapshot equality against native date objects without `iso: null`.

**Action:** Check `value.iso !== null` instead of `'iso' in value` and update
expected snapshots.

### Arguments and errors

 -  `Workbook` methods copy own string-keyed properties of option, limit, and
    cell-value objects into a native payload before calling Rust; inherited
    prototype properties and class getters are ignored. Note that `fromJSON`
    rejects own accessor getters on cell fields it reads without invoking them,
    while cell-write validation (`setCellValue`, `setCellValues`,
    `setRowValues`, `setSheetData`) reads `value.type` (and `cell`/`value` in
    `setCellValues`) through normal lookup before copying own properties, and
    `new SheetData(buffer, options)` reads `maxPositionalCells` through normal
    lookup.
 -  Cell-value objects whose `type` does not match their remaining fields throw.
 -  Buffer arguments (`openBuffer*`, `addImage`, `setSheetDataBuffer`) are read
    after all other arguments, so getters that detach or shrink a Buffer affect
    what the call observes.
 -  Passwords containing unpaired UTF-16 surrogates throw.
 -  Values repeated in error messages (such as sheet names, table names, or
    cell text) are truncated to 64 characters with control characters escaped;
    Rust and Node.js produce identical messages.
 -  An internal Rust panic throws a JavaScript error instead of aborting the
    process. Discard the workbook instance afterward; see
    [Known Limitations](./known-limitations.md#a-native-panic-becomes-a-javascript-error-and-the-instance-must-be-discarded).

**Impact:** Code passing class instances or inherited getters as option/value
objects, or comparing full error-message strings.

**Action:** Pass plain object literals for options and cell values, and match
errors by type or error code.


Rust API
--------

These structs add new public fields, so exhaustive struct literals written for
1.0.1 no longer compile:

 -  `OpenLimits::parsed_element_bytes`
 -  `FormulaLimits::per_formula_read_bytes`, `per_formula_output_bytes`, and
    `operation_read_bytes`
 -  `OpenOptions::require_authenticated_encryption` (behind the `encryption`
    feature)
 -  `OpenOptions::trust`
 -  `sheetkit_xml::pivot_cache::SharedItems`: `contains_mixed_types`,
    `contains_integer`, `min_value`, and `max_value`
 -  `sheetkit_xml::pivot_table::PivotTableDefinition`: `data_caption`

For `OpenLimits`, `FormulaLimits`, and `OpenOptions`, construct values from
defaults (`SharedItems` and `PivotTableDefinition` do not implement `Default`,
so supply the new `Option` fields explicitly, such as `None`):

~~~~ rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1 << 20,
    ..FormulaLimits::secure_default()
};
wb.calculate_all_with_limits(limits)?;
~~~~

If you depend on `sheetkit-zip` directly:

 -  Enable its `aes-crypto` feature to read AES-encrypted ZIP entries
    (`aes-crypto` is no longer a default feature).
 -  Extraction methods (`ZipArchive::extract`,
    `ZipArchive::extract_unwrapped_root_dir`, `ZipStreamReader::extract`), the
    `extract` feature, the `path` module, and `sheetkit_zip::unstable::stream`
    (`ZipStreamReader` and its visitor) are removed.
 -  `sheetkit_zip::read::Config` adds `max_central_directory_size: Option<u64>`
    and `enforce_header_consistency: bool`; supply them or use
    `..Config::default()`.

New public Rust items:

 -  `Trust` (`Untrusted`, `Trusted`), `OpenOptions::trust`, `Workbook::trust`,
    `Workbook::set_trust`, and `Workbook::default_*_limits` (see
    [Trust Levels](./trust-levels.md));
 -  `for_trust(Trust)` on `OpenLimits`, `CryptLimits`, `VbaLimits`,
    `SaveLimits`, `StreamLimits`, `TraversalLimits`, and `FormulaLimits`, plus
    `TraversalLimits::new_for(trust, max_rows, max_columns, max_cells, max_output_bytes)`;
 -  `ResourceLimitError::suggests_trust()`;
 -  `serialize_csv_with_limit(rows, policy, limit)`;
 -  `Workbook::set_sheet_data_buffer(sheet, buf, start_cell)`;
 -  `CellArea`, `OccupiedCells`, and `CellDataProvider::occupied_cells` in
    `sheetkit_core::formula` (has a default implementation so existing
    providers still compile; see
    [Formula Evaluation](../api-reference/formula.md)).

Dates use [`jiff`] instead of `chrono`: `date_to_serial`, `datetime_to_serial`,
`serial_to_date`, and `serial_to_datetime` in `sheetkit_core::cell`
(re-exported by `sheetkit` and `sheetkit::cell`) and `CellValue::From` impls
now use `jiff::civil::Date` and `jiff::civil::DateTime` (`jiff`'s `serde`
feature is enabled in `sheetkit-core`). Add `jiff = "1.0"` to your dependencies:

~~~~ rust
// 1.0
use chrono::NaiveDate;
if let Some(date) = NaiveDate::from_ymd_opt(2025, 1, 15) {
    wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;
}

// 1.1
let date = jiff::civil::date(2025, 1, 15);
wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;
~~~~

Outside the public Rust date API, system-clock formulas (`TODAY()` / `NOW()`),
and threaded-comment timestamps, existing date conversion, formatting, and text
parsing rules remain unchanged (subject to the other 1.1 rules on this page).
Differences introduced by `jiff`:

 -  **Public Rust date range (`-9999..=9999`).** `jiff::civil::Date` and
    `jiff::civil::DateTime` cover years `-9999` through `9999`, and
    `serial_to_date` / `serial_to_datetime` return `None` when
    `floor(serial) >= 2958466` (after `9999-12-31`; `2958465.5` still converts
    to `9999-12-31` / `9999-12-31T12:00:00`). All representable values return
    the same results as 1.0.1.
 -  **`TODAY()` and `NOW()` clock and time zone.** Both resolve the local time
    zone via `jiff::tz::TimeZone::system()`, caching successful lookups for up
    to five minutes and checking `TZ` (including on Windows) before the
    platform setting. Unresolvable `TZ` values or failed lookups yield
    `Etc/Unknown` (UTC) without caching. System clocks before 1970 or outside
    `jiff`'s range (`-009999-01-02T01:59:59Z` through
    `9999-12-30T22:00:00.999999999Z`) return `#NUM!` instead of panicking.
 -  **Threaded-comment timestamps.** System clocks before 1970 or outside
    `jiff`'s range no longer panic and instead clamp to the nearest bound
    (`-9999-01-02T01:59:59.00` or `9999-12-30T22:00:00.99`) with the same
    timestamp format.

[`jiff`]: https://docs.rs/jiff


CSV and CLI output
------------------

### CSV quoting

The default CSV policy (`spreadsheet-safe`) also quotes fields containing `;`
or TAB across Rust, Node.js, and the CLI so spreadsheets using `;` as a list
separator do not split them. In Node.js, custom delimiters other than `,` also
quote fields containing `,`. Use `CsvFormulaPolicy::RawExchange` /
`formulaPolicy: 'raw-exchange'` for 1.0 quoting (which also disables formula
neutralization, so use it only for trusted data).

### Large integers

Integers with magnitude at or above `2^53` format with `f64` display in Rust
CSV, CLI human-readable output, and SVG output instead of saturating to
`i64::MAX` / `i64::MIN` as in 1.0. CLI JSON already serialized finite numbers
as `f64`. Because cell numbers are stored as `f64`, precision beyond 53 bits is
not preserved.

### Terminal output

 -  `read -f csv` enforces a 64 MiB cap on raw CSV output even when piped or
    run with `--trusted`. When stdout is a terminal, it escapes terminal
    control characters, bidirectional controls, and selected invisible format
    characters (leaving ZWNJ and ZWJ literal) under a separate 64 MiB
    escaped-output cap. Piped or file output is unescaped, and
    `convert --trusted` lifts the CSV output cap.
 -  Human-readable and `-f json` outputs always escape bidirectional controls
    and selected invisible format characters (leaving ZWNJ and ZWJ literal;
    JSON uses `\uXXXX` escapes, so parsed values match). See
    [CLI](./cli.md#read).

**Impact:** Scripts comparing raw CLI stdout byte for byte.

**Action:** Write CSV to a file or pipe when you need unescaped bytes, and
compare parsed values for JSON.


New options and limits
----------------------

Node.js validates that numeric options and limits are finite, non-negative safe
integers. Rust checks configured ceilings and fails with a resource-limit error
when exceeded.

### Opening

| Rust                                                                        | Node.js                 | Untrusted default | Untrusted ceiling | Bounds                                                                                                                                                                        |
| --------------------------------------------------------------------------- | ----------------------- | ----------------- | ----------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `OpenLimits::parsed_element_bytes`, `OpenOptions::max_parsed_element_bytes` | `maxParsedElementBytes` | 1 GiB             | 4 GiB             | Fixed struct size of retained list elements parsed from XML (shared strings, styles, relationships), excluding heap-owned data, allocation overhead, and worksheet rows/cells |

During one open or lazy sheet load, `parsed_element_bytes` must be at least 1
byte (positive safe integer in Node.js). Exceeding it raises a resource-limit
error with category `xml` and dimension `retained_bytes` (on 64-bit builds,
8,388,608 plain shared strings account for roughly 604 MB of this budget).
Under trusted opens, omitting this limit or keeping the 1 GiB default lifts it;
setting another value keeps it active even above 4 GiB. Since 1.3, XML that is
kept without a model counts as well; see
[Migrating to 1.3](./migration-v1-3.md#opening-and-saving).

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('large.xlsx', { maxParsedElementBytes: 2 * 1024 ** 3 });
~~~~

~~~~ rust
use sheetkit::{OpenOptions, Workbook};

let opts = OpenOptions::new().max_parsed_element_bytes(2 * 1024 * 1024 * 1024);
let wb = Workbook::open_with_options("large.xlsx", &opts)?;
~~~~

Other open defaults remain unchanged from 1.0: 128 MiB input, 4,096 ZIP
entries, 256 MiB per entry and XML part, 512 MiB total, and a 100:1 compression
ratio; Node.js can now set each via
[New Node.js open options](#new-node-js-open-options). Fixed unconfigurable
limits are 4,194,304 buffered skipped XML events (lifted for trusted
workbooks), the 65,557-byte EOCD search window, and
[XML structure limits](#xml-structure-limits).

### Formula evaluation limits

`FormulaLimits` applies to `calculateAll`, `evaluateFormula`, `setCellFormula`,
and `fillFormula` in Node.js (using camelCase field names, such as
`perFormulaReadBytes`), and to `calculate_all_with_limits`,
`evaluate_formula_with_limits`, `set_cell_formula_with_limits`, and
`fill_formula_with_limits` in Rust. `per_formula_*` fields apply per formula,
while `operation_*` fields accumulate across one operation.

Default untrusted limits accommodate large workbooks: roughly 1,000,000
formulas of around 16 nodes each, 10,000 `SUMIF` formulas over 10,000-row
ranges, `VLOOKUP`, `COUNTIF`, and `INDEX`/`MATCH` over thousands of rows, and
`fillFormula` of a 30-byte formula down 200,000 rows.

| Field (`snake_case` / `camelCase`) | 1.1 untrusted default | 1.0 default | Untrusted ceiling | Bounds                                                                      |
| ---------------------------------- | --------------------- | ----------- | ----------------- | --------------------------------------------------------------------------- |
| `per_formula_input_bytes`          | 32,768                | same        | 65,536            | Text length of one formula                                                  |
| `per_formula_nesting_depth`        | 64                    | same        | 128               | Nesting in one formula (Excel limit: 64)                                    |
| `per_formula_binary_chain_depth`   | 512                   | same        | 4,096             | Chained binary operators in one formula                                     |
| `per_formula_tokens`               | 16,384                | same        | 65,536            | Tokens in one formula                                                       |
| `per_formula_ast_nodes`            | 16,384                | same        | 32,768            | Parsed AST nodes in one formula                                             |
| `per_formula_read_bytes`           | 256 MiB               | new         | 4 GiB             | Memory one formula holds in values copied from cells it reads               |
| `per_formula_output_bytes`         | 1 MiB                 | new         | 64 MiB            | Largest single text value a formula may build                               |
| `operation_input_bytes`            | 256 MiB               | 4 MiB       | 4 GiB             | Formula text scanned                                                        |
| `operation_tokens`                 | 268,435,456           | 1,048,576   | 4,294,967,296     | Tokens scanned                                                              |
| `operation_ast_nodes`              | 16,777,216            | 1,048,576   | 67,108,864        | Parsed nodes kept during one calculation                                    |
| `operation_range_cells`            | 268,435,456           | 131,072     | 4,294,967,296     | Range cells visited                                                         |
| `operation_dependency_edges`       | 67,108,864            | 524,288     | 1,073,741,824     | References between formula cells                                            |
| `operation_ready_queue_ops`        | 8,388,608             | 524,288     | 33,554,432        | Ordering work, two per formula                                              |
| `operation_evaluation_steps`       | 67,108,864            | 1,048,576   | 1,073,741,824     | Evaluation steps                                                            |
| `operation_match_work`             | 4,294,967,296         | 1,048,576   | 68,719,476,736    | Wildcard and criteria matching                                              |
| `operation_output_bytes`           | 1 GiB                 | 16 MiB      | 16 GiB            | All text produced, including intermediate values and formula-editing output |
| `operation_read_bytes`             | 4 GiB                 | new         | 64 GiB            | All cell text copied while evaluating                                       |

Notes on formula limits:

 -  `per_formula_output_bytes` (1 MiB default) fits Excel's 32,767-character
    cell limit roughly ten times over, while trusted workbooks have no
    per-formula text output cap.
 -  `operation_dependency_edges` counts only edges between formula cells;
    ordinary ranges over value cells no longer add quadratic edge counts.
 -  `operation_ready_queue_ops` is checked before parsing any formula, capping
    a single untrusted calculation at 4,194,304 formulas by default.
 -  Untrusted `per_formula_*` ceilings are unchanged, while every untrusted
    `operation_*` ceiling increased. On trusted workbooks, only stack-bound
    ceilings (`per_formula_nesting_depth` 128 and
    `per_formula_binary_chain_depth` 4,096) are enforced.
 -  Trusted workbooks (including `new Workbook()`) raise nesting to 128, binary
    chains to 4,096, tokens to 65,536, and AST nodes to 32,768, keep
    `per_formula_input_bytes` at 32,768, and lift all other fields. Methods
    without explicit limits use the workbook's defaults rather than
    `secure_default()`.

Exceeding a limit raises a resource-limit error carrying category, dimension,
limit, observed value, and stage:

| Limit                                              | Dimension                                           |
| -------------------------------------------------- | --------------------------------------------------- |
| `per_formula_read_bytes`                           | `retained_bytes`                                    |
| `per_formula_output_bytes`, `operation_read_bytes` | `output_bytes`                                      |
| Formula count (two ready-queue ops per formula)    | `operation_count` (checked before parsing formulas) |

~~~~ typescript
wb.calculateAll({ operationRangeCells: 1_048_576, operationReadBytes: 256 * 1024 * 1024 });
~~~~

### Other limits

Except for `SheetData` positional arrays (configurable via
`new SheetData(buffer, { maxPositionalCells })`; `toJSON`, `toCSV`, and
`toHTML` pass `Infinity` on trusted workbooks), these 1.1 limits are fixed.
Items marked “untrusted only” are lifted for trusted workbooks.

| Target                                                                                                         | Limit                                              |
| -------------------------------------------------------------------------------------------------------------- | -------------------------------------------------- |
| Repeated payload copies in picture, comment, threaded-comment, and conditional-format getters (untrusted only) | 256 MiB per call                                   |
| Number format code length                                                                                      | Formatted as `` `General` `` above 4,096 bytes     |
| Style tables scanned by `addStyle` and `setConditionalFormat` (untrusted only)                                 | 130,860 entries                                    |
| Hyperlink targets and display text / tooltips                                                                  | 2,084 / 255 UTF-16 code units                      |
| `SheetData` positional arrays                                                                                  | Greater of 10,000,000 slots or 4 per occupied cell |
| CLI terminal CSV output (after escaping)                                                                       | 64 MiB                                             |
| Repeated values in error messages                                                                              | 64 characters                                      |


Opt-in features
---------------

These features are new in 1.1 and leave default behavior unchanged unless
enabled:

| Feature                                         | Rust                                             | Node.js                                                               |
| ----------------------------------------------- | ------------------------------------------------ | --------------------------------------------------------------------- |
| Reject formula objects in JSON or store as text | none                                             | `fromJSON(..., { formulas: 'reject' \| 'text' })` (default `'allow'`) |
| Allow only listed hyperlink schemes             | `HyperlinkPolicy::check`                         | `setCellHyperlink(..., { allowedSchemes })`                           |
| Refuse unauthenticated (Standard) encryption    | `OpenOptions::require_authenticated_encryption`  | `requireAuthenticatedEncryption: true`                                |
| Refuse symbolic links on save                   | `SaveSymlinkPolicy::Refuse`                      | `followSymlinks: false`                                               |
| Store repeated strings once in v2 buffers       | `TraversalOptions::with_string_references(true)` | `stringReferences: true`                                              |
| Release a stream writer's temporary file early  | drop the `StreamWriter`                          | `close()` or `using`                                                  |

In `fromJSON`, plain strings such as `"=1+1"` are always stored as text; the
`formulas` option controls `{ type: 'formula', formula }` objects (`'allow'`,
`'reject'`, or `'text'`). See
[Data Features](../api-reference/data-features.md) (JSON and hyperlinks),
[Security and Protection](../api-reference/security-and-protection.md)
(encryption),
[Streaming and Bulk Transfer](../api-reference/streaming-and-transfer.md)
(`StreamWriter`), and [Workbook](../api-reference/workbook.md) (saves and
buffers).


Untrusted input
---------------

1.1's untrusted formula defaults accommodate large legitimate workbooks, which
means `calculateAll` on a hostile file can consume roughly 5 GB of extra memory
and tens of seconds of CPU before a limit stops it. Services running in
memory-constrained environments should pass tighter explicit limits.

Opened files default to `untrusted` unless opened as `trusted` or promoted with
`set_trust` / `setTrust('trusted')`. Workbooks created with `Workbook::new()`
or `new Workbook()` start as `trusted`, so pass explicit limits whenever
populating one from untrusted data.

1.0's defaults (the “1.0 default” column above) form a conservative baseline;
test them against your workload because they reject many ordinary workbooks.
The three fields added in 1.1 keep their defaults unless specified:

~~~~ rust
use sheetkit::FormulaLimits;

let conservative = FormulaLimits {
    operation_input_bytes: 4 * 1024 * 1024,
    operation_tokens: 1_048_576,
    operation_ast_nodes: 1_048_576,
    operation_range_cells: 131_072,
    operation_dependency_edges: 524_288,
    operation_ready_queue_ops: 524_288,
    operation_evaluation_steps: 1_048_576,
    operation_match_work: 1_048_576,
    operation_output_bytes: 16 * 1024 * 1024,
    ..FormulaLimits::secure_default()
};
wb.calculate_all_with_limits(conservative)?;
~~~~

~~~~ typescript
const conservative = {
  operationInputBytes: 4 * 1024 * 1024,
  operationTokens: 1_048_576,
  operationAstNodes: 1_048_576,
  operationRangeCells: 131_072,
  operationDependencyEdges: 524_288,
  operationReadyQueueOps: 524_288,
  operationEvaluationSteps: 1_048_576,
  operationMatchWork: 1_048_576,
  operationOutputBytes: 16 * 1024 * 1024,
};
wb.calculateAll(conservative);
~~~~

Review these additional safeguards for untrusted data:

 -  Apply an `allowedSchemes` allowlist for untrusted hyperlink targets.
 -  Pass `formulas: 'reject'` or `'text'` to `fromJSON`.
 -  Enable `requireAuthenticatedEncryption` when opening encrypted files that
    require integrity checks.
 -  Set `followSymlinks: false` when saving into shared directories.
 -  Lower open limits (`maxOuterInputBytes`, `maxParsedElementBytes`) to match
    expected input sizes.


Performance
-----------

These architectural changes alter scaling rather than returned results:

 -  **Reading worksheets**: rows and cells read through a direct parser rather
    than `quick-xml`'s serde layer, except for the fallback cases in
    [Worksheets read through the general path](#worksheets-read-through-the-general-path).
 -  **Saving worksheets**: rows and cells stream directly into the archive
    without assembling the full worksheet XML in memory first.
 -  **Encrypted workbooks**: trusted saves and opens stream packages through
    temporary files instead of holding multiple copies in memory.

Release builds of 1.1 compared with 1.0.1 on an Apple Silicon Mac:

 -  **Opening**: in Rust, reading the package and shared strings of a large
    workbook takes 42% less time, and hydrating its worksheets takes 14% less
    time. In Node.js, opening takes 33% less time at the median across
    benchmark fixtures; opening an encrypted file takes 64% less time.
 -  **Saving to a file**: in Rust, saving a generated 50,000-row by 20-column
    workbook takes 58% less time.
 -  **Memory**: in Rust, peak resident memory for opening a large file,
    building a 50,000-row by 20-column workbook, and saving it five times
    dropped from 506 MB to 229 MB.
 -  **Formula evaluation**: in Node.js, evaluating a single formula takes 8%
    less time at the median (6% to 11% less across fixtures and runs).
 -  **Small files**: in Node.js, opening small files takes roughly 9 to 18
    microseconds longer than in 1.0.1 (for example, 8% to 11% longer on
    `formulas.xlsx`). Files of roughly 1,000 rows or larger open faster.

These measurements are from a single machine. Full tables and caveats are in
[1.1 compared with 1.0.1](../performance.md#v1-1-vs-1-0-1) and
[Performance](../performance.md).


Upgrade checklist
-----------------

1.  Update Rust crates and `@sheetkit/node` together, rebuild native bindings,
    and recompile TypeScript.
2.  Audit `new Workbook()` / `Workbook::new()` callers that load untrusted
    data, and pass explicit limits where needed.
3.  Open trusted large files with `trust: 'trusted'` / `Trust::Trusted` (or
    `--trusted` in the CLI) instead of raising every limit manually.
4.  Update Rust exhaustive struct literals (`OpenLimits`, `FormulaLimits`,
    `OpenOptions`, `SharedItems`, `PivotTableDefinition`,
    `sheetkit_zip::read::Config`) and switch Rust date code from `chrono` to
    `jiff`.
5.  Register all `StreamWriter` style IDs with `addStyle` / `add_style` before
    calling save.
6.  Update `SheetData`, CSV, and HTML consumers for preserved column positions
    (`minCol` and `null` gaps).
7.  Update Node.js date checks from `'iso' in value` to `value.iso !== null`,
    and verify unstyled streamed or cached formula dates outside `1900`–`9999`.
8.  Update formula test expectations for whole-column/row references,
    blank-cell rules, and `DATE` before serial `0`.
9.  Replace full error-message string comparisons with
    `Error::ResourceLimitExceeded` or `isResourceLimitError(error)`.
10. Pass explicit conservative `FormulaLimits` and opt-in guards
    (`formulas: 'reject'`, `allowedSchemes`, `requireAuthenticatedEncryption`,
    `followSymlinks: false`) on untrusted-input services.
