# Migrating to 1.1

SheetKit 1.1 tightens how it reads, writes, and evaluates files that may come
from untrusted sources, and raises several defaults so that large legitimate
workbooks keep working. Most applications upgrade without code changes. This
guide lists every change you can observe from 1.0.x, who it affects, and what
to do. It covers the Rust crates, the `@sheetkit/node` package, and the CLI.

If you are upgrading from 0.5.1, read
[Migrating from 0.5.1 to 1.0](./migration-v1.md) first.

## What to check first

- **Opened files are untrusted, new workbooks are trusted.** Files you open
  default to untrusted and keep finite limits. Workbooks created with
  `Workbook::new()` or `new Workbook()` start as trusted and lift most
  quantity limits (keeping Excel specification limits, depth bounds, and
  finite per-formula defaults), so pass explicit operation limits when
  building a new workbook from untrusted data. Open files from trusted
  sources with `trust: 'trusted'` (`OpenOptions::new().trust(Trust::Trusted)`
  in Rust) to apply the trusted profile; see [Trust levels](#trust-levels).
- **Formula limits are much higher.** `calculateAll` and the other formula
  operations accept far larger workbooks by default. If you evaluate formulas
  in files you do not trust, pass lower limits; see
  [Untrusted input](#untrusted-input).
- **Whole-column and whole-row references calculate.** `SUM(A:A)` and
  `SUM(1:1)` now return a value instead of a parse error or `#VALUE!`.
- **Blank cells in formulas follow Excel.** Criteria, lookups, comparisons,
  and ranges used where one value is expected match Excel in recorded checks; see
  [Blank cells in formulas](#blank-cells-in-formulas).
- **Invalid cell values in ordinary cells fail every read.** Readers now
  reject out-of-range shared-string indexes and non-finite numbers in ordinary
  cells they read. In 1.0.1, `getCellValue` and the row stream reader already
  rejected out-of-range shared-string indexes, while all readers could return
  non-finite numbers. A malformed cached formula result can be omitted without
  failing the read.
- **Padded text keeps its whitespace.** Shared strings, inline strings,
  comments, and formula text preserve padding around non-whitespace text,
  subject to XML normalization; whitespace-only text is not preserved on every
  read path, and ordinary worksheet reads still trim `<v>`.
- **Node.js rows keep column positions.** Sparse `SheetData` rows are indexed
  from `minCol` with `null` for gaps, sparse CSV emits an empty field for each
  missing column from column A, and sparse HTML starts at the first buffered
  column and may represent a gap with one empty `colspan` cell.
- **Stream writer styles are checked at save.** A save fails with
  `style not found` while a streamed cell, row, or column uses a style ID that
  does not exist.
- **Hyperlink and conditional format references.** Hyperlink cells accept any
  A1 spelling and are stored in canonical form. Conditional format ranges are
  validated, and whole columns and rows are stored the way Excel stores them.
- **Rust struct literals.** `OpenLimits`, `FormulaLimits`, and `OpenOptions`
  have new public fields, and in `sheetkit-xml` so do `SharedItems` and
  `PivotTableDefinition`. Exhaustive struct literals written for 1.0.1 no
  longer compile; see [Rust API](#rust-api).
- **Dates use jiff instead of chrono.** In Rust, the date conversion functions
  and `CellValue` `From` impls now use `jiff::civil::Date` and
  `jiff::civil::DateTime` (covering years -9999 through 9999),
  `serial_to_date` / `serial_to_datetime` return `None` after 9999-12-31, and
  `TODAY()` / `NOW()` resolve the local time zone through jiff. Outside the
  public Rust date API, system-clock formulas (`TODAY()` and `NOW()`), and
  threaded-comment timestamps, the `chrono`-to-`jiff` migration retains the
  prior date conversion and formatting rules and the supported date text
  forms (other 1.1 formula, formatting, and validation changes on this page
  still apply); see [Rust API](#rust-api).
- **Date cells, `DATE`, and Node.js `DateValue`.** For newly written values,
  `StreamWriter` dates and cached formula date results set through the write
  APIs emit `t="d"` only when the serial converts to `YYYY-MM-DDTHH:MM:SS`
  in years 1900–9999 with a rounded time below 24:00:00, and write a plain
  numeric cell for other finite serials (on reopen, the fallback value
  remains numeric unless the cell has a date number format and is read in
  `DateInterpretation::NumFmt` mode); unchanged `t="d"` cells already in an
  opened workbook are not converted to numbers on save;
  `DATE` returns `#NUM!` before serial 0; and in Node.js, native `DateValue`
  results always set `iso: null` on conversion failure (update code that
  tested `'iso' in value`), while write APIs accept `DateValueInput` /
  `CellValueInput` with optional `iso`. See
  [Date cells and cached formula dates](#date-cells-and-cached-formula-dates),
  [`DATE` before serial 0](#date-before-serial-0), and
  [Date values and input types](#date-values-and-input-types).
- **Stricter package checks.** Some malformed ZIP structures, part names, and
  shared parts that 1.0 opened now fail to open.
- **CSV quoting.** Default CSV output also quotes fields that contain `;` or
  TAB. See [CSV and CLI output](#csv-and-cli-output).
- **Saved bytes.** The direct worksheet row-and-cell writer matches the serde
  writer for the same worksheet model, while 1.1 also changes text
  serialization, chart and drawing roots, pivot cache records, content-type
  entries, and compressed bytes depending on the deflate backend. See
  [Saved archive bytes](#saved-archive-bytes).
- **Charts.** Row and column edits now work in workbooks that contain charts
  read from a file, and newly serialized chart and drawing parts use prefixed root
  elements. See [Charts](#charts).

## Trust levels

Every workbook now has a trust level, `untrusted` or `trusted`. Untrusted
keeps SheetKit's finite default limits. Trusted workbooks lift most default
quantity limits, but retain Excel limits, safety checks, depth limits, and
finite per-formula defaults. At open, a value equal to its untrusted default
is treated as omitted, except for the explicit ZIP-entry and unzip-size
overrides. The full list is in
[Trust Levels](./trust-levels.md).

### Defaults

| Workbook | 1.1 trust level | Effect compared with 1.0 |
| --- | --- | --- |
| Opened from a file or buffer | Untrusted | Same limits as 1.0, plus the changes on this page |
| `Workbook::new()` / `new Workbook()` | Trusted | Lifts most default quantity limits on saves, formulas, traversal, and outputs (finite per-formula defaults remain) |

A new workbook holds only what your application writes, so 1.1 treats it as
trusted. If your application fills a new workbook with data from users, for
example through `fromJSON`, pass explicit limits to the formula, save, and
traversal calls that should stay bounded.

To open a file from a trusted source as trusted:

```rust
use sheetkit::{OpenOptions, Trust, Workbook};

let wb = Workbook::open_with_options(
    "export.xlsx",
    &OpenOptions::new().trust(Trust::Trusted),
)?;
```

```typescript
const wb = await Workbook.open("export.xlsx", { trust: "trusted" });
```

### Raising trust after open

`Workbook::set_trust(Trust::Trusted)` / `wb.setTrust('trusted')` raises the
trust of an open workbook, and `Workbook::trust()` / `wb.trust` reads it.
Operations started afterwards, including sheets loaded lazily after the call,
use the trusted limits. Checks made during open stay final, so a file that
failed to open untrusted must be opened again as trusted.

Trust cannot be lowered. Setting the current level again does nothing, and
lowering fails with `workbook trust cannot be lowered from trusted to
untrusted` (`Error::InvalidArgument` in Rust, `invalid argument: ...` in
Node.js).

### New Node.js open options

Node.js now sets every open limit that Rust's `OpenLimits` has. In addition to
`maxParsedElementBytes` (see [Opening](#opening)), the new options are `trust`
and the six pre-existing Rust `OpenLimits` fields:

| Node.js | Rust | Untrusted default | Ceiling (untrusted) |
| --- | --- | --- | --- |
| `trust` | `OpenOptions::trust` | `'untrusted'` | n/a |
| `maxEntryDeclaredBytes` | `limits.entry_declared_bytes` | 256 MiB | 1 GiB |
| `maxEntryActualBytes` | `limits.entry_actual_bytes` | 256 MiB | 1 GiB |
| `maxAggregateDeclaredBytes` | `limits.aggregate_declared_bytes` | 512 MiB | 4 GiB |
| `maxAggregateActualBytes` | `limits.aggregate_actual_bytes` | 512 MiB | 4 GiB |
| `maxCompressionRatio` | `limits.compression_ratio` | 100 | 1,000 |
| `maxRetainedPackageBytes` | `limits.retained_package_bytes` | 512 MiB | 2 GiB |

Under `trust: 'trusted'`, the six numeric options use the trusted profile
(unlimited) when omitted or set to their untrusted defaults. Other supplied
values must be positive JavaScript safe integers and remain in effect. When
present, `maxUnzipSize` overrides both aggregate byte limits. The values are
checked like the other options: `NaN`, infinite, fractional, negative, and
unsafe-integer values throw
`invalid argument: <name> must be a finite non-negative safe integer`, and zero
fails with a resource-limit error.

### Per-call limits start from the workbook

In Node.js, the limit objects passed to formula, save, encrypted save, stream
writer, traversal, raw buffer, and VBA calls now start from the workbook's own
defaults, and the fields you pass replace only those fields. On an untrusted
workbook the fields you leave out keep the untrusted defaults, as before. On a
trusted workbook they take the trusted profile defaults (unlimited for most
quantity limits, while keeping finite per-formula and grid limits).

In Rust, the methods without explicit limits (`calculate_all`, `save`,
`get_rows`, and the others) use the workbook's defaults, available as
`default_formula_limits()`, `default_save_limits()`,
`default_stream_limits()`, `default_traversal_limits()`,
`default_vba_limits()`, `default_crypt_limits()`, and
`default_open_limits()`. Build explicit limits from these, for example
`FormulaLimits { operation_range_cells: 1_000_000, ..wb.default_formula_limits() }`.
`FormulaLimits::secure_default()` and `SaveLimits::default()` still return
the untrusted values.

Without an explicit limit, `toCSV` and `toHTML` on a trusted workbook have
no output limit. On an untrusted workbook an explicit `maxOutputBytes` for
`toCSV` is still capped at 64 MiB. In Rust,
`serialize_csv_with_limit(rows, policy, limit)` takes the limit as an
argument; pass `u64::MAX` for trusted data. `serialize_csv` and
`serialize_csv_with_policy` keep the 64 MiB limit.

### Limit error messages

An error caused by an untrusted default that trusted lifts now ends with:

```text
; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted
```

An error for a limit you set explicitly to the untrusted default value also
shows this suggestion. Rust exposes it as
`ResourceLimitError::suggests_trust()`. The XML error for the skipped-event
budget, `deserializer buffered 4194304 events, limit exceeded`, carries the
same suffix. If you compare error messages exactly, compare the start of the
message or the error's code and fields instead.

When a worksheet exceeds the save limit for one XML part, the observed value
in the error is the size reached when writing stopped, not the size of the
whole worksheet. Worksheets are now written straight into the archive, so the
whole size is never known.

### CLI `--trusted`

Every CLI subcommand accepts `--trusted`, before or after the subcommand
name, to open the input file as trusted. When a limit that `--trusted` would
lift stops a command, the CLI prints the error and then
`hint: if the file comes from a trusted source, rerun with --trusted`. See
[CLI](./cli.md#trusted-input).

### Large encrypted workbooks

Trusted workbooks can be saved with a password and opened again when the
encrypted package is larger than 4 GiB. Both directions stream the package
through temporary files instead of holding it in memory. Untrusted workbooks
keep the 1.0 behavior and limits. See
[Large encrypted workbooks](./trust-levels.md#large-encrypted-workbooks).

## Opening and reading files

### Boolean values in XML

Boolean attributes accept the same spellings as in 1.0: `true`, `1`, `True`,
`TRUE`, `t`, `Yes`, `YES`, `yes`, `y` and `false`, `0`, `False`, `FALSE`,
`f`, `No`, `NO`, `no`, `n`. Surrounding XML whitespace is now ignored, and an
empty optional boolean reads as not set. Any other value still fails to open.
No action is needed.

### Whitespace and line ends in text

Shared strings (including those without `xml:space="preserve"`), inline strings,
comments, and formula text preserve padding around non-whitespace text, subject
to XML normalization; whitespace-only text is not preserved on every read path,
and ordinary worksheet reads still trim `<v>`. In 1.0.1, the row stream reader
already preserved padding in inline strings and formulas, and the shared-string
reader already preserved it when it used its raw scan. Two XML rules still apply
when reading: a CRLF line end in text becomes LF, and a newline or tab written
raw inside an attribute value becomes a space.

This affects files with padded text and code that relied on SheetKit trimming
it. Trim values yourself where you need to.

### Invalid cell values

Readers now reject out-of-range shared-string indexes and non-finite numbers
in ordinary cells they read (`getRows` / `get_rows`, `getCols` / `get_cols`,
`toJSON`, `toCSV`, `toHTML`, `getRowsBuffer` and the other raw buffers,
`getCellValue` / `get_cell_value`, and the row stream reader). In 1.0.1,
`getCellValue` and the row stream reader already rejected out-of-range
shared-string indexes (bulk readers returned an empty string), while all
readers could return non-finite numbers. A malformed cached formula result can
be omitted without failing the read.

This affects files written by faulty tools. Catch the error and fix the file
where it was produced.

### Corrected cell values

Some cells now read as Excel shows them:

- An inline rich-text string reads as its text across every reader. In 1.0.1,
  `getCellValue` / `get_cell_value`, `get_rows`, and `get_cols` returned an
  empty string (raw buffers and the row stream reader already concatenated
  runs).
- A boolean cell whose value is `true` reads as `true` across every reader.
  In 1.0.1, `getCellValue` / `get_cell_value`, `get_rows`, `get_cols`, and the
  row stream reader read `false` (raw buffers already read `true`).
- An error-typed cell whose value is not an Excel error code reads as a string
  across every reader (in 1.0.1, `getCellValue` / `get_cell_value`, the row
  stream reader, and raw buffers returned it as an error).
- An empty `<v></v>` in an ordinary numeric, date, or shared-string cell reads
  as empty. In 1.0.1, `getCellValue` / `get_cell_value` and the row stream
  reader errored on empty numeric values. An empty boolean value still reads as
  `false`, and an empty text value can read as an empty string.
- The row stream reader rejects the same malformed structures as the other
  readers, and an error ends the stream.

Update tests that expected the 1.0 values. The full rules are in
[How stored values are read](../api-reference/cell.md#how-stored-values-are-read).

### `_xHHHH_` escapes

Spreadsheet cell strings and legacy note (comment) text decode `_xHHHH_`
escapes the way Excel displays them, so `lit_x0041_` reads as `litA`. The
threaded-comment text field does not use `ST_Xstring` decoding. SheetKit 1.0
saved a literal sequence such as `_x0041_` without escaping it, so that text
reads differently in 1.1. SheetKit 1.1 escapes these sequences when it saves
(see [Saved text](#saved-text)). If the original text matters, write it again
with 1.1.

### XML structure limits

A file fails to open when an element has more than 128 namespace declarations
in scope, when elements nest deeper than 65,535 levels, or when a table part
nests deeper than 128 levels. These limits are fixed. Ordinary workbooks stay
far below them.

### ZIP structure checks

Opening checks the ZIP structure more strictly:

- The end-of-central-directory record must start within the last 65,557 bytes
  of the file, the most that a ZIP comment allows. A file with more data
  appended after the archive fails with `Could not find EOCD`.
- Entries that overlap or share bytes fail.
- A central directory larger than 1 KiB per allowed entry fails: 4 MiB at the
  untrusted default of 4,096 entries. Trusted opens lift the default entry limit
  and central-directory cap; the central-directory cap remains in effect
  whenever the archive-entry limit is finite (via `maxZipEntries` in Node.js,
  or `max_zip_entries` or a non-default `limits.archive_entries` in Rust).
- An entry with two ZIP64 extra fields fails.
- An entry that inflates beyond its declared size fails with a ZIP error. In
  1.0.1, exceeding the byte or compression-ratio budget first reported a
  resource-limit error.
- A file made of concatenated archives no longer falls back to the earlier
  archive.

Raising `maxZipEntries` / `max_zip_entries` (or `limits.archive_entries` in
Rust) raises the central-directory bound;
the other checks cannot be relaxed. If you matched the resource-limit error for
an oversized entry, match the ZIP error instead. See
[Known Limitations](./known-limitations.md#zip-structure-is-checked-before-any-part-is-read).

### Part names and relationships

- A ZIP entry name that contains `:`, `\`, a control character, a leading `/`,
  or a `.` or `..` segment fails to open.
- A relationship that points the workbook, styles, shared strings, or theme at
  a different existing part fails to open.
- Fixed parts stored under a different letter case are now found and read:
  `xl/SharedStrings.xml`, `xl/Styles.xml`, `xl/theme/Theme1.xml`,
  `xl/Workbook.xml`, `docProps/Core.xml`, and case variants of
  `[Content_Types].xml`, `_rels/.rels`, `xl/_rels/workbook.xml.rels`,
  `docProps/app.xml`, and `docProps/custom.xml`. 1.0 ignored a case-variant
  shared-strings part, so its strings were lost. Saving writes the canonical
  names and updates the references.
- Two entries whose names differ only in letter case still fail.

These failures affect files written by tools that do not follow the package
naming rules. Save such files again with a tool that writes standard names.

### Parts shared by several sheets

A comments, VML drawing, or threaded-comments part that several sheets or
several relationship types share now fails to open with an error saying the
part is `shared by multiple owners`. Excel writes one such part per sheet, so
this affects files from other tools only. Regenerate such files so that each
sheet has its own part.

### Auxiliary parts that are not valid UTF-8 XML

Comments, threaded comments, the person list, and tables are decoded as strict
UTF-8 XML. When one of these parts is invalid, the getters and editors that
need it throw. The document-property, person-list, pivot, picture, and chart
getters return empty results instead. Saving writes an unreadable part back
unchanged; in 1.0.1, lazy hydration dropped an unparseable part on save. See
[Known Limitations](./known-limitations.md#auxiliary-parts-must-be-utf-8-and-well-formed)
for the full list of affected methods.

### Encrypted files and VBA projects

- Duplicate names in one compound-file storage, compared without regard to
  letter case, fail to open.
- A repeated FAT sector fails to open.
- A VBA `dir` stream deeper than storage level 3 is not found.
- Agile encryption requires the exact Office name of the hash algorithm.

These affect damaged files and files from nonstandard tools. Save them again
in Office.

### Theme colors

A theme color that is not six hex digits reads as `null` / `None` from
`getThemeColor` / `get_theme_color`. 1.0 returned the raw text.

### Form controls

Form controls inside XML comments or CDATA sections are no longer reported.

### Worksheets read through the general path

Worksheets are now read by a direct reader for the layout Excel and SheetKit
write. Two kinds of worksheet are read through quick-xml's general serde path
instead: XML 1.1 documents, and worksheets that place
`conditionalFormatting` before `sheetData`. They give the same values and the
same parse errors, but they read more slowly, and a document with several
faults can report a different one of them first. The reported `observed` value
can also differ for a parsed-element limit error. The general reader needs a
writable system temporary directory when it spools `sheetData`. In 1.0.1,
row-limited reads already used a temporary file; ordinary full reads did not
use this `sheetData` spool. On Unix, set `TMPDIR` to a writable directory if
needed. See
[Architecture](../architecture.md#how-worksheets-are-read).

## Writing and saving

### Hyperlink references

`setCellHyperlink` / `set_cell_hyperlink` accepts a cell or range in any A1
spelling: `b2`, `$B$2`, `$b2:c$3`. The reference is stored in canonical form
(`B2`, `B2:C3`), and `getCellHyperlink` and `deleteCellHyperlink` accept any
spelling. 1.0 stored the reference as given and matched it exactly, so setting
`b2` after `B2` added a second link. In 1.1 it replaces the first:

```typescript
wb.setCellHyperlink('Sheet1', 'B2', { linkType: 'external', target: 'https://example.com' });
wb.setCellHyperlink('Sheet1', 'b2', { linkType: 'external', target: 'https://example.org' });
wb.getCellHyperlink('Sheet1', '$B$2')?.target; // 'https://example.org'
```

These inputs are now rejected:

- an empty target;
- control characters, including TAB, in an external or email target;
- an email target that does not start with `mailto:`;
- a target or display text longer than 2,084 UTF-16 code units, or a tooltip
  longer than 255;
- a range whose first cell is below or to the right of its last cell;
- anything that is not a cell or range reference, such as `Sheet1!A1`.

1.0 accepted all of these. If your code normalized hyperlink references
itself, you can remove that code.

### Conditional format ranges

`setConditionalFormat` / `set_conditional_format` now validates `sqref`. 1.0
accepted any string. A range is one or more space-separated parts, and each
part is a cell, a cell range, a whole-column range, or a whole-row range.
Whole columns (`A:A`, `A:C`, `$A:$C`) and whole rows (`1:1`, `2:5`) are
stored the way Excel stores them, and `getConditionalFormats` returns that
form. Cells and cell ranges are stored as given. `deleteConditionalFormat`
accepts either form.

```typescript
wb.setConditionalFormat('Sheet1', 'A:A', rules);
wb.getConditionalFormats('Sheet1')[0].sqref; // 'A1:A1048576' (1.0: 'A:A')
wb.deleteConditionalFormat('Sheet1', 'A:A'); // removes it
```

Invalid ranges fail with an invalid-reference error, for example `Sheet1!A1`,
`A`, `1`, `A:1`, `0:0`, `1048577:1048577`, `XFE:XFE`, `A1;B2`, `=A1`, and the
empty string. If your code compares the `sqref` it reads back with the one it
wrote, compare against the stored form.

### Values rejected on write

These values now fail instead of being written:

- `NaN` and infinite numbers in workbook cells (`StreamWriter` already rejected
  them in 1.0.1);
- error values that are not Excel error codes, such as `#FOO`;
- rich text whose runs together exceed 32,767 bytes of UTF-8;
- a font size of 0 or less;
- negative page margins;
- a shape line width above 1,584 pt;
- Rust's `set_sheet_data` now rejects `start_row = 0` whenever the outer array
  contains at least one row. In 1.0.1, a row-zero origin could pass if at least
  two rows were supplied and all were empty. An empty outer array still does
  not validate the origin.
- In Rust, `sheetkit_core::sheet::set_default_col_width` now rejects `NaN`
  and negative widths (including `-INFINITY`) with `Error::ColumnWidthExceeded`,
  matching `set_col_width` (`0.0..=255.0` is accepted; 1.0.1 already rejected
  widths above `255.0` including `+INFINITY`, but stored `NaN`, negative, and
  `-INFINITY` values, for example `defaultColWidth="NaN"`). There is no
  Node.js entry point for this function.

Validate such values before writing them, or handle the error.

### Defined names

`setDefinedName` / `set_defined_name` rejects an empty or whitespace-only
value, a name equal to a table name, and R1C1 references with omitted row or
column parts such as `RC`, `R1C`, or `RC2` (1.0.1 already rejected full `R1C1`
references and `R` / `C`). See
[Defined Names](../api-reference/advanced.md#defined-names).

### Stream writer styles

`applyStreamWriter` / `apply_stream_writer` accepts style IDs that are not
registered yet, so you can register styles after streaming. Every save then
checks them: `save`, `saveWithPassword`, `writeBuffer`, and their sync and
Rust variants fail with `style not found: <id>` while a streamed cell, row, or
column uses an ID that does not exist. The error names the largest missing ID.
The check runs before any output is written, so an existing file is left
untouched. 1.0 did not check these IDs and wrote them into the file as they
were, so a save that succeeded in 1.0 can fail in 1.1.

Register every streamed style with `addStyle` / `add_style` before you save.
Style indexes inside loaded files are written back unchanged, as in 1.0.

### Date cells and cached formula dates

Only two write paths create new `t="d"` cells: `StreamWriter` (for
`CellValue::Date` and cached formula date results) and the workbook write
APIs when storing a cached formula date result. Writing a plain date with
`set_cell_value` / `setCellValue` still writes a numeric cell with a date
style, as in 1.0.1.

In 1.1, those newly written values use `t="d"` only when the internal
converter can format the serial as `YYYY-MM-DDTHH:MM:SS` (rounded to the
nearest second, as in 1.0.1): finite serials with `floor(serial)` in
`1..=2958465` (years `1900..=9999`) whose rounded time is below `24:00:00`.
Other finite date serials are written as
numeric cells without a `t` attribute, retaining any style (`s`) and
formula (`<f>`). An unchanged `t="d"` cell already in an opened workbook
keeps its `t="d"` type and is not converted to a number on save; its `<v>`
text is the original XML when the worksheet is copied unchanged, and the
parsed value (for example, with surrounding XML whitespace trimmed) when
the worksheet is rewritten. Non-finite date serials are rejected before
writing with
`Error::StreamNonFiniteValue` (or `TypeError` in `fromJSON`; for cached
formula dates in `fromJSON`, cached result values are validated only with
`formulas: 'allow'`, while `formulas: 'text'` stores the formula source as
text without validating the result value and `formulas: 'reject'` rejects
the formula object).

Without a date number format, or when opened in `CellType` mode
(`DateInterpretation::CellType` / `dateInterpretation: 'cellType'`), a
fallback ordinary date reads back as a number (`CellValue::Number` in Rust;
`number` in Node.js). APIs that expose cached formula results report a
numeric result (`{ valueType: 'number', numberValue }` in Node.js).
Instead of a cached result, `SheetData` returns the formula expression as
the cell value and `getRowsRaw` stores it in `cellStringValues`. With a
date number format and the default `NumFmt` mode
(`DateInterpretation::NumFmt`), the ordinary value or exposed cached result
reads back as a date.

| Input (unstyled cell) | 1.0.1 bytes and read-back | 1.1.0 bytes and read-back |
| --- | --- | --- |
| `StreamWriter` `Date(2958465.5)` | `<c r="A1" t="d"><v>9999-12-31T12:00:00</v></c>` -> `Date(2958465.5)` | unchanged |
| `StreamWriter` `Date(2958466)` | `t="d"` with `<v>+10000-01-01T00:00:00</v>` -> `Date` | `<c r="A1"><v>2958466</v></c>` -> `Number(2958466)` |
| `StreamWriter` `Date(0.5)`, `Date(-1)`, `Date(95051806)` | `t="d"` with numeric `<v>` -> `Date` | no `t`, same `<v>` -> `Number` |
| `StreamWriter` `Date(45458.9999999)` (rounds to `24:00`) | `t="d"` with `<v>45458.9999999</v>` -> `Date` | `<c r="A1"><v>45458.9999999</v></c>` -> `Number(45458.9999999)` |
| Formula `1` with cached `Date(2958466)` | `<c r="A1" t="d"><f>1</f><v>+10000-01-01T00:00:00</v></c>` -> `Formula { result: Date }` | `<c r="A1"><f>1</f><v>2958466</v></c>` -> `Formula { result: Number(2958466) }` |

Check unstyled streamed dates and cached formula dates whose finite serial
has `floor(serial)` outside `1..=2958465` or whose time rounds to
`24:00:00`. These values now read back as numbers unless date-style
promotion applies. Apply a date style if you need date promotion under
`DateInterpretation::NumFmt`, or handle numeric read-back. Only
`set_cell_value` / `setCellValue` applies a date style automatically to a
plain date value (not to a formula's cached date result); `set_cell_values` /
`setCellValues`, `set_row_values` / `setRowValues`, `set_sheet_data` /
`setSheetData`, `set_sheet_data_buffer` / `setSheetDataBuffer`, `fromJSON`,
and `StreamWriter` (`write_row`, `write_rows`, `write_row_with_style` /
`writeRow`, `writeRows`, `writeRowWithStyle`) do not apply a date style
automatically.

### Saved text

- Characters that XML cannot carry are saved as `_x0001_`-style escapes in
  spreadsheet cell strings and legacy note (comment) text, and dropped from
  other generated XML fields (including threaded-comment text).
- Literal text such as `_x0041_` in those `ST_Xstring` fields is saved as
  `_x005F_x0041_`, so it reads back unchanged.
- In generated XML, carriage returns in normal character data are written as
  `&#13;`, and tab, line feed, and carriage return in attribute values are
  written as numeric character references (XML comments, CDATA sections, and
  processing instructions pass through apart from removing XML-invalid
  characters).
- A shared string made only of carriage returns, such as `"\r"`, keeps
  `xml:space="preserve"` and survives save and reopen. In 1.0 it read back
  empty.
- The stream writer keeps control characters, escaped, instead of dropping
  them.

Escaped text in supported cell strings and legacy notes round-trips.
Characters removed from other fields are not restored.

### Saving through symbolic links

When the destination is a symbolic link, its final target must have the same
workbook extension as the path you pass. A destination that is a directory or
another non-regular file is refused. To refuse symbolic links altogether, pass
`followSymlinks: false` in Node.js or `SaveSymlinkPolicy::Refuse` in Rust. See
[Symbolic links and the destination directory](../api-reference/workbook.md#symbolic-links-and-the-destination-directory).

### Other save changes

- Before raw-copying an untouched worksheet from a lazily opened workbook,
  SheetKit re-verifies it if it detects a changed source-file fingerprint;
  the save fails if re-verification fails or if the post-copy fingerprint
  check detects a change.
- Duplicate content-type entries are merged.
- An image whose MIME type differs from the default for its extension gets a
  content-type override.
- `deleteChart` keeps a chart part that another drawing still uses.
- Comment and VML parts with invalid names are renamed on save.
- A trusted save that needs ZIP64, such as one with an entry above 4 GiB,
  records a minimum extraction version of at least 4.5 on entries whose
  central record needs ZIP64 (including offset-only entries); in the recorded
  Excel check, the generated file opened. See
  [Saved archive bytes](#saved-archive-bytes).

### Pivot tables

In the recorded check with Microsoft Excel 16.115 for Mac on 2026-11-18, pivot
tables written by SheetKit opened without repair. Pivot definitions carry
`dataCaption="Values"`, shared items declare their value types as Excel
does, and every pivot cache record value is an `<x>` index into the field's
shared items instead of a plain number. Tools that read pivot cache records
directly must resolve `<x>` indexes.

### Style table size

On untrusted workbooks, `addStyle` / `add_style` and `setConditionalFormat` /
`set_conditional_format` fail with a `cell styles exceeded` error when a
style table they scan holds more than 130,860 entries. The tables are listed in
[Style](../api-reference/style.md).

### ZIP timestamps

Newly written ZIP entries carry the fixed modification time 1980-01-01 00:00.
Default builds already did this; builds that enabled the `time` feature of the
`zip` crate no longer vary newly written entry timestamps with the wall
clock. Raw-copied worksheets from untouched lazily opened workbooks retain
their compressed payload and valid source modification time; their ZIP headers
are rebuilt.

### Saved archive bytes

Worksheet rows and cells are now written by a direct writer that streams them
into the archive. The direct worksheet row-and-cell writer matches the serde
writer for the same worksheet model. This does not mean that every saved part
matches 1.0.1: 1.1 also changes text serialization, chart and drawing roots,
pivot cache records, and content-type entries.

The compressed bytes can still differ from 1.0. SheetKit compresses through
the `flate2` crate, whose deflate backend depends on the features enabled
anywhere in your application's dependency graph: its default Rust backend, or
`zlib-rs` when another dependency turns it on. `zlib-rs` output depends on
how the input is split into writes, and the direct writer splits it
differently from 1.0. Either way the result is valid deflate data that
decompresses to the same worksheet XML for the same worksheet model. If you
compare saved files byte for byte, compare the decompressed parts instead.

A trusted save adds ZIP64 fields only to entries and archives that pass the
4 GiB ZIP32 range. Every other file is written in ZIP32 form as before.

## Charts

### Row and column edits in workbooks with charts

In 1.0, rows and columns could not be inserted or removed in a workbook that
contained any chart read from a file, including a chart that SheetKit had
written itself. `insertRows`, `removeRow`, `duplicateRow`, `insertCols`,
and `removeCol` (`insert_rows`, `remove_row`, `duplicate_row`,
`insert_cols`, and `remove_col` in Rust) failed on every sheet with
`` XML deserialization error: ... missing field `c:chart` ``.

In 1.1 these edits succeed. The series references of a chart read from a file
shift the same way as those of a chart created with `addChart`: the series
name, categories, values, X values, Y values, and bubble sizes, in the chart
types listed in [Charts](../api-reference/chart.md). Only the text of these
references changes; the rest of the chart part is saved byte for byte as it
was read. Charts that do not refer to the edited sheet are left unchanged. If
a chart part cannot be read or rewritten, the edit fails and the workbook is
left unchanged.

Chart title references, multi-level category references, data label ranges,
error bar ranges, and Excel 2013 extension references are still not updated.
Deleting the whole category column of a series writes `#REF!` into its
category reference. See
[Known Limitations](./known-limitations.md#structural-edits).

### Chart and drawing roots in saved files

1.0 wrote chart parts with an unprefixed `chartSpace` root and drawing parts
with an unprefixed `wsDr` root, both in no namespace. In the recorded check on
2026-11-18, Microsoft Excel 16.115 for Mac refused such files. Newly serialized
chart and drawing parts in 1.1 use
`c:chartSpace` and `xdr:wsDr` in their namespaces. Parts saved from retained
raw XML can keep their original roots, including a legacy unprefixed chart
root after a series-reference edit. In that recorded check, Excel 16.115 for
Mac opened column, line, pie, scatter, and combo charts newly saved by 1.1
without repair and reported the series formulas SheetKit wrote, including
after SheetKit reopened the file and inserted rows and columns.

SheetKit reads both root forms, so files saved by 1.0 still open. Consumers of
saved files should accept both forms: tools that find these parts by matching
the text `<chartSpace` or `<wsDr` must also match the prefixed roots. Because
the 1.0 roots are in no namespace, an XML parser finds both forms only when it
compares the root's local name, not its namespace.

## Formulas

### Whole-column and whole-row references

The formula engine now parses and calculates whole-column and whole-row
references: `A:A`, `$A:$C`, `Sheet1!A:B`, `'My Sheet'!$B:$B`, `1:1`,
`$2:3`, and `Sheet1!1:3`. In 1.0, `evaluate_formula` returned a parse error
for them and `calculate_all` stored `#VALUE!` as the cached result. Forms
outside the grid, such as `XFE:XFE` and `0:0`, and mixed forms such as
`A:B1` stay parse errors.

```typescript
wb.evaluateFormula("Sheet1", "SUM(A:A)");      // sum of column A
wb.evaluateFormula("Sheet1", "COUNTIF(1:1,\">0\")");
```

A range read now visits only the cells that hold values. The formula limits
still charge every range by its area, empty cells included.
On an untrusted workbook one whole column (1,048,576 cells) costs 1,048,576
of `operation_range_cells` and 32 MiB of `per_formula_read_bytes` on 64-bit
builds. With the defaults, one calculation can read about 256 whole columns
and one formula about 8; beyond that the error carries the
[trust hint](#limit-error-messages). A whole-sheet range such as
`A1:XFD1048576` is rejected on untrusted workbooks before any cell is read.
Trusted workbooks have no such limits, so open large files from trusted
sources as trusted when their formulas use whole-column references.

### Blank cells in formulas

Blank-cell handling in formulas was updated to match Excel. In the recorded
check against Microsoft Excel 16.115 for Mac on 2026-11-17, 1.1 matched
Excel's result in every row below. The "Before" column shows what a SheetKit
development build returned just before this change; it was not rechecked against
a 1.0.x release.

| Formula | Cells | Before | 1.1 and Excel |
| --- | --- | --- | --- |
| `COUNTIF(r,"*")`, `COUNTIF(r,"<b")` | `r` is blank | 1, 1 | 0, 0 |
| `COUNTIF(r,"<>5")` | `r` is blank | 0 | 1 |
| `COUNTIF(r,"")`, `COUNTIF(r,"=")`, `COUNTIF(r,"<>")` | `r` holds a formula that returns `""` | 0, 1, 0 | 1, 0, 1 |
| `COUNTIF(r,"<=")` | `r` is blank | 1 | 0 |
| `COUNTIF(r,">0")` | `r` is `TRUE` | 1 | 0 |
| `COUNTIF(A1:A30,ZZ1)` | `ZZ1` blank, one 0 in the range | 16 | 1 |
| `COUNTBLANK(A3)` | `A3` holds a formula that returns `""` | 0 | 1 |
| `VLOOKUP(5,AH1:AI12,2)` | `AH`: 1, 2, blank, 4, 5, then blanks | `"a12"` | `"a5"` |
| `MATCH(0,AH1:AH12,0)` | no zero, some blanks | 3 | `#N/A` |
| `MATCH(ZZ1,AP1:AP5,0)` | `ZZ1` blank, `AP3` = 0 | 1 | 3 |
| `=BE1:BE5*2` in row 3, in row 7 | `BE3` = 3 | 2, 2 | 6, `#VALUE!` |
| `=Sheet2!HA1:HC5+0` in `HB2` | `Sheet2!HB2` = 22 | 11 | 22 |
| `=N(BE1:BE5)`, `=EDATE(BF1:BF5,1)` in row 3 | | 1, 45031 | 1, `#VALUE!` |
| `=CONCAT(BE1:BE5)` | 1, blank, 3, `"x"`, 5 | `"1"` | `"13x5"` |
| `=ZZ1`, `=INDEX(AP1:AP5,1)` | blank | empty | 0 |
| `=CA1&"x"` | `CA1` holds `=ZZ1` | `"x"` | `"0x"` |
| `=ZZ1=""`, `=ZZ1=FALSE` | `ZZ1` blank | `FALSE`, `FALSE` | `TRUE`, `TRUE` |
| `AND(ZZ1:ZZ5)`, `OR(ZZ1)` | blanks | `TRUE`, `FALSE` | `#VALUE!`, `#VALUE!` |
| `IMSUM(AR1:AR3)` | `"1+i"`, blank, `"2"` | `#NUM!` | `"3+i"` |

The rules behind the table:

- **Criteria** (`COUNTIF`, `SUMIF`, `AVERAGEIF`, and the `IFS` forms):
  `""` matches blank cells and empty text, `"="` only blank cells, and
  `"<>"` every cell that is not blank. `<`, `>`, `<=`, and `>=` with
  nothing after them match nothing. With an operand, a blank cell matches only
  `<>`. A criterion that refers to a blank cell means 0. A boolean matches a
  numeric criterion only through `<>`.
- **Lookups**: a blank lookup value means 0. Blank cells never match, and
  approximate lookups (`VLOOKUP`, `HLOOKUP`, `MATCH` with 1 or -1, `LOOKUP`)
  pass over them.
- **Formula cells**: a formula whose result is blank stores 0, also when
  another formula reads it. A comparison treats a blank as 0, `""`, or
  `FALSE`, depending on the other operand.
- **A range where one value is expected**: `calculate_all` uses the cell in
  the formula's row or column (both for a rectangle), as Excel's implicit
  intersection does, and gives `#VALUE!` when there is none. `N` and `T`
  take the first cell. Analysis ToolPak functions such as `EDATE`,
  `DEC2BIN`, and `IMREAL` return `#VALUE!` for a range of several cells.
  `CONCAT` reads every cell of a range. `evaluate_formula`, which has no
  formula cell, still reads the first cell of the range.
- **Other functions**: `COUNTBLANK` counts empty text. `AND`, `OR`, and
  `XOR` with no values give `#VALUE!`. `IMSUM` and `IMPRODUCT` count blank
  cells as 0.

Recalculate cached results you stored with 1.0 if they depend on blank cells.
Some differences from Excel remain for cells that are not blank; they are
listed in [Known Limitations](./known-limitations.md#criteria-lookups-and-logical-functions-on-non-blank-cells).

### `DATE` before serial 0

`DATE` now returns `#NUM!` when the resulting date is before `1899-12-31`
(serial `0`). In 1.0.1 it returned a negative date serial.

| Formula | 1.0.1 | 1.1.0 |
| --- | --- | --- |
| `DATE(1900,1,-5)` | date serial `-5` | `#NUM!` |
| `DATE(1900,0,30)`, `DATE(1900,1,-1)` | date serial `-1` | `#NUM!` |
| `DATE(1900,1,0)` | serial `0` | unchanged |
| `DATE(1900,2,28)` / `DATE(1900,3,1)` | `59` / `61` | unchanged |

Check formulas or tests that relied on negative serials from `DATE`.

## Node.js API

### `SheetData` rows

Rows decoded from sparse buffers are positional. In sparse `SheetData` rows,
`getRow`, `toArray`, and `rows` put each value at `column - minCol` (index 0
is `minCol`; add `minCol` to the index to get the 1-based worksheet column),
with `null` for empty cells. 1.0 returned only the occupied values, packed
together.

```typescript
// Row 1 has values in A1 and C1; the sheet's first column is A.
const sheet = new SheetData(wb.getRowsBuffer('Sheet1'));
sheet.getRow(1);
// 1.0: ['a', 'c']
// 1.1: ['a', null, 'c']
```

`toArray()` and `rows()` throw a resource-limit error when the result would
hold more than 10,000,000 slots and more than four slots per occupied cell.
Code that expected packed values must now account for `minCol` and `null`
gaps. For sheets with a few distant cells, use `occupiedRows()`.

### CSV and HTML

`toCSV` and `toHTML` keep column positions on sparse sheets. CSV emits a field
for each column starting at A. Sparse HTML starts at the first buffered column
and may represent a gap with one empty `colspan` cell.

```typescript
// A1 = 'a', C1 = 'c'
wb.toCSV('Sheet1');
// 1.0: 'a,c'
// 1.1: 'a,,c'
```

Update consumers that relied on the packed output.

### `getRowsBufferV2` and string references

`getRowsBufferV2` returns the same version 2 format as 1.0 by default. A new
option stores each repeated shared string once: pass `stringReferences: true`
in the Node.js `TraversalOptions`, or pass
`TraversalOptions::with_string_references(true)` to
`sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_options` in Rust.
Later cells then hold a 4-byte reference (cell type `0x08`), and a buffer that
contains a reference says version 3 in its header. A buffer without repeated
strings stays at version 2.

`SheetData`, the bundled decoders, and `setSheetDataBuffer` read both
versions. A custom decoder must handle type `0x08` or reject version 3, and
decoders from SheetKit 1.0 reject version 3. Sparse reads through `getRows`,
`getRowsRaw`, `getRowsIterator`, `toJSON`, `toCSV`, and `toHTML` request
string references internally without changing their return values.

### `setSheetDataBuffer` and the decoders

- Empty records in a sparse v1 buffer no longer delete cells. Empty-cell
  records never clear a cell, in any format.
- A zero-length buffer, a boolean value other than 0 or 1, and an empty-row
  marker in a dense v1 or a v2 buffer throw.
- The Rust and TypeScript decoders accept the same buffers. Every string-table
  entry must be valid UTF-8, and an empty buffer is the 16-byte header alone.
- A Buffer backed by a `SharedArrayBuffer` is decoded from a private copy, so
  a Worker that writes the shared memory during the call cannot change what is
  decoded. Ordinary Buffers are still decoded without a copy.

To clear a cell, call `setCellValue` with `null` instead of sending an empty
record.

### `SheetData` options

`new SheetData(buffer, { maxPositionalCells })` sets the positional-array cell
limit. It accepts a positive JavaScript safe integer or `Infinity` (unlimited)
and throws a `TypeError` for any other value. The new default is the larger of
10,000,000 slots and four slots per occupied cell. On trusted workbooks, `toJSON`,
`toCSV`, and `toHTML` pass `Infinity`.

### Date values and input types

- **Native `DateValue` results always include `iso`.** Every native `DateValue`
  (`getCellValue`, `evaluateFormula`, and `formula.result.date` in `getRows`,
  `getRowsIterator`, `getCols`, and `SheetStreamReader`) now has an own `iso`
  property set to `null` when conversion fails. In 1.0.1, native reads omitted
  `iso` on failure: for example, serial `95051806` returned
  `{ type: 'date', serial: 95051806 }` and now returns
  `{ type: 'date', serial: 95051806, iso: null }`. In 1.0.1, `SheetData` and
  `toJSON` already used `iso: null` when their own conversion failed; they
  did not use the native cutoff. Ordinary date cells in `getCols` and
  `SheetStreamReader` still omit `value` on `JsColCell` / `JsRowCell` when
  conversion fails, and `getRows` / `getRowsIterator` still leave `value` unset.
- **`SheetData` and `toJSON` match native `iso` text.** `SheetData` and
  `toJSON` now produce the exact same `iso` strings as native reads (`YYYY-MM-DD`
  or `YYYY-MM-DDTHH:MM:SS`). Years `10000` through `262142` have a leading `+`
  and an unpadded year. Conversion returns `null` for non-finite serials,
  serials below `1`, serials at `95051806` and above, or when the rounded time
  reaches `24:00:00`. In 1.0.1, `SheetData` sliced `Date.prototype.toISOString()`
  to 10 or 19 characters, which produced truncated text for years after `9999`.
  For serials `95051806` and above, 1.0.1 returned sliced JavaScript ISO text
  only if the rounded time was below `24:00:00` and the timestamp was in
  range for JavaScript `Date`; otherwise it returned `null`. In 1.1.0 these
  serials always return `iso: null`.

  | Serial | 1.0.1 `SheetData` `iso` | 1.1.0 (same as native) |
  | --- | --- | --- |
  | `2958465` / `2958465.5` | `9999-12-31` / `9999-12-31T12:00:00` | unchanged |
  | `2958466` | truncated text | `+10000-01-01` |
  | `2958466.5` | truncated text | `+10000-01-01T12:00:00` |
  | `95051805.9999942` (last convertible) | truncated text | `+262142-12-31T23:59:59` |
  | `95051806` and above | sliced JS `toISOString()` text only when rounded time < `24:00:00` and within JS `Date` range; otherwise `null` | `null` |

- **Date inputs without `iso`.** `@sheetkit/node` now exports `DateValueInput`
  (`iso?: string | null`), `FormulaValueInput`, `FormulaResultValueInput`, and
  `CellValueInput`. `setCellValue`, `setCellValues`, `setRowValues`,
  `setSheetData`, `fromJSON`, and `JsStreamWriter` (`writeRow`, `writeRows`,
  `writeRowWithStyle`) accept these input types; `iso` is optional and ignored
  on write (`fromJSON` still requires an explicit `iso` to be `null`,
  `undefined`, or a string of at most 64 UTF-8 bytes). The output type
  `DateValue` keeps `iso: string | null`, and `JsStreamWriter` now accepts
  `iso: null` directly (1.0.1 rejected an explicit `null` in `JsStreamWriter`).

```typescript
wb.setCellValue('Sheet1', 'A1', { type: 'date', serial: 45000 });
```

Check code that tested `'iso' in value`, `Object.hasOwn(value, 'iso')`, or
deep-equal snapshots against native date objects without `iso: null`; check
`value.iso !== null` instead.

### Arguments and errors

- For covered option, limit, and cell-value objects, `Workbook` methods
  copy own string-keyed properties into the native payload before passing
  them to native code; properties inherited from a prototype (including
  class getters) are not copied into the native payload. Copying runs the
  getters for own properties it copies before the native call. `fromJSON`
  validates cell data separately and rejects own accessors on fields it
  reads, such as a date's `serial`, without invoking them. In cell-write
  validation (used by `setCellValue`, `setCellValues`, `setRowValues`, and
  `setSheetData`), `value.type` is still read on the original cell-value
  object before the own-property check, so an inherited `type` getter can
  run and throw before the native call (`setCellValues` also reads each
  entry's `cell` and `value` through normal lookup). The standalone
  `SheetData` constructor reads `maxPositionalCells` through normal
  JavaScript property lookup.
- A cell-value object whose `type` field does not match its other fields
  throws.
- Buffer arguments (`openBuffer*`, `addImage`, `setSheetDataBuffer`) are read
  after every other argument. A getter that detaches or shrinks the Buffer's
  memory makes the call see the Buffer as it is afterwards.
- A password that contains an unpaired UTF-16 surrogate throws.
- Values that error messages repeat, such as a sheet name or cell text, are
  shortened to their first 64 characters, with control characters escaped.
  Rust and Node.js produce the same text.
- An internal Rust panic throws a JavaScript error instead of ending the
  process. Discard the instance afterwards; see
  [Known Limitations](./known-limitations.md#a-native-panic-becomes-a-javascript-error-and-the-instance-must-be-discarded).

Pass options as plain object literals, and tell errors apart by their type or
code rather than by comparing the full message.

## Rust API

These structs have new public fields:

- `OpenLimits::parsed_element_bytes`
- `FormulaLimits::per_formula_read_bytes`, `per_formula_output_bytes`, and
  `operation_read_bytes`
- `OpenOptions::require_authenticated_encryption` (with the `encryption`
  feature)
- `OpenOptions::trust`
- `sheetkit_xml::pivot_cache::SharedItems`: `contains_mixed_types`,
  `contains_integer`, `min_value`, and `max_value`
- `sheetkit_xml::pivot_table::PivotTableDefinition`: `data_caption`

An exhaustive struct literal written for 1.0.1 for any of these structs no
longer compiles.
For `OpenLimits`, `FormulaLimits`, and `OpenOptions`, build from the
defaults instead:

```rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_input_bytes: 8 * 1024 * 1024,
    ..FormulaLimits::secure_default()
};
```

`SharedItems` and `PivotTableDefinition` do not implement `Default`, so
struct literals that construct them must supply the new `Option` fields
explicitly (for example `None`).

If you depend on `sheetkit-zip` directly, enable its `aes-crypto` feature for
AES-encrypted ZIP entries; `aes-crypto` is no longer a default feature. Upstream
advisories against zip 2.4.2 cover code that releases after 1.1.0 remove: the
extraction methods (`ZipArchive::extract`,
`ZipArchive::extract_unwrapped_root_dir`, `ZipStreamReader::extract`), which
1.1.0 compiled only with the `extract` feature, the feature itself, and
`sheetkit_zip::unstable::stream` (`ZipStreamReader` and its visitor), which
1.1.0 provided without a feature.
`sheetkit_zip::read::Config` adds `max_central_directory_size: Option<u64>`
and, after 1.1.0, `enforce_header_consistency: bool`; add the fields or use
`..Config::default()` in exhaustive literals.

New public items:

- `Trust` (`Untrusted`, `Trusted`), `OpenOptions::trust` and the builder
  method of the same name, `Workbook::trust`, `Workbook::set_trust`, and the
  `Workbook::default_*_limits` methods. See [Trust Levels](./trust-levels.md).
- `for_trust(Trust)` on `OpenLimits`, `CryptLimits`, `VbaLimits`,
  `SaveLimits`, `StreamLimits`, `TraversalLimits`, and `FormulaLimits`,
  which returns the defaults of a trust level, and
  `TraversalLimits::new_for(trust, max_rows, max_columns, max_cells, max_output_bytes)`.
- `ResourceLimitError::suggests_trust`.
- `serialize_csv_with_limit`, which serializes CSV under a limit you choose.
- `Workbook::set_sheet_data_buffer`, which writes a raw row buffer into a
  sheet under the workbook's limits, as `setSheetDataBuffer` does in Node.js.
- `CellArea`, `OccupiedCells`, and the provided method
  `CellDataProvider::occupied_cells` in `sheetkit_core::formula`. Existing
  `CellDataProvider` implementations compile unchanged; see
  [Custom cell data providers](../api-reference/advanced.md#custom-cell-data-providers).

Dates use [jiff](https://docs.rs/jiff) instead of chrono. `date_to_serial`,
`datetime_to_serial`, `serial_to_date`, and `serial_to_datetime` in
`sheetkit_core::cell` (re-exported by `sheetkit` and `sheetkit::cell`) take
and return
`jiff::civil::Date` and `jiff::civil::DateTime` instead of `chrono::NaiveDate`
and `chrono::NaiveDateTime`. `CellValue` implements `From<jiff::civil::Date>`
and `From<jiff::civil::DateTime>` in place of the chrono conversions. `jiff`'s
`serde` feature is enabled in `sheetkit-core`, so returned values remain
serde-serializable. Add `jiff = "1.0"` to your dependencies and build dates
with jiff:

```rust
// 1.0
use chrono::NaiveDate;
let date = NaiveDate::from_ymd_opt(2025, 1, 15).unwrap();
wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;

// 1.1
let date = jiff::civil::date(2025, 1, 15);
wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;
```

Outside the public Rust date API, system-clock formulas (`TODAY()` and
`NOW()`), and threaded-comment timestamps below, the `chrono`-to-`jiff`
migration retains the prior date conversion and formatting rules and the
supported date text forms. Other 1.1 formula, number-format, and validation
changes on this page still apply (including
[Date cells and cached formula dates](#date-cells-and-cached-formula-dates),
[`DATE` before serial 0](#date-before-serial-0), and
[Date values and input types](#date-values-and-input-types)). Differences
introduced by the migration:

- **Public Rust date range (`-9999..=9999`).** `jiff::civil::Date` and
  `jiff::civil::DateTime` cover years `-9999` through `9999`, so
  `date_to_serial`, `datetime_to_serial`, and `CellValue::from` can no longer
  be given dates outside that range (1.0.1's `chrono` types allowed
  `-262143` through `262142`). On output, `serial_to_date` and
  `serial_to_datetime` return `None` when `floor(serial) >= 2958466` (after
  `9999-12-31`; 1.0.1 converted dates through `262142-12-31`). `2958465.5`
  still converts to `9999-12-31` / `9999-12-31T12:00:00`. For every
  representable value, results are unchanged (including `None` for non-finite
  values, serials below 1, and in `serial_to_datetime` fractional times that
  round to 24:00:00).
- **`TODAY()` and `NOW()` clock and time zone.** Both functions read the
  local time zone through `jiff::tz::TimeZone::system()`, which first reuses
  a cached successful lookup for up to five minutes. On a cache miss, it
  checks `TZ` when set (including on Windows) before the platform setting,
  and Jiff resolves zone names in its selected time-zone database, which may
  be bundled. Set `TZ` before starting the process to avoid reusing a
  previously cached zone. A set `TZ` it cannot resolve or a failed platform
  lookup is not cached and yields `Etc/Unknown`, which behaves like UTC. In
  unusual configurations this can resolve differently from 1.0.1:
  Windows now honors `TZ`, and an invalid `TZ` yields `Etc/Unknown` (UTC)
  where 1.0.1's `chrono` on Unix tried the host zone first and defaulted to
  UTC only if that also failed. On Windows, jiff maps the Windows time-zone
  key to an IANA zone; behavior with Windows' automatic daylight-saving
  adjustment disabled has not been verified. Clock readings before 1970 or
  outside jiff's range (`-009999-01-02T01:59:59Z` through
  `9999-12-30T22:00:00.999999999Z`) no longer cause a panic (1.0.1 panicked
  for clocks before 1970); out-of-range clocks make `TODAY()` and `NOW()`
  return `#NUM!`.
- **Threaded-comment timestamps.** Clock readings before 1970 or outside
  jiff's range (`-009999-01-02T01:59:59Z` through
  `9999-12-30T22:00:00.999999999Z`) no longer cause a panic (1.0.1 panicked
  for clocks before 1970). Instants outside jiff's range are clamped to the
  nearer end (`-9999-01-02T01:59:59.00` or `9999-12-30T22:00:00.99`), and the
  timestamp format is unchanged.

## CSV and CLI output

### CSV quoting

The default CSV formula policy (spreadsheet-safe) also quotes fields that
contain `;` or TAB, in Rust, the CLI, and Node.js, so spreadsheets that use
`;` as the list separator do not split them. With a delimiter other than a
comma, Node.js also quotes fields that contain `,`. Use
`CsvFormulaPolicy::RawExchange` / `formulaPolicy: 'raw-exchange'` for the 1.0
quoting. It also turns off formula neutralization, so use it only for trusted
data.

### Large integers

Integer-valued numbers with magnitude at or above 2^53 (positive or negative)
are formatted using `f64` display in Rust CSV, the CLI's human-readable
output, and SVG output instead of a saturating `i64` cast, avoiding `i64`
saturation for values outside the `i64` range (1.0 printed
`9223372036854775807` or `-9223372036854775808` for values outside `i64`).
CLI JSON already serialized finite numbers as `f64`. Because cell numbers are
stored as `f64`, integer precision beyond 53 bits cannot be recovered.

### Terminal output

- `read -f csv` keeps a 64 MiB raw CSV output cap even when piped or run with
  `--trusted`. When stdout is a terminal, it also escapes terminal control
  characters, bidirectional controls, and selected invisible format characters
  (ZWNJ and ZWJ remain literal) and enforces a separate 64 MiB cap on the
  escaped output. CSV written to a pipe or file is not escaped, and
  `convert --trusted` lifts the CSV output cap.
- Human-readable output and `-f json` output escape bidirectional controls and
  selected invisible format characters wherever the output goes; ZWNJ and ZWJ
  remain literal. JSON writes them as `\uXXXX` escapes, so it still parses to
  the same values. See
  [CLI](./cli.md#read).

This affects scripts that compare CLI output byte for byte. Read CSV through a
pipe or file when you need the original bytes, and compare parsed values for
JSON.

## New options and limits

Node.js checks that every option and limit value is a finite, non-negative
safe integer. Rust checks the ceilings, and a value above a ceiling fails with
a resource-limit error.

### Opening

| Rust | Node.js | Untrusted default | Untrusted ceiling |
| --- | --- | --- | --- |
| `OpenLimits::parsed_element_bytes`, `OpenOptions::max_parsed_element_bytes` | `maxParsedElementBytes` | 1 GiB | 4 GiB |

During one open or one lazy sheet load, this limit charges the fixed size of
each retained list element parsed from XML, such as shared strings, styles,
and relationships, excluding its heap-owned data and allocation overhead.
Worksheet rows and cells are not counted. Exceeding it fails with a
resource-limit error of category `xml` and dimension `retained_bytes`. 1.0
had no such bound. On a 64-bit build, 8,388,608 plain shared-string items
charge about 604 MB to this budget; that is not total memory use. The value
must be at least 1 byte (and a positive safe integer in Node.js). Trusted
opens lift the default limits. A parsed-element limit different from the 1 GiB
untrusted default remains in effect and may exceed 4 GiB. The central-directory
cap remains in effect when the archive-entry limit is finite.

The other open defaults are unchanged from 1.0: 128 MiB input, 4,096 entries,
256 MiB per entry and per XML part, 512 MiB in total, and a compression ratio
of 100. Node.js can now set each of them; see
[New Node.js open options](#new-node-js-open-options). These limits cannot be
configured: 4,194,304 buffered XML events while skipping list content (lifted
for trusted workbooks), the 65,557-byte search window for the ZIP end record,
and the XML structure limits in [XML structure limits](#xml-structure-limits).
Trusted opens lift the default open limits; non-default explicit limits (and
`maxZipEntries` / `max_zip_entries` and `maxUnzipSize` / `max_unzip_size`)
remain in effect; see [Trust levels](#trust-levels).

### Formula evaluation

`FormulaLimits` applies to `calculateAll`, `evaluateFormula`,
`setCellFormula`, and `fillFormula` in Node.js, and to `calculate_all_with_limits`,
`evaluate_formula_with_limits`, `set_cell_formula_with_limits`, and
`fill_formula_with_limits` in Rust. Node.js names are the camelCase form of the
Rust names (`per_formula_read_bytes` is `perFormulaReadBytes`). Fields named
`per_formula_*` apply to one formula, and fields named `operation_*` add up
over one operation.

The defaults admit heavy workbooks: 1,000,000 formulas of up to about 16 nodes
each, 10,000 `SUMIF` formulas over 10,000-row ranges, `VLOOKUP`, `COUNTIF`,
and `INDEX`/`MATCH` over thousands of rows, and `fill_formula` of a 30-byte
formula down 200,000 rows.

| Field | 1.1 untrusted default | 1.0 default | Untrusted ceiling | Bounds |
| --- | --- | --- | --- | --- |
| `per_formula_input_bytes` | 32,768 | same | 65,536 | Text of one formula |
| `per_formula_nesting_depth` | 64 | same | 128 | Nesting in one formula; Excel allows 64 |
| `per_formula_binary_chain_depth` | 512 | same | 4,096 | Chained binary operators in one formula |
| `per_formula_tokens` | 16,384 | same | 65,536 | Tokens in one formula |
| `per_formula_ast_nodes` | 16,384 | same | 32,768 | Parsed nodes in one formula |
| `per_formula_read_bytes` | 256 MiB | new | 4 GiB | Memory one formula holds in values copied from the cells it reads |
| `per_formula_output_bytes` | 1 MiB | new | 64 MiB | Largest single text value a formula may build |
| `operation_input_bytes` | 256 MiB | 4 MiB | 4 GiB | Formula text scanned |
| `operation_tokens` | 268,435,456 | 1,048,576 | 4,294,967,296 | Tokens scanned |
| `operation_ast_nodes` | 16,777,216 | 1,048,576 | 67,108,864 | Parsed nodes kept during one calculation |
| `operation_range_cells` | 268,435,456 | 131,072 | 4,294,967,296 | Range cells visited |
| `operation_dependency_edges` | 67,108,864 | 524,288 | 1,073,741,824 | References between formula cells |
| `operation_ready_queue_ops` | 8,388,608 | 524,288 | 33,554,432 | Ordering work, two per formula |
| `operation_evaluation_steps` | 67,108,864 | 1,048,576 | 1,073,741,824 | Evaluation steps |
| `operation_match_work` | 4,294,967,296 | 1,048,576 | 68,719,476,736 | Wildcard and criteria matching |
| `operation_output_bytes` | 1 GiB | 16 MiB | 16 GiB | All text produced, including intermediate values and formula-editing output |
| `operation_read_bytes` | 4 GiB | new | 64 GiB | All cell text copied while evaluating |

Notes on the table:

- `per_formula_output_bytes` fits Excel's largest cell, 32,767 characters,
  about ten times over. With default untrusted formula limits, a formula that
  produces one text value larger than 1 MiB fails. Trusted workbooks have no
  default per-formula text-output cap.
- `operation_dependency_edges` no longer counts an ordinary range over value
  cells once per cell, so running totals no longer grow quadratically.
- `operation_ready_queue_ops` is checked before any formula is parsed, so one
  calculation holds at most 4,194,304 formulas at the default.
- The untrusted `per_formula_*` ceilings are unchanged. Every untrusted
  `operation_*` ceiling is higher than in 1.0, so values that 1.0 rejected may
  now be accepted. On trusted workbooks, only the stack-bound ceilings
  (`per_formula_nesting_depth` 128 and `per_formula_binary_chain_depth` 4,096)
  are enforced.

Exceeding a limit raises a resource-limit error that carries the category,
dimension, limit, observed value, and stage. The new fields report these
dimensions: `per_formula_read_bytes` reports `retained_bytes`, and
`per_formula_output_bytes` and `operation_read_bytes` report `output_bytes`.
Too many formulas reports `operation_count` before any formula is parsed.

The table lists the defaults of untrusted workbooks. Trusted workbooks,
including every new workbook, raise nesting to 128, binary chains to 4,096,
tokens to 65,536, and syntax-tree nodes to 32,768 per formula, keep
`per_formula_input_bytes` at 32,768, and lift every other field. The methods
without explicit limits use the workbook's defaults; 1.0 always used the
secure defaults.

### Other limits

These limits are new in 1.1. Except for `SheetData` positional arrays
(configurable via `new SheetData(buffer, { maxPositionalCells })`), they
cannot be configured. Those marked "untrusted only" are lifted for trusted
workbooks.

- Picture, comment, threaded-comment, and conditional-format getters cap
  repeated payload copies at 256 MiB per call (untrusted only).
- A value whose number-format code is longer than 4,096 bytes is formatted as
  `General`.
- Style tables scanned by `addStyle` and `setConditionalFormat` hold at most
  130,860 entries (untrusted only).
- Hyperlink targets and display text are limited to 2,084 UTF-16 code units,
  tooltips to 255.
- `SheetData` positional arrays hold at most 10,000,000 slots or four per
  occupied cell, whichever is larger by default (configurable via
  `maxPositionalCells`; `Workbook`'s `toJSON`, `toCSV`, and `toHTML` pass
  `Infinity` on trusted workbooks).
- CLI CSV output to a terminal is limited to 64 MiB after escaping.
- Error messages repeat at most 64 characters of a value.

## Opt-in features

These features are new in 1.1 and change nothing unless you enable them.

| Feature | Rust | Node.js |
| --- | --- | --- |
| Treat formula objects in JSON as text or reject them | none | `fromJSON(..., { formulas: 'text' })` or `'reject'` |
| Allow only listed hyperlink schemes | `HyperlinkPolicy::check` | `setCellHyperlink(..., { allowedSchemes })` |
| Refuse unauthenticated (Standard) encryption | `OpenOptions::require_authenticated_encryption` | `requireAuthenticatedEncryption: true` |
| Refuse symbolic links on save | `SaveSymlinkPolicy::Refuse` | `followSymlinks: false` |
| Store repeated strings once in v2 buffers | `TraversalOptions::with_string_references(true)` | `stringReferences: true` |
| Release a stream writer's temporary file early | drop the `StreamWriter` | `close()` or `using` |

Details are in [Data Features](../api-reference/data-features.md) (JSON and
hyperlinks), [Advanced](../api-reference/advanced.md#file-encryption)
(encryption and `StreamWriter`), and [Workbook](../api-reference/workbook.md)
(saves and buffers).

## Untrusted input

The 1.1 formula defaults favor large legitimate workbooks. With them,
`calculateAll` on a hostile file can use roughly 5 GB of extra memory and tens
of seconds of CPU before a limit stops it. Services that evaluate formulas in
untrusted files on machines with little memory should pass lower limits.

These defaults apply to opened files, which default to untrusted unless you
open them as trusted (or raise trust later with `set_trust` /
`setTrust('trusted')`). New workbooks created with `Workbook::new()` or
`new Workbook()` are trusted and lift most quantity limits, so pass explicit
operation limits when building one from untrusted data.

The 1.0 defaults (the "1.0 default" column above) form a conservative profile.
They also reject many ordinary workbooks, so test them with your own files.
The three fields that 1.1 adds keep their defaults unless you set them.

```rust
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
```

```typescript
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
```

The open limits can be lowered the same way, for example
`maxOuterInputBytes` and `maxParsedElementBytes`. For other untrusted data,
use the opt-in features above: `formulas: 'reject'` for JSON, a scheme
allowlist for hyperlinks, `requireAuthenticatedEncryption` for encrypted
files, and `followSymlinks: false` for saves into shared directories.

## Performance

These changes affect how the work grows with the input, not what it returns:

- **Reading worksheets**: rows and cells are read by a direct reader instead
  of quick-xml's serde layer, except in the worksheets listed in
  [Worksheets read through the general path](#worksheets-read-through-the-general-path).
- **Saving worksheets**: rows and cells are written straight into the
  archive, so a save no longer builds the XML of a whole worksheet in memory
  first.
- **Encrypted workbooks**: trusted saves and opens stream the package through
  temporary files instead of holding several copies in memory.

Release builds of 1.1 and 1.0.1, measured on one Apple Silicon Mac, compare
as follows:

- **Opening**: in Rust, reading the package and shared strings of a large
  file takes 0.58 times as long, and reading its worksheets 0.86 times as
  long. In Node.js, opening takes 33% less time at the median over the
  benchmark fixtures. Opening an encrypted file, measured on one file,
  takes 64% less.
- **Saving to a file**: in Rust, saving a generated workbook of 50,000 rows
  and 20 columns takes 0.42 times as long.
- **Memory**: in Rust, the peak memory of a process that opens the large
  file, builds the generated workbook, and saves it to a file five times
  fell from 506 MB to 229 MB.
- **Formula evaluation**: in Node.js, evaluating one formula takes 8% less
  time at the median, and 6% to 11% less across fixtures and runs.
- **Small files**: in Node.js, opening some very small files takes about
  9 to 18 microseconds longer than in 1.0.1, for example 8% to 11% longer
  for `formulas.xlsx`. Files of about 1,000 rows and larger open faster.

These are one machine's measurements, not a guarantee. The full tables and
their caveats are in
[1.1 compared with 1.0.1](../performance.md#v1-1-vs-1-0-1); other
benchmark figures are in [Performance](../performance.md).
