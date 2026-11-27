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
  keep finite limits. Workbooks you create with `Workbook::new()` /
  `new Workbook()` have no quantity limits. Open files from trusted sources
  with `trust: 'trusted'` to lift the limits; see [Trust levels](#trust-levels).
- **Formula limits are much higher.** `calculateAll` and the other formula
  operations accept far larger workbooks by default. If you evaluate formulas
  in files you do not trust, pass lower limits; see
  [Untrusted input](#untrusted-input).
- **Whole-column and whole-row references calculate.** `SUM(A:A)` and
  `SUM(1:1)` now return a value instead of a parse error or `#VALUE!`.
- **Blank cells in formulas follow Excel.** Criteria, lookups, comparisons,
  and ranges used where one value is expected give Excel's results; see
  [Blank cells in formulas](#blank-cells-in-formulas).
- **Invalid cell values fail every read.** A shared-string index outside the
  table or a number cell that is not a finite number now makes `getRows`,
  `toJSON`, `toCSV`, raw buffers, and the row stream reader fail, as
  `getCellValue` already did.
- **Text keeps its whitespace.** Leading and trailing spaces in shared strings,
  comments, inline strings, and formula text are no longer trimmed.
- **Node.js rows keep column positions.** `SheetData` rows, sparse CSV, and
  sparse HTML put each value in its own column and fill gaps with `null`, an
  empty field, or an empty cell.
- **Stream writer styles are checked at save.** A save fails with
  `style not found` while a streamed cell, row, or column uses a style ID that
  does not exist.
- **Hyperlink and conditional format references.** Hyperlink cells accept any
  A1 spelling and are stored in canonical form. Conditional format ranges are
  validated, and whole columns and rows are stored the way Excel stores them.
- **Rust struct literals.** `OpenLimits`, `FormulaLimits`, and `OpenOptions`
  have new public fields. Literals that list every field without
  `..Default::default()` no longer compile.
- **Stricter package checks.** Some malformed ZIP structures, part names, and
  shared parts that 1.0 opened now fail to open.
- **CSV quoting.** Default CSV output also quotes fields that contain `;` or
  TAB. See [CSV and CLI output](#csv-and-cli-output).
- **Saved bytes.** The parts inside a saved file are the same as before, but
  the compressed bytes can differ from 1.0. See
  [Saved archive bytes](#saved-archive-bytes).
- **Charts.** Row and column edits now work in workbooks that contain charts
  read from a file, and saved chart and drawing parts use prefixed root
  elements. See [Charts](#charts).

## Trust levels

Every workbook now has a trust level, `untrusted` or `trusted`. Untrusted
keeps SheetKit's finite default limits. Trusted lifts the quantity limits and
keeps Excel's specification limits, the safety checks, the depth limits, and
every limit you set explicitly. The full list is in
[Trust Levels](./trust-levels.md).

### Defaults

| Workbook | 1.1 trust level | Effect compared with 1.0 |
| --- | --- | --- |
| Opened from a file or buffer | Untrusted | Same limits as 1.0, plus the changes on this page |
| `Workbook::new()` / `new Workbook()` | Trusted | No default quantity limits on saves, formulas, traversal, and outputs |

A new workbook holds only what your application writes, so 1.1 treats it as
trusted. If your application fills a new workbook with data from users, for
example through `fromJSON`, pass explicit limits to the formula, save, and
traversal calls that should stay bounded.

To open a file from a trusted source without SheetKit's quantity limits:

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

Node.js now sets every open limit that Rust's `OpenLimits` has. The seven new
options:

| Node.js | Rust | Untrusted default | Ceiling (untrusted) |
| --- | --- | --- | --- |
| `trust` | `OpenOptions::trust` | `'untrusted'` | n/a |
| `maxEntryDeclaredBytes` | `limits.entry_declared_bytes` | 256 MiB | 1 GiB |
| `maxEntryActualBytes` | `limits.entry_actual_bytes` | 256 MiB | 1 GiB |
| `maxAggregateDeclaredBytes` | `limits.aggregate_declared_bytes` | 512 MiB | 4 GiB |
| `maxAggregateActualBytes` | `limits.aggregate_actual_bytes` | 512 MiB | 4 GiB |
| `maxCompressionRatio` | `limits.compression_ratio` | 100 | 1,000 |
| `maxRetainedPackageBytes` | `limits.retained_package_bytes` | 512 MiB | 2 GiB |

Under `trust: 'trusted'` the six limits default to unlimited and accept any
value of at least 1. `maxUnzipSize` still sets both aggregate limits; when it
is given together with `maxAggregateDeclaredBytes` or
`maxAggregateActualBytes`, `maxUnzipSize` wins. The values are checked like
the other options: `NaN`, infinite, fractional, and negative values throw
`invalid argument: <name> must be a finite non-negative safe integer`, and
zero fails with a resource-limit error.

### Per-call limits start from the workbook

In Node.js, the limit objects passed to formula, save, encrypted save, stream
writer, traversal, raw buffer, and VBA calls now start from the workbook's own
defaults, and the fields you pass replace only those fields. On an untrusted
workbook the fields you leave out keep the untrusted defaults, as before. On a
trusted workbook they are unlimited.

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

Text is kept as the file stores it. Leading and trailing spaces are no longer
trimmed from shared strings without `xml:space="preserve"`, comments, inline
strings, or formula text. Two XML rules still apply when reading: a CRLF line
end in text becomes LF, and a newline or tab written raw inside an attribute
value becomes a space.

This affects files with padded text and code that relied on SheetKit trimming
it. Trim values yourself where you need to.

### Invalid cell values

A cell with an invalid value, either a shared-string index outside the table
or a number cell whose value is not a finite number, now makes every read path
fail with an error: `getRows` / `get_rows`, `toJSON`, `toCSV`,
`getRowsBuffer` and the other raw buffers, `getCellValue`, and the row stream
reader. In 1.0 the bulk readers returned an empty string or `NaN` for such a
cell, while `getCellValue` failed.

This affects files written by faulty tools. Catch the error and fix the file
where it was produced.

### Corrected cell values

Some cells now read as Excel shows them:

- An inline rich-text string reads as its text. 1.0 returned an empty string.
- A boolean cell whose value is `true` reads as `true`. 1.0 read `false`.
- An error-typed cell whose value is not an Excel error code reads as a string.
- An empty `<v></v>` reads as an empty cell in `getCellValue`. 1.0 returned an
  error.
- The row stream reader rejects the same malformed structures as the other
  readers, and an error ends the stream.

Update tests that expected the 1.0 values. The full rules are in
[How stored values are read](../api-reference/cell.md#how-stored-values-are-read).

### `_xHHHH_` escapes

Cell and comment text decodes `_xHHHH_` escapes the way Excel displays them,
so `lit_x0041_` reads as `litA`. SheetKit 1.0 saved a literal sequence such
as `_x0041_` without escaping it, so that text reads differently in 1.1.
SheetKit 1.1 escapes these sequences when it saves (see
[Saved text](#saved-text)). If the original text matters, write it again with
1.1.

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
  default 4,096 entries.
- An entry with two ZIP64 extra fields fails.
- An entry that inflates beyond its declared size fails with a ZIP error. 1.0
  reported a resource-limit error.
- A file made of concatenated archives no longer falls back to the earlier
  archive.

Raising `maxZipEntries` / `max_zip_entries` raises the central-directory bound;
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
need it throw. The document-property, pivot, and picture getters return empty
results instead. Saving writes an unreadable part back unchanged; 1.0 dropped
it. See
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
faults can report a different one of them first. Their `sheetData` is also
spooled to a temporary file, which 1.0 did not do: if the temporary directory
is not writable, reading such a worksheet fails with an I/O error. Set
`TMPDIR` to a writable directory if this happens. Worksheets with
`conditionalFormatting` before a large `sheetData` now open where 1.0 could
fail with `deserializer buffered 4194304 events, limit exceeded`. See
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

- `NaN` and infinite numbers, in cells and in the stream writer;
- error values that are not Excel error codes, such as `#FOO`;
- rich text whose runs together exceed 32,767 bytes of UTF-8;
- a font size of 0 or less;
- negative page margins;
- a shape line width above 1,584 pt;
- `setSheetData` with row or column 0.

Validate such values before writing them, or handle the error.

### Defined names

`setDefinedName` / `set_defined_name` rejects an empty value, a name equal to a
table name, and names that look like R1C1 references. See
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

### Saved text

- Characters that XML cannot carry are saved as `_x0001_`-style escapes in cell
  and comment text and dropped from other fields.
- Literal text such as `_x0041_` is saved as `_x005F_x0041_`, so it reads back
  unchanged.
- A carriage return is saved as `&#13;`.
- A shared string made only of carriage returns, such as `"\r"`, keeps
  `xml:space="preserve"` and survives save and reopen. In 1.0 it read back
  empty.
- The stream writer keeps control characters, escaped, instead of dropping
  them.

SheetKit reads all of these back as the original text.

### Saving through symbolic links

When the destination is a symbolic link, its final target must have the same
workbook extension as the path you pass. A destination that is a directory or
another non-regular file is refused. To refuse symbolic links altogether, pass
`followSymlinks: false` in Node.js or `SaveSymlinkPolicy::Refuse` in Rust. See
[Symbolic links and the destination directory](../api-reference/workbook.md#symbolic-links-and-the-destination-directory).

### Other save changes

- A lazily opened workbook whose source file was rewritten in place fails on
  its next save.
- Duplicate content-type entries are merged.
- An image whose MIME type differs from the default for its extension gets a
  content-type override.
- `deleteChart` keeps a chart part that another drawing still uses.
- Comment and VML parts with invalid names are renamed on save.
- A trusted save that needs ZIP64, such as one with an entry above 4 GiB,
  marks those entries with ZIP version 4.5, which Excel accepts. See
  [Saved archive bytes](#saved-archive-bytes).

### Pivot tables

Pivot tables written by SheetKit now open in Excel without repair (checked
with Microsoft Excel 16.115 for Mac on 2026-11-18). Pivot definitions carry
`dataCaption="Values"`, shared items declare their value types as Excel
does, and every pivot cache record value is an `<x>` index into the field's
shared items instead of a plain number. Tools that read pivot cache records
directly must resolve `<x>` indexes.

### Style table size

`addStyle` / `add_style` and `setConditionalFormat` / `set_conditional_format`
fail with a `cell styles exceeded` error when a style table they scan holds
more than 130,860 entries. The tables are listed in
[Style](../api-reference/style.md).

### ZIP timestamps

Every ZIP entry carries the modification time 1980-01-01 00:00. Default builds
already did this. Builds that enabled the `time` feature of the `zip` crate no
longer write the current time, so saving the same workbook twice gives
identical bytes.

### Saved archive bytes

Worksheet rows and cells are now written by a direct writer that streams them
into the archive. Its output is byte for byte what the previous serializer
produced, so the parts inside a saved file decompress to the same bytes as
before (apart from the text changes in [Saved text](#saved-text)), and saving
the same workbook twice still gives identical files.

The compressed bytes can still differ from 1.0. SheetKit compresses through
the `flate2` crate, whose deflate backend depends on the features enabled
anywhere in your application's dependency graph: its default Rust backend, or
`zlib-rs` when another dependency turns it on. `zlib-rs` output depends on
how the input is split into writes, and the direct writer splits it
differently from 1.0. Either way the result is valid deflate data that
decompresses to the same parts. If you compare saved files byte for byte,
compare the decompressed parts instead.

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
with an unprefixed `wsDr` root, both in no namespace. Microsoft Excel 16.115
for Mac refused such files. 1.1 writes `c:chartSpace` and `xdr:wsDr` in
their namespaces. On 2026-11-18, Excel 16.115 for Mac opened column, line,
pie, scatter, and combo charts saved by 1.1 and reported the series formulas
SheetKit wrote, including after SheetKit reopened the file and inserted rows
and columns.

SheetKit reads both root forms, so files saved by 1.0 still open. Tools that
find these parts by matching the text `<chartSpace` or `<wsDr` must also
match the prefixed roots. Because the 1.0 roots are in no namespace, an XML
parser finds both forms only when it compares the root's local name, not its
namespace.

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

Formulas now treat blank cells the way Excel does. Each row below was checked
against Microsoft Excel 16.115 for Mac on 2026-11-17, and in every row 1.1
gives Excel's result. The "Before" column shows what a SheetKit development
build returned just before this change; it was not rechecked against a 1.0.x
release.

| Formula | Cells | Before | 1.1 and Excel |
| --- | --- | --- | --- |
| `COUNTIF(r,"*")`, `COUNTIF(r,"<b")` | `r` is blank | 1, 1 | 0, 0 |
| `COUNTIF(r,"<>5")` | `r` is blank | 0 | 1 |
| `COUNTIF(r,"")`, `COUNTIF(r,"=")`, `COUNTIF(r,"<>")` | `r` holds a formula that returns `""` | 0, 1, 0 | 1, 0, 1 |
| `COUNTIF(r,"<=")` | `r` is blank | 1 | 0 |
| `COUNTIF(A1:A30,ZZ1)` | `ZZ1` blank, one 0 in the range | 16 | 1 |
| `COUNTBLANK(A3)` | `A3` holds a formula that returns `""` | 0 | 1 |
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

## Node.js API

### `SheetData` rows

Rows decoded from sparse buffers are positional. `getRow`, `toArray`, and
`rows` return arrays indexed by column, with `null` for empty cells. 1.0
returned only the occupied values, packed together.

```typescript
// Row 1 has values in A1 and C1; the sheet's first column is A.
const sheet = new SheetData(wb.getRowsBuffer('Sheet1'));
sheet.getRow(1);
// 1.0: ['a', 'c']
// 1.1: ['a', null, 'c']
```

`toArray()` and `rows()` throw a resource-limit error when the result would
hold more than 10,000,000 slots and more than four slots per occupied cell.
Code that read values by array position must now read them by column. For
sheets with a few distant cells, use `occupiedRows()`.

### CSV and HTML

`toCSV` and `toHTML` keep column positions on sparse sheets. CSV writes an
empty field for each empty column, and HTML uses empty cells.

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
decoders from SheetKit 1.0 reject version 3. SheetKit's own readers
(`getRows`, `getRowsIterator`, `toJSON`, `toCSV`, `toHTML`) use references
internally; this does not change what they return.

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

### Arguments and errors

- Option, limit, and cell-value objects are read from their own properties
  only. Properties inherited from a prototype, including class getters, are
  ignored, so polluting `Object.prototype` cannot set an option.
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

A struct literal that lists every field without `..Default::default()` no
longer compiles. Build from the defaults instead:

```rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_input_bytes: 8 * 1024 * 1024,
    ..FormulaLimits::secure_default()
};
```

If you depend on `sheetkit-zip` directly, enable its `extract` feature to use
`ZipArchive::extract`, and its `aes-crypto` feature for AES-encrypted ZIP
entries; `aes-crypto` is no longer a default feature.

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
`sheetkit_core::cell` (re-exported by `sheetkit`) take and return
`jiff::civil::Date` and `jiff::civil::DateTime` instead of `chrono::NaiveDate`
and `chrono::NaiveDateTime`. `CellValue` implements `From<jiff::civil::Date>`
and `From<jiff::civil::DateTime>` in place of the chrono conversions. Add
`jiff = "1.0"` to your dependencies and build dates with jiff:

```rust
// 1.0
use chrono::NaiveDate;
let date = NaiveDate::from_ymd_opt(2025, 1, 15).unwrap();
wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;

// 1.1
let date = jiff::civil::date(2025, 1, 15);
wb.set_cell_value("Sheet1", "A1", CellValue::from(date))?;
```

jiff represents years up to 9999, which changes these results:

- `serial_to_date` and `serial_to_datetime` return `None` for serials after
  2958465 (9999-12-31). A date cell with such a serial displays and saves as
  the number, and in Node.js its `iso` field is `null`.
- A `t="d"` cell value with a year after 9999 is an invalid cell value, and
  `DATEVALUE` returns `#VALUE!` for text with a year after 9999.
- `DATE` returns `#NUM!` for a result before -9999-01-01 instead of a
  negative serial.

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

Integers at or above 2^53 are displayed with all their digits in CSV, CLI, and
SVG output. 1.0 printed `9223372036854775807` for any value beyond the `i64`
range.

### Terminal output

- When stdout is a terminal, `read -f csv` escapes control characters and
  invisible formatting characters, and the escaped CSV stops with an error
  after 64 MiB. CSV written to a pipe or file is unchanged.
- Human-readable output and `-f json` output escape bidirectional and
  invisible formatting characters wherever the output goes. JSON writes them
  as `\uXXXX` escapes, so it still parses to the same values. See
  [CLI](./cli.md#read).

This affects scripts that compare CLI output byte for byte. Read CSV through a
pipe or file when you need the original bytes, and compare parsed values for
JSON.

## New options and limits

Node.js checks that every option and limit value is a finite, non-negative
safe integer. Rust checks the ceilings, and a value above a ceiling fails with
a resource-limit error.

### Opening

| Rust | Node.js | Default | Ceiling |
| --- | --- | --- | --- |
| `OpenLimits::parsed_element_bytes`, `OpenOptions::max_parsed_element_bytes` | `maxParsedElementBytes` | 1 GiB | 4 GiB |

This limit bounds the memory of list elements parsed from XML, such as shared
strings, styles, and relationships, during one open or one lazy sheet load.
Worksheet rows and cells are not counted. Exceeding it fails with a
resource-limit error of category `xml` and dimension `retained_bytes`. 1.0
had no such bound. A sheet with 1,048,576 rows and 8 columns of unique text,
about 8.4 million shared strings, uses about 604 MB of it. The value must be
at least 1 byte.

The other open defaults are unchanged from 1.0: 128 MiB input, 4,096 entries,
256 MiB per entry and per XML part, 512 MiB in total, and a compression ratio
of 100. Node.js can now set each of them; see
[New Node.js open options](#new-node-js-open-options). These limits cannot be
configured: 4,194,304 buffered XML events while skipping list content (lifted
for trusted workbooks), the 65,557-byte search window for the ZIP end record,
and the XML structure limits in [XML structure limits](#xml-structure-limits).
Trusted workbooks lift every configurable open limit; see
[Trust levels](#trust-levels).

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

| Field | 1.1 default | 1.0 default | Ceiling | Bounds |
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
  about ten times over. A formula that builds one text value larger than
  1 MiB now fails.
- `operation_dependency_edges` no longer counts an ordinary range over value
  cells once per cell, so running totals no longer grow quadratically.
- `operation_ready_queue_ops` is checked before any formula is parsed, so one
  calculation holds at most 4,194,304 formulas at the default.
- The `per_formula_*` ceilings are unchanged. Every `operation_*` ceiling is
  higher than in 1.0, so values that 1.0 rejected may now be accepted.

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

These limits are new in 1.1 and cannot be configured. Those marked "untrusted
only" are lifted for trusted workbooks.

- Getters that copy repeated payloads (pictures, comments, conditional
  formats) fail when the repeated copies in one call would exceed 256 MiB
  (untrusted only).
- A value whose number-format code is longer than 4,096 bytes is formatted as
  `General`.
- Style tables scanned by `addStyle` and `setConditionalFormat` hold at most
  130,860 entries (untrusted only).
- Hyperlink targets and display text are limited to 2,084 UTF-16 code units,
  tooltips to 255.
- `SheetData` positional arrays hold at most 10,000,000 slots or four per
  occupied cell, whichever is larger (untrusted only).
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

These defaults apply to opened files, which are untrusted unless you open them
as trusted. New workbooks are trusted and have no default limits, so if you
build a workbook from data your users send, pass explicit limits to the
operations that process it.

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
