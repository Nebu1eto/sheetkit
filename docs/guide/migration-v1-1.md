# Migrating to 1.1

SheetKit 1.1 tightens how it reads, writes, and evaluates files that may come
from untrusted sources, and raises several defaults so that large legitimate
workbooks keep working. Most applications upgrade without code changes. This
guide lists every change you can observe from 1.0.x, who it affects, and what
to do. It covers the Rust crates, the `@sheetkit/node` package, and the CLI.

If you are upgrading from 0.5.1, read
[Migrating from 0.5.1 to 1.0](./migration-v1.md) first.

## What to check first

- **Formula limits are much higher.** `calculateAll` and the other formula
  operations accept far larger workbooks by default. If you evaluate formulas
  in files you do not trust, pass lower limits; see
  [Untrusted input](#untrusted-input).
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
of 100. These limits are fixed and cannot be configured: 4,194,304 buffered XML
events while skipping list content, the 65,557-byte search window for the ZIP
end record, and the XML structure limits in
[XML structure limits](#xml-structure-limits).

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

### Other limits

These limits are new in 1.1 and fixed:

- Getters that copy repeated payloads (pictures, comments, conditional
  formats) fail when the repeated copies in one call would exceed 256 MiB.
- A value whose number-format code is longer than 4,096 bytes is formatted as
  `General`.
- Style tables scanned by `addStyle` and `setConditionalFormat` hold at most
  130,860 entries.
- Hyperlink targets and display text are limited to 2,084 UTF-16 code units,
  tooltips to 255.
- `SheetData` positional arrays hold at most 10,000,000 slots or four per
  occupied cell, whichever is larger.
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
