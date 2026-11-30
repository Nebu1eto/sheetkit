# Known Limitations

This page lists known gaps in SheetKit that affect results users can observe. Each entry gives the impact, a workaround where one exists, and its status, such as **Not scheduled** for gaps no current plan addresses or **Behaves as designed** for limits SheetKit keeps on purpose. Formula results that differ from Excel are listed in [Excel Compatibility](./excel-compatibility.md); only the larger formula engine gaps are repeated here.

## Formula engine

### Whole-column references on untrusted workbooks are bounded by area

`SUM(A:A)`, `SUM(1:1)`, and the other whole-column and whole-row forms are evaluated. The formula limits charge each range by its area, so on an untrusted workbook one calculation can read about 256 whole columns and one formula about 8 at the default limits, and a whole-sheet range is rejected. The values read are only the occupied cells.

- **Impact**: a large untrusted workbook that uses many whole-column references fails with a resource-limit error that carries the trust hint.
- **Workaround**: open files from trusted sources as trusted, or pass higher `operation_range_cells` and `per_formula_read_bytes` limits.
- **Status**: Behaves as designed.

### Criteria, lookups, and logical functions on non-blank cells

Blank cells follow Excel (see [Migrating to 1.1](./migration-v1-1.md#blank-cells-in-formulas)). These differences from Excel remain for cells that are not blank:

- Text and wildcard criteria also match numbers, booleans, and errors.
- Numeric criteria compare text cells as text.
- `"<>5"` does not count the text `"5"`.
- Text inside a reference passed to `AND` or `OR` is not ignored.
- Approximate lookups compare values of different types; Excel compares only values of the lookup value's type. They also walk the range in order, which gives Excel's binary-search result only on sorted data.
- `LOOKUP` with a result vector shorter than the match position returns `#N/A`; Excel extends the vector.
- `SUMIFS` and `COUNTIFS` with ranges of different shapes calculate; Excel returns `#VALUE!`.
- `HOUR`, `MINUTE`, and `SECOND` of a number return `#VALUE!`.
- `evaluate_formula` does not evaluate arrays, so `SUM(A1:A3+1)` differs from Excel's evaluation.

These differences were found in the comparison with Microsoft Excel 16.115 for Mac that [Migrating to 1.1](./migration-v1-1.md#blank-cells-in-formulas) describes.

- **Impact**: cached results for such formulas differ from Excel until Excel recalculates the workbook.
- **Workaround**: none in SheetKit.
- **Status**: Not scheduled.

### Custom data providers without `occupied_cells` read every cell

A `CellDataProvider` that does not implement `occupied_cells` is read cell by cell over the whole area of each range. A whole-sheet range then costs 17,179,869,184 calls to `get_cell`. The public helpers `Evaluator::expand_range`, `Evaluator::flatten_args_to_values`, and `functions::collect_criteria_range_values` also build a value for every cell in the area. On systems that overcommit memory, a trusted call to these helpers over a huge area can be killed by the operating system instead of failing with an error.

- **Impact**: such providers and helpers do work for every cell of a range, occupied or not.
- **Workaround**: implement `occupied_cells`; see [Custom cell data providers](../api-reference/advanced.md#custom-cell-data-providers).
- **Status**: Behaves as designed.

### Array constants are not evaluated

Formulas containing array constants, such as `SUM({1,2;3,4})`, return a formula parse error from `evaluate_formula`, and `calculate_all` cannot compute them.

- **Impact**: as above. The formula text is stored and saved unchanged.
- **Workaround**: put the constants in cells and reference the range.
- **Status**: Not scheduled.

### Error arguments and several date and text edge cases

Text functions propagate an error given as their text argument, but an error in a numeric argument such as `LEFT("abc",1/0)` surfaces as an evaluation error rather than an error value. `COUNT` and `SUM` recognise numeric text only in SheetKit's plain number syntax, so `" 3 "`, `"50%"`, `"1,000"`, `"(5)"`, and `"12:00"` are not counted where Excel counts them. `EDATE(1/0,1)` and `YEAR(1/0)` return `#VALUE!` instead of `#DIV/0!`. `NETWORKDAYS`, `WEEKDAY`, and `WEEKNUM` still use calendar arithmetic, so serial 0 is rejected and weekdays before March 1900 differ from Excel. The full list, with Excel's results, is in [Excel Compatibility](./excel-compatibility.md).

- **Impact**: cached values differ from Excel for these inputs until the workbook is recalculated in Excel.
- **Workaround**: none in SheetKit. Avoid these inputs where SheetKit's cached value matters.
- **Status**: Not scheduled.

### `TODAY` and `NOW` time-zone caching, fallback to UTC, and untested Windows DST setting

`TODAY()` and `NOW()` read the local time zone through `jiff::tz::TimeZone::system()`, which first reuses a cached successful lookup for up to five minutes. On a cache miss, it checks `TZ` when set (including on Windows) before the platform setting. Jiff resolves zone names in its selected time-zone database, which may be bundled. A set `TZ` it cannot resolve or a failed platform lookup is not cached and yields `Etc/Unknown`, which behaves like UTC. On Windows, jiff maps the Windows time-zone key to an IANA zone; behavior with Windows' automatic daylight-saving adjustment disabled has not been verified. Clock readings before 1970 or outside jiff's instant range (`-009999-01-02T01:59:59Z` through `9999-12-30T22:00:00.999999999Z`) no longer cause a panic (1.0.1 panicked for clocks before 1970); out-of-range clocks make `TODAY()` and `NOW()` return `#NUM!`.

- **Impact**: after a successful lookup, changing `TZ` or the system time zone at runtime can take up to five minutes to affect `TODAY()` and `NOW()`. An invalid `TZ` yields `Etc/Unknown` (behaving like UTC) without falling back to the host zone (in 1.0.1, `chrono` on Unix tried the host zone after an invalid `TZ` and defaulted to UTC only if that also failed, and on Windows did not read `TZ`), and a failed platform lookup also behaves like UTC. Windows hosts with automatic daylight-saving adjustment disabled have not been verified.
- **Workaround**: set `TZ` to a valid zone before starting the process to avoid reusing a previously cached zone.
- **Status**: Matches `jiff::tz::TimeZone::system()`; behavior with Windows' automatic daylight-saving adjustment disabled has not been verified.

## Structural edits

### Pivot tables are not updated by row and column insertion or removal

`insert_rows`, `remove_row`, `insert_cols`, and `remove_col` do not change pivot table locations or pivot cache source ranges.

- **Impact**: after an edit above or left of a pivot table or its source data, the pivot table points at the old coordinates.
- **Workaround**: delete the pivot table with `delete_pivot_table` and add it again with `add_pivot_table` after the edit, or refresh it in Excel.
- **Status**: Not scheduled.

### Inserting columns inside a table does not add table columns

`insert_cols` inside a table widens the table range but does not add a `tableColumn` entry. For a two-column table on `E1:F3`, `insert_cols("Sheet1", "F", 1)` leaves the range `E1:G3` with two columns. Excel 16.114 reported "We found a problem with some content" when it opened the result and repaired the file.

- **Impact**: the saved file needs repair in Excel.
- **Workaround**: insert columns outside the table, or delete the table with `delete_table` and add it again with the new column list.
- **Status**: Not scheduled.

### Deleting a shared formula's master cell does not rewrite its dependants

In files written by Excel, a formula filled down or across is often stored once in a master cell and shared by the other cells. When `remove_row` or `remove_col` deletes the master cell, the other cells still refer to the shared formula, and no cell defines it any more.

- **Impact**: the dependent cells lose their formula text when read by SheetKit, and Excel may report the file as needing repair.
- **Workaround**: before the edit, set the dependent cells' formulas explicitly with `set_cell_formula`; SheetKit writes them as ordinary formulas.
- **Status**: Not scheduled.

### The streaming reader does not resolve shared formulas

`open_sheet_reader` (`openSheetReader` in Node.js) reads a cell that shares another cell's formula as its cached value only. Other reads, such as `get_cell_value`, `get_rows`, and `get_cols`, return the shifted formula.

- **Impact**: streamed rows show no formula for cells that share a formula filled down or across in Excel.
- **Workaround**: read those cells with `get_cell_value`, `get_rows`, or `get_cols`.
- **Status**: Not scheduled.

### Positions inside a deleted band move instead of becoming `#REF!`

Frozen panes, selections, drawing anchors (charts, images, shapes), sparkline locations, and internal hyperlink targets that point into deleted rows or columns move to the first row or column after the deleted band. Formulas, by contrast, become `#REF!`.

- **Impact**: an internal hyperlink or a sparkline can end up pointing at a different cell than before the edit.
- **Workaround**: check internal hyperlinks and sparklines that point into the deleted area, and reset them after the edit.
- **Status**: Not scheduled.

### Some chart references are not updated by row and column insertion or removal

`insert_rows`, `remove_row`, `duplicate_row`, `insert_cols`, and `remove_col` shift chart series references: series names, categories, values, X values, Y values, and bubble sizes. They do not update chart title references, multi-level category references, data label ranges, error bar ranges, or Excel 2013 extension references (the `c15` namespace). This applies to charts created with `add_chart` and to charts read from a file.

- **Impact**: after rows or columns are inserted or removed above or to the left of the referenced cells, these references still point at the old cells.
- **Workaround**: correct these references in Excel after the edit.
- **Status**: Not scheduled.

### Deleting the whole category column of a chart writes `#REF!`

When `remove_col` deletes the column that holds all of a series' categories, the series category reference becomes `#REF!`, for example `Sheet1!#REF!`. Excel opens the file and shows the category reference as empty. When the same column is deleted in Excel, Excel removes the categories from the series instead.

- **Impact**: the series keeps an invalid category reference.
- **Workaround**: set the categories again in Excel, or, for a chart created with `add_chart`, delete it with `delete_chart` and add it again without the deleted column.
- **Status**: Not scheduled.

### Deleting a table leaves its totals row content

`delete_table` removes the table definition but leaves the totals row cells, including `SUBTOTAL(…,[Column])` formulas. Opened in Excel 16.114, such a leftover formula showed as `=SUBTOTAL(102,#REF!)`.

- **Impact**: orphaned formulas show `#REF!` in Excel.
- **Workaround**: clear the totals row cells after `delete_table`.
- **Status**: Not scheduled.

## Tables, slicers, and comments

### Calculated column and custom totals formulas cannot be set

`calculatedColumnFormula` and `totalsRowFormula` in existing tables are preserved when the workbook is saved, but `TableConfig` has no fields for them. Because of that, the `custom` totals function is rejected.

- **Impact**: new tables cannot have calculated columns or custom totals formulas.
- **Workaround**: write the formulas into the cells with `set_cell_formula`. Excel does not treat them as calculated columns.
- **Status**: Not scheduled.

### Slicers connected to pivot tables lose their pivot data on save

SheetKit models slicer caches for table slicers only. When a workbook with a slicer connected to a pivot table is opened and saved, the slicer cache is written without its pivot table list and item data.

- **Impact**: the pivot slicer loses its connection and items after a round trip through SheetKit.
- **Workaround**: none. Avoid saving such workbooks with SheetKit, or recreate the slicer in Excel.
- **Status**: Not scheduled.

### Note and thread operations on the same cell are mutually exclusive

Excel stores each threaded comment with a legacy note that holds a `[Threaded comment]` placeholder and keeps either a note or a thread on a cell, never both. SheetKit enforces the same rule: `add_comment` and `remove_comment` on a cell that holds a thread return `InvalidArgument`, and `add_threaded_comment` on a cell that holds an ordinary note returns `InvalidArgument`. Deleting a thread root also deletes its replies, as Excel does.

- **Impact**: code that used to overwrite a note with a thread, or edit the placeholder note directly, now receives an error instead of silently losing the thread in Excel.
- **Workaround**: remove the note before adding a thread; use `delete_threaded_comment` to clear a threaded cell. `get_comments` does not return placeholder notes, so cells with threads can be found with `get_threaded_comments`.
- **Status**: Resolved by design.

## VBA

### VBA source in East Asian codepages is decoded lossily

`get_vba_modules` decodes module source fully for codepages 1252 and 65001 (UTF-8). For codepages 932 (Japanese), 949 (Korean), and 936 (Simplified Chinese), ASCII and CP932 half-width katakana are kept, and other double-byte characters become U+FFFD. A per-module entry in `VbaProject::warnings` reports how many sequences were replaced. Other codepages fall back to lossy UTF-8 decoding with a warning.

- **Impact**: non-ASCII identifiers, strings, and comments in those modules are not readable. The VBA project bytes are preserved unchanged when the workbook is saved.
- **Workaround**: read the raw project with `get_vba_project` and decode it with a codepage-aware tool.
- **Status**: Not scheduled.

## Opening files

### Compression ratio checks start above a size floor

The per-entry compression ratio limit (default 100:1) applies only to ZIP entries that decompress to more than the floor (default 8 MiB). Smaller entries are not ratio checked, though they still count toward the entry and aggregate size limits. Above the floor, the ratio applies to the whole entry. A non-empty entry with zero compressed bytes is always rejected, and a floor of `0` checks every entry.

- **Impact**: a legitimate file with a large, highly repetitive part (more than 8 MiB and above 100:1) is rejected at the defaults.
- **Workaround**: open trusted files as trusted, which lifts the ratio limit. Otherwise raise the floor with `OpenOptions::compression_ratio_floor_bytes` (Node: `compressionRatioFloorBytes`), or raise the ratio with `OpenOptions::max_compression_ratio` (Node: `maxCompressionRatio`), to a larger finite value.
- **Status**: Behaves as designed. No change is scheduled.

### ZIP structure is checked before any part is read

Opening rejects an archive whose central directory is larger than 1 KiB per allowed entry (4 MiB at the untrusted default of 4,096 entries; unlimited on trusted opens unless the archive-entry limit is finite), whose entries share or overlap local header and data bytes, whose declared compressed size reaches past the start of the central directory, or whose local file header disagrees with its central directory entry (name, Unicode Path or AES extra field, encryption, data descriptor or UTF-8 flag, compression method, CRC-32 or sizes, or a second ZIP64 extra field; when both headers set the data descriptor flag, the local header may leave CRC-32 and sizes zero). The last check keeps a tool that reads local headers from naming a part SheetKit reads differently and, unless both headers defer them to a data descriptor, from reading different CRC-32 and sizes. The data descriptor itself is not compared, and local entries that the central directory does not list are not inspected, because SheetKit reads neither. The end-of-central-directory record is searched for only in the last 65,557 bytes of the file, the record plus the longest possible ZIP comment, so a file with more data appended after the archive fails with `Could not find EOCD`. A ZIP64 extra field supplies only the sizes and offset whose 32-bit fields hold `0xFFFFFFFF`, as APPNOTE 4.5.3 specifies, and an entry with more than one ZIP64 extra field is rejected. Every read mode stops an entry as soon as it decompresses to more bytes than the central directory declares. These failures are reported as ZIP errors, not resource-limit errors.

- **Impact**: a conforming ZIP writer gives each entry its own local header and data and stays far below 1 KiB of central-directory metadata per entry, so these checks target malformed or hostile files.
- **Workaround**: raising `max_zip_entries` (Node: `maxZipEntries`) or `limits.archive_entries` in Rust also raises the central-directory size bound, and opening as trusted lifts it unless a finite archive-entry limit is set. The other checks cannot be turned off.
- **Status**: Behaves as designed.

### Auxiliary parts must be UTF-8 and well-formed

Comments, threaded comments, the person list, tables, document properties, pivot tables, slicers, drawings, and charts are decoded as strict UTF-8, the same way worksheets and shared strings are. A part in UTF-16 or another encoding, or one that is not well-formed (for example one with an undeclared entity reference such as `&foo;`), is not read. It is not dropped either: the workbook still opens, and saving writes the part's original bytes back unchanged.

- **Impact**: the operations that need the part return `XmlDeserialize` with a message that starts with the part path, in every read mode. For comments these are `get_comments`, `add_comment`, `remove_comment`, and the form control operations; for threaded comments and the person list, `get_threaded_comments`, `add_threaded_comment`, `delete_threaded_comment`, and `resolve_threaded_comment`; for tables, `get_tables`, `add_table`, `delete_table`, and `add_slicer`. Row and column insertion or removal and sheet deletion fail the same way when they have to update the part. The Node.js methods throw the same error. Getters without an error result (`get_doc_props`, `get_app_props`, `get_custom_property`, `get_persons`, `get_pivot_tables`, and the picture and chart getters) treat the part as absent. `set_doc_props`, `set_app_props`, and `set_custom_property` replace an unreadable properties part with the values they are given.
- **Workaround**: convert the part to UTF-8 with another tool before opening the file with SheetKit.
- **Status**: Not scheduled.

### Markup Compatibility is not interpreted

SheetKit does not process `mc:AlternateContent` or `mc:Ignorable` (ECMA-376 Part 3) in worksheet cell data. Under `sheetData`, `get_rows` skips rows wrapped in `mc:AlternateContent`, the streaming reader returns the rows of every branch, and saving the workbook drops them. A cell value element in a namespace listed in `mc:Ignorable`, which an application that follows Markup Compatibility ignores, is read as the cell value by both readers and is saved as an ordinary value. The Excel-written fixture in the repository uses Markup Compatibility only for ignorable attributes such as `x14ac:dyDescent`, which do not affect cell values and are read normally.

- **Impact**: for a crafted file, SheetKit can report different cell content than Excel shows, and a SheetKit round trip can change what Excel shows.
- **Workaround**: none in SheetKit. Do not rely on SheetKit's view of cell data in untrusted files that use Markup Compatibility inside `sheetData`.
- **Status**: Not scheduled.

### Resolved: prefixed SpreadsheetML namespace

Worksheets, workbook parts, shared strings, and styles whose root uses a prefixed main namespace (for example `<x:worksheet xmlns:x="…">`) open in eager, lazy, and stream read modes, and they read and save correctly. Parts that omit the relationship namespace declaration also open. This is covered by the namespace compatibility regression tests.

### Some worksheets are read through the slower general path

Worksheets in the layout Excel and SheetKit write are read by a direct reader. XML 1.1 worksheets and worksheets that place `conditionalFormatting` before `sheetData` are read through quick-xml's serde deserializer instead, spooling `sheetData` to a temporary file when present. Both paths return the same values and parse errors; the general path also needs a writable temporary directory when it spools `sheetData` (see the next entry).

- **Impact**: these worksheets open more slowly. When such a worksheet has several faults, the error reported can be a different one of them than the direct reader would report first, and the reported `observed` value can also differ for a parsed-element limit error.
- **Workaround**: save the file again in Excel, which writes XML 1.0 in schema order.
- **Status**: Behaves as designed. See [Architecture](../architecture.md#how-worksheets-are-read).

### Some worksheets need a writable temporary directory

The general reader (used for XML 1.1 worksheets and worksheets that place `conditionalFormatting` before `sheetData`) needs a writable system temporary directory when it spools `sheetData`. In 1.0.1, row-limited reads already used a temporary file; ordinary full reads did not use this `sheetData` spool.

- **Impact**: when the temporary directory is missing or not writable, reading such a worksheet fails with an I/O error. Worksheets read by the direct reader are not affected.
- **Workaround**: on Unix, set `TMPDIR` to a writable directory.
- **Status**: Not scheduled.

### Whitespace-only rich-text runs lose their whitespace on save

A rich-text run whose text is only whitespace and that was read without `xml:space="preserve"`, for example from a CDATA section, is saved without that whitespace. After saving and reopening, runs "a", "  ", "b" read back as "ab" instead of "a  b".

- **Impact**: spacing carried by such runs is lost after a save and reopen.
- **Workaround**: none.
- **Status**: Not scheduled.

## Trusted workbooks

### Platform limits still apply

Trusted workbooks have no SheetKit quantity limits, but memory, temporary disk, the 4 GiB offset range of raw row buffers, V8's string and array limits, and Node.js's maximum `Buffer` length still apply. An Agile file with a very large key-derivation iteration count is derived to the end.

- **Impact**: a trusted operation on very large input can fail with an allocation, `RangeError`, or format error instead of a resource-limit error, or take a long time.
- **Workaround**: pass explicit per-call limits where you need a bound; see [Trust Levels](./trust-levels.md#explicit-limits).
- **Status**: Behaves as designed.

### Saves above 4 GiB need a ZIP64 reader

A trusted save writes ZIP64 fields for entries and archives beyond the 4 GiB ZIP32 range.

- **Impact**: tools without ZIP64 support cannot open such files. Microsoft Excel 16.115 for Mac opened a 4.94 GB file saved this way on 2026-11-18; other applications have not been checked. Smaller files are written in ZIP32 form as before.
- **Workaround**: none for files that large.
- **Status**: Behaves as designed.

### Large encrypted workbooks need temporary disk space

Trusted saves and opens of encrypted packages larger than 256 MiB go through temporary files. A save needs free temporary disk of about twice the package size, and an open about the package size. On 2026-11-18, Microsoft Excel 16.115 for Mac opened a 4.94 GB encrypted workbook saved by SheetKit, and its first and last cell values matched what was written; other applications have not been checked.

- **Impact**: a save or open of a large encrypted workbook fails when the temporary directory runs out of space.
- **Workaround**: point the system temporary directory (`TMPDIR` on Unix) at a volume with enough free space.
- **Status**: Behaves as designed.

## Node.js binding

### A native panic becomes a JavaScript error, and the instance must be discarded

Every function, method, getter, and constructor of the Node.js binding catches a Rust panic and throws a JavaScript `Error` with `code: 'GenericFailure'` instead of aborting the process. The async operations (`Workbook.open`, `openBuffer`, `openWithPassword`, `openBufferWithPassword`, `save`, `saveWithPassword`, and `writeBuffer`) reject with a fixed message. Synchronous calls carry the panic message that napi-rs forwards, which can quote text from the input file. A panic is always a SheetKit bug.

- **Impact**: the panic can stop an operation halfway, so the `Workbook`, stream writer, or stream reader it ran on can be left in an inconsistent state. SheetKit does not mark the instance as unusable. A stack overflow, and a panic raised while another panic unwinds (for example in a `Drop` implementation), still abort the process.
- **Workaround**: after an unexpected error from a native call, discard the instance it was called on and do not save it; reopen the source file instead. Do not show the message of such an error to untrusted users as is. Please report the input that caused it.
- **Status**: Behaves as designed. Individual panics are fixed as they are found.

## WebAssembly and browser build

These entries apply to `@sheetkit/browser` and `@sheetkit/wasm`. The [browser guide](./browser.md#differences-from-sheetkit-node) lists every difference from `@sheetkit/node`.

### A trap disables the module instance

WebAssembly cannot catch a Rust panic: the module traps. Exhausting the engine's call stack has the same effect; formula evaluation stops before that point with a resource-limit error in the cases the [next entry](#formula-evaluation-depth-is-capped-on-webassembly) describes. After a trap, the loader refuses every later call on that module instance, including calls on workbooks, stream writers, and stream readers it already created, with an `Error` whose `code` is `'GenericFailure'` and whose message is fixed. The runtime no longer enters the module either: finalizers that garbage collection schedules and other callbacks are skipped. A trap inside such a callback, which no call of yours could catch, disables the instance the same way, and the next call throws. The panic message is printed to `console.error` only when the module was loaded with `debug: true`, because it can quote file content. A panic is always a SheetKit bug.

- **Impact**: one trap ends every workbook held by that module instance, not just the one in use. Unsaved changes in those workbooks are lost.
- **Workaround**: reload the page or worker to get a new module instance, and open the source files again. Run SheetKit in a Web Worker so that only the worker needs a reload. Please report the input that caused the trap.
- **Status**: Behaves as designed. Individual panics are fixed as they are found.

### Formula evaluation depth is capped on WebAssembly

On WebAssembly, recursion runs on the JavaScript engine's own call stack, which a page cannot size and which is small in some environments; module workers in Playwright's WebKit and in Safari had the smallest stacks measured. On every target, the formula parser and the evaluation of operator chains do not recurse, so formulas nested up to the parser's limits and long `1+1+...` chains evaluate. The rest of evaluation still recurses through a few frames: an expression, a function body, an operator node, the right operand of a binary node, and each formula cell read through a reference or a range. On WebAssembly only, each active frame adds a weight measured from its stack use in a Playwright WebKit module worker (8, 12, 10, 9, 9, and 20 in that order), and an evaluation that would pass a total of 2,600 stops with:

```text
resource limit exceeded: operation=formula_calculate category=formula dimension=nesting_depth limit=2600 observed=<n> stage=calculate
```

The error is a `ResourceLimitError` with `code: 'resource_limit_exceeded'`, `limit: 2600n`, and `stage: 'calculate'`; `observed` is the weighted total, not a number of levels. The module stays usable after it. On Node.js and native Rust the ceiling does not apply, and evaluation keeps its depth limit of 1,024.

Function nesting is not reduced: 127 nested calls, the trusted parser limit, evaluate for each of the 90 functions measured. What the ceiling shortens is a chain of formula cells that each refer to the next, evaluated by `evaluateFormula` or by any on-demand evaluation of a formula that reads other formula cells. The measured longest chains, by the formula in each cell:

| Formula in each cell | Links evaluated |
| --- | --- |
| `A2` | 152 |
| `A2:A2` | 92 |
| `A2+1` | 73 |
| `IF(1,A2,0)` | 70 |
| `SUM(A2:A2)` | 65 |
| `COUNTIFS(A2:A2,">0")` | 64 |
| `1+A2` | 58 |
| `1+(A2)` | 48 |

A function wrapped in a binary operator at every level, `F(0+F(...))`, evaluates up to 55 levels. Longer inputs return the error above in a browser and evaluate on Node.js. `calculateAll` is not affected: it evaluates cells in dependency order, and chains of 5,000 and 20,000 cells were measured to use no extra stack.

The margins are measured, not guaranteed. The weights were calibrated on Playwright's WebKit 27.2, where the costliest function measured, nested 127 deep, used about 80% of the module worker's stack in its worst state. A manual check in Safari 27.2 on macOS, and in Mobile Safari 27.2 in the iOS Simulator with the same results, found the calibration carries over: in a Safari module worker `SUM` nested 63 deep needs 12-17% of the stack cold (about 13% on Playwright's WebKit), `COUNTIFS` nested 127 deep 53-57% cold and 76% in its worst warmed-up state, and the costliest admitted input measured, a 152-link chain of plain references evaluated repeatedly, 78%; its use peaks after a few repeated evaluations and falls once the engine has optimized the code. On a page the same inputs need at most about 6%. In that check all 154 stress cases behaved as documented: 78 evaluated, 76 returned the limit error, none trapped, and the module stayed usable. Safari measured only 8 functions at 127 levels and Playwright's WebKit 90; about 60 functions were measured on neither, among them `IRR`, `XIRR`, `RATE`, and most `IM*` and `BESSEL*` functions. Physical iOS devices, Android browsers, and other Safari versions were not measured. A formula that still exhausts the stack traps and disables the module instance as the previous entry describes.

- **Impact**: on WebAssembly, `evaluateFormula` on a long chain of formula cells fails with the resource-limit error where Node.js returns a value. A formula outside the measurements can still exhaust the stack in an environment with a small stack and disable the module.
- **Workaround**: for a long chain, call `calculateAll` and read the cached results with `getCellValue` instead of evaluating the last cell with `evaluateFormula`.
- **Status**: Behaves as designed.

### Asynchronous methods run on the calling thread

The module is single-threaded. `Workbook.open`, `openBuffer`, `openWithPassword`, `openBufferWithPassword`, `save`, `saveWithPassword`, and `writeBuffer` do their work on the calling thread before the returned promise settles. On `@sheetkit/node` they run on a worker thread.

- **Impact**: awaiting these methods on a page's main thread does not keep the page responsive; a large workbook blocks rendering while it opens or saves.
- **Workaround**: run SheetKit in a module Web Worker; see [Running in a Web Worker](./browser.md#running-in-a-web-worker).
- **Status**: Behaves as designed.

### The WebAssembly runtime depends on pre-release packages

`@sheetkit/wasm` depends on `@emnapi/core` and `@emnapi/runtime` at the pre-release version `2.0.0-beta.3`, and on `@napi-rs/wasm-runtime` `1.2.7`. All three are pinned to these exact versions.

- **Impact**: because the versions are exact, fixes in later releases of these packages reach SheetKit users only through a SheetKit release.
- **Workaround**: none.
- **Status**: Not scheduled.

### `fromJSON` does not reject a `Proxy`

On Node.js, `fromJSON` rejects a `Proxy` passed as a row with `JSON import rows must be plain objects`. A browser offers no way to detect a proxy, so the browser build reads the row through the proxy's traps. The other checks on rows, such as the requirement for enumerable data properties, still apply.

- **Impact**: a proxy row whose traps return different values on different reads is imported instead of rejected up front.
- **Workaround**: copy rows from untrusted code into plain objects before the import, for example with `{ ...row }`.
- **Status**: Behaves as designed.

### Memory is capped at 4 GiB

The module works in a WebAssembly linear memory that starts at 64 MiB and grows to at most 4 GiB, or less when `maximumMemoryPages` is set. The memory never shrinks while the module is loaded, and a browser can refuse to grow it before the cap.

- **Impact**: an operation that needs more memory than the module can get traps, which disables the module instance as described above.
- **Workaround**: remove files from the in-memory file system once they are no longer needed, and drop references to workbooks you are done with so that the module can reuse their memory. Reload the module to give memory back to the browser.
- **Status**: Behaves as designed.

## For contributors

### Resolved: `Cargo.lock` is tracked

`Cargo.lock` is committed to the repository, so builds of the same revision use the same dependency versions.
