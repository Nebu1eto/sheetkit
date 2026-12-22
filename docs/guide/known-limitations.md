Known Limitations
=================

This page lists known gaps in SheetKit that affect observable results. Each
entry states the impact, a workaround if one exists, and its status: **Not
scheduled** for gaps with no planned fix, or **Behaves as designed** for
intentional limits. Formula differences from Excel are cataloged in
[Excel Compatibility](./excel-compatibility.md); only broader formula engine
limits appear here.


Formula engine
--------------

### Whole-column references on untrusted workbooks are bounded by area

`SUM(A:A)`, `SUM(1:1)`, and other whole-column or whole-row references evaluate
against occupied cells only, but formula limits charge each range by its full
rectangular area. Each cell in a range counts as 32 bytes toward
`per_formula_read_bytes` (`perFormulaReadBytes`, or 32 MiB per whole column)
and 1 cell toward `operation_range_cells` (`operationRangeCells`, or 1,048,576
cells per whole column). At untrusted defaults, one formula can read about 8
whole columns and one calculation can read about 256; a whole-sheet range is
rejected.

 -  **Impact**: a large untrusted workbook with many whole-column references
    fails with a resource-limit error carrying the trust hint.
 -  **Workaround**: open files from trusted sources as
    [trusted](./trust-levels.md), or raise `operation_range_cells`
    (`operationRangeCells`) and `per_formula_read_bytes`
    (`perFormulaReadBytes`).
 -  **Status**: Behaves as designed.

### Many formulas over large ranges take long to calculate

Every formula reads each occupied cell of its ranges, and SheetKit does not
build an index for lookups. The time grows with the number of formulas times the
number of rows: 10,000 exact `VLOOKUP` formulas over 10,000 rows read about 100
million cells, and twice as many formulas over twice as many rows take about
four times as long.

 -  **Impact**: thousands of lookups or sums over thousands of rows can dominate
    the time of `calculate_all` / `calculateAll`.
 -  **Workaround**: shorten the ranges, or let Excel calculate the workbook.
 -  **Status**: Not scheduled.

### Criteria, lookups, and logical functions on non-blank cells

Blank cells match Excel (see
[Migrating to 1.1](./migration-v1-1.md#blank-cells-in-formulas)). When
comparing against Microsoft Excel 16.115 for Mac, the following differences
remain for non-blank cells:

 -  Text and wildcard criteria also match numbers and booleans.

 -  Numeric criteria compare text cells lexicographically.

 -  `"<>5"` does not count the text `"5"`.

 -  Approximate lookups compare values across different types, whereas Excel
    compares only values matching the lookup value's type. SheetKit also scans
    ranges in order rather than binary searching, so results match Excel only
    on sorted data.

 -  `LOOKUP` returns `#N/A` when the result vector is shorter than the matched
    position; Excel extends the vector.

 -  `SUMIFS` and `COUNTIFS` evaluate even when ranges have mismatched shapes;
    Excel returns `#VALUE!`.

 -  `HOUR`, `MINUTE`, and `SECOND` return `#VALUE!` for a number below 1, that
    is, for a time without a date.

 -  Only `INDEX` over a range passes a range on to the function around it.
    `IF`, `CHOOSE`, `SWITCH`, and `IFERROR` do not, so without a stored result
    `SUM(IF(TRUE,B1:B9))` gives the value of one cell.

 -  `evaluate_formula` does not evaluate array expressions such as
    `SUM(A1:A3+1)`. A range passed where a scalar is expected resolves to its
    first cell rather than evaluating element-wise.

 -  **Impact**: cached results for these formulas differ from Excel until Excel
    recalculates the workbook.

 -  **Workaround**: none in SheetKit. Avoid these patterns when SheetKit's
    cached values matter.

 -  **Status**: Not scheduled.

### Custom data providers without `occupied_cells` read every cell

A `CellDataProvider` that does not implement `occupied_cells` is read cell by
cell over the entire area of each range. A whole-sheet range costs
17,179,869,184 calls to `get_cell`. The public helpers
`Evaluator::expand_range`, `Evaluator::flatten_args_to_values`, and
`functions::collect_criteria_range_values` also build a value for every cell in
the area. On systems that overcommit memory, a trusted call to these helpers
over a huge area can be killed by the operating system instead of failing with
an error.

 -  **Impact**: these providers and helpers process every cell of a range,
    occupied or not.
 -  **Workaround**: implement `occupied_cells`; see
    [Custom cell data providers](../api-reference/formula.md).
 -  **Status**: Behaves as designed.

### Some formulas keep the result stored in the file

`calculate_all` / `calculateAll` does not recalculate a formula that it cannot
evaluate. The formula keeps its stored result, and formulas that refer to it
read that result, also in `evaluate_formula` / `evaluateFormula`. This applies
to a formula that contains or is one of the following:

 -  an unknown function (such as `SUMPRODUCT`) or a defined name, but not the
    error value `#NAME?` written in a formula;
 -  a structured reference (`Sales[Qty]`) or an array constant (`{1,2;3,4}`);
 -  a reference to another workbook (`[1]Sheet1!A1`), to several sheets
    (`Jan:Feb!A1`), or outside the grid;
 -  a data table;
 -  an array formula, unless it fills one cell and every range is a direct
    argument of a function that reads ranges, such as `SUM` or `VLOOKUP`;
 -  an ordinary formula that Excel calculates as an array:
     -  `LOOKUP(2,1/(A1:A9="x"),B1:B9)` and other expressions in place of the
        table of `LOOKUP`, `MATCH`, `VLOOKUP`, `HLOOKUP`, or `INDEX`;
     -  `IRR`, `MODE`, `ROWS`, and `COLUMNS` over an expression;
     -  a range inside parentheses, `IF`, `IFS`, `CHOOSE`, or `SWITCH` that is
        an argument of a function that reads ranges, as in
        `SUM(IF(C1,B1:B9,C1:C9))`.

Without a stored result, the formula gets the error it evaluates to, `#VALUE!`
when it does not parse, or the implicit-intersection value described above.
That result is stored and kept by later calculations. Calling
`evaluate_formula` on formula text that does not parse, such as
`SUM({1,2;3,4})`, returns an error.

 -  **Impact**: a kept result does not follow changed inputs, and SheetKit does
    not report which cells were kept.
 -  **Workaround**: recalculate the workbook in Excel, or replace the formula.
    Array constants can be moved to cells and defined names replaced by their
    ranges.
 -  **Status**: Not scheduled.

### Numeric text and early dates

`COUNT` and `SUM` recognize numeric text only in SheetKit's plain number syntax,
so `" 3 "`, `"50%"`, `"1,000"`, `"(5)"`, and `"12:00"` are not counted where
Excel counts them. `NETWORKDAYS`, `WEEKDAY`, and `WEEKNUM` use calendar
arithmetic, so serial 0 is rejected and weekdays before March 1900 differ from
Excel. The full list with Excel's results is in
[Excel Compatibility](./excel-compatibility.md).

 -  **Impact**: cached values differ from Excel for these inputs until Excel
    recalculates the workbook.
 -  **Workaround**: none in SheetKit. Avoid these inputs when SheetKit's cached
    values matter.
 -  **Status**: Not scheduled.

### `TODAY` and `NOW` time-zone caching and UTC fallback

`TODAY()` and `NOW()` resolve the local time zone through
`jiff::tz::TimeZone::system()`, which caches a successful lookup for up to five
minutes. On a cache miss, jiff checks `TZ` first (including on Windows) before
the platform setting, resolving zone names in its selected time-zone database
(which may be bundled). An unresolvable `TZ` or a failed platform lookup is not
cached and yields `Etc/Unknown` (UTC behavior) without falling back to the host
zone. On Windows, jiff maps Windows time-zone keys to IANA zones; behavior with
Windows' automatic daylight-saving adjustment disabled has not been verified.
System clocks before 1970 or outside jiff's instant range
(`-009999-01-02T01:59:59Z` through `9999-12-30T22:00:00.999999999Z`) cause
`TODAY()` and `NOW()` to return `#NUM!`.

 -  **Impact**: after a successful lookup, changing `TZ` or the system time
    zone at runtime can take up to five minutes to affect `TODAY()` and
    `NOW()`. An invalid `TZ` or failed platform lookup behaves as UTC without
    falling back to the host zone.
 -  **Workaround**: set `TZ` to a valid IANA zone before starting the process
    to avoid reusing a previously cached zone.
 -  **Status**: Behaves as designed.


Structural edits
----------------

### Pivot tables are not updated by row and column edits

`insert_rows`, `remove_rows`, `insert_cols`, `remove_cols`, and the single-row
and single-column forms do not update pivot table locations or pivot cache
source ranges. Renaming a sheet does update the source of its pivot tables, but
after deleting a source sheet the pivot cache keeps the old sheet name.

 -  **Impact**: after an edit above or to the left of a pivot table or its
    source data, the pivot table points at the old coordinates.
 -  **Workaround**: delete the pivot table with `delete_pivot_table` and add it
    again with `add_pivot_table` after the edit, or refresh it in Excel.
 -  **Status**: Not scheduled.

### Inserting columns inside a table does not add table columns

`insert_cols` inside a table widens the table range without adding a
`tableColumn` entry. For a two-column table on `E1:F3`, calling
`insert_cols("Sheet1", "F", 1)` leaves the range `E1:G3` with two `tableColumn`
entries. Excel 16.114 reports content errors and repairs the file on open.

 -  **Impact**: the saved file requires repair in Excel.
 -  **Workaround**: insert columns outside the table, or delete the table with
    `delete_table` and add it again with the updated column list.
 -  **Status**: Not scheduled.

### The streaming reader does not resolve shared formulas

`open_sheet_reader` (`openSheetReader` in Node.js) reads cells that share
another cell's formula as their cached value only. Full-sheet readers such as
`get_cell_value`, `get_rows`, and `get_cols` return the shifted formula.

 -  **Impact**: streamed rows omit formulas for cells that share a formula
    filled down or across in Excel.
 -  **Workaround**: read those cells with `get_cell_value`, `get_rows`, or
    `get_cols`.
 -  **Status**: Not scheduled.

### Positions inside a deleted band move instead of becoming `#REF!`

Frozen panes, selections, the first visible cell of a view, drawing anchors
(charts, images, shapes), and internal hyperlink targets pointing into deleted
rows or columns shift to the first row or column after the deleted band.
Formulas, by contrast, become `#REF!`, and entries that lie only in the band,
such as merges, notes, and sparklines, are removed.

 -  **Impact**: an internal hyperlink can end up pointing at a different cell
    than before the edit.
 -  **Workaround**: inspect internal hyperlinks pointing into the deleted region
    and reset them after the edit.
 -  **Status**: Not scheduled.

### Drawings can change size at the edge of an edit

Drawings follow their stored setting when rows or columns move. A drawing that
moves without resizing keeps the number of rows and columns it covers, not its
size in pixels, so it changes its visible size when the rows or columns at the
new place are larger or smaller. A drawing pushed past the last row or column
stays at the edge and loses the part that does not fit, and undoing the
insertion does not restore it.

 -  **Impact**: the position or size of a chart, image, or shape can differ from
    what Excel would show after the same edit.
 -  **Workaround**: set the position again in Excel.
 -  **Status**: Not scheduled.

### Workbooks opened with `sheet_rows` refuse row and column edits

Inserting, removing, or duplicating rows or columns returns `InvalidArgument` in
a workbook opened with `OpenOptions::sheet_rows` / `sheetRows`, and in a
workbook that holds a sheet from a `StreamWriter`. Other changes load the
complete sheet first and keep all of its rows.

 -  **Impact**: the edit fails and changes nothing.
 -  **Workaround**: open the file without `sheet_rows`, or save the streamed
    sheet and reopen the workbook.
 -  **Status**: Behaves as designed.

### Ranges inside kept extensions do not move

SheetKit keeps extension lists of single rows, cells, and conditional formatting
rules, but does not interpret them. Inserting or removing rows or columns and
renaming a sheet leave the ranges and sheet names inside them unchanged.
Extended conditional formats, extended validations, and sparklines of the sheet
are not affected: SheetKit updates those.

 -  **Impact**: such an extension can refer to the old cells after the edit.
 -  **Workaround**: none.
 -  **Status**: Not scheduled.

### Some chart references are not updated by row and column edits

`insert_rows`, `remove_row`, `duplicate_row`, `insert_cols`, and `remove_col`
shift chart series references (series names, categories, values, X values, Y
values, and bubble sizes). They do not update chart title references,
multi-level category references, data label ranges, error bar ranges, or Excel
2013 extension references (the `c15` namespace). Renaming or deleting a sheet
leaves the same references unchanged. This applies to both charts created with
`add_chart` and charts read from a file. In extended charts, such as treemaps
and waterfall charts, all formulas are updated.

 -  **Impact**: after rows or columns are inserted or removed above or to the
    left of the referenced cells, these references continue pointing at the old
    coordinates.
 -  **Workaround**: update those references in Excel after the edit.
 -  **Status**: Not scheduled.

### Deleting the whole category column of a chart writes `#REF!`

When `remove_col` deletes the column holding all categories of a series, the
series category reference becomes `#REF!` (such as `Sheet1!#REF!`). Excel opens
the file and displays the category reference as empty, whereas deleting the
same column in Excel removes the categories from the series.

 -  **Impact**: the series retains an invalid category reference.
 -  **Workaround**: reset the categories in Excel, or delete the chart with
    `delete_chart` and recreate it without the deleted column.
 -  **Status**: Not scheduled.

### A renamed sheet keeps its old name in a few places

`set_sheet_name` / `setSheetName` updates formulas, names, rules, links,
charts, pivot sources, and form controls. It does not change sheet names in
string literals such as `INDIRECT("Data!A1")`, in shape text linked to a cell,
in links stored as external relationships to `#Sheet!A1`, or in the sheet
titles (`TitlesOfParts`) of `docProps/app.xml`. No sheet operation updates
those titles, so they can also name deleted sheets.

 -  **Impact**: those places still name the old sheet.
 -  **Workaround**: search for the old name after a rename.
 -  **Status**: Not scheduled.

### Deleting a table leaves its totals row content

`delete_table` removes the table definition but leaves the totals row cells
intact, including `SUBTOTAL(…,[Column])` formulas. Opened in Excel 16.114,
those leftover formulas display as `=SUBTOTAL(102,#REF!)`.

 -  **Impact**: orphaned totals formulas evaluate to `#REF!` in Excel.
 -  **Workaround**: clear the totals row cells after calling `delete_table`.
 -  **Status**: Not scheduled.


Charts
------

### Some chart types are written in a form that Excel may show differently

`add_chart` / `addChart` writes these chart types with other elements than the
file format standard (ECMA-376) or the name of the type asks for:

| Chart types                                                     | Written as                                                                                                       |
| --------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------- |
| `scatter`, `scatterSmooth`, `scatterLine`, `bubble`, `bubble3D` | One category axis (`c:catAx`) and one value axis. These charts have numbers on both axes and need two value axes |
| `line3D`                                                        | A `c:line3DChart` with two axis IDs. The standard requires three                                                 |
| `surface`, `surfaceWireframe`                                   | The flat `c:surfaceChart`, the element of a contour chart, instead of `c:surface3DChart`                         |

 -  **Impact**: Excel may repair or reject such a chart, or show it differently,
    for example `surface` as a contour chart. The current output has not been
    checked in Excel.
 -  **Workaround**: use `surface3D` or `surfaceWireframe3D` for a surface in 3D.
    There is none for the other types.
 -  **Status**: Known defect of this version.


Tables, slicers, and comments
-----------------------------

### Calculated column and custom totals formulas cannot be set

Existing `calculatedColumnFormula` and `totalsRowFormula` elements are
preserved on save, but `TableConfig` has no fields to set them. Because of
this, the `custom` totals function is rejected.

 -  **Impact**: new tables cannot define calculated columns or custom totals
    formulas.
 -  **Workaround**: write the formulas into cells directly with
    `set_cell_formula`. Excel treats them as ordinary cell formulas rather than
    calculated columns.
 -  **Status**: Not scheduled.

### Slicers connected to pivot tables are kept but not modeled

SheetKit models slicer caches for table slicers only. The slicer of a pivot
table keeps its original content through a save and through other edits.
`get_slicers` / `getSlicers` lists it with an empty table name.

 -  **Impact**: SheetKit cannot create such a slicer or read its pivot table and
    items.
 -  **Workaround**: create pivot table slicers in Excel.
 -  **Status**: Not scheduled.

### Timelines cannot be edited or deleted

A timeline of an opened file is kept, but no API reads, changes, or deletes it.
`delete_pivot_table` / `deletePivotTable` returns `InvalidArgument` while a
timeline filters only that pivot table, and `delete_sheet` / `deleteSheet`
returns it for a sheet that shows a timeline.

 -  **Impact**: the pivot table or the sheet cannot be deleted.
 -  **Workaround**: remove the timeline in Excel.
 -  **Status**: Not scheduled.

### Persons stay in the file after their comments are deleted

The names, user IDs, and provider IDs of comment authors are stored in a person
list of the workbook. Deleting threaded comments, or the sheet that holds them,
does not remove anyone from that list, and SheetKit has no API to do so.

 -  **Impact**: a saved file can contain names and account identifiers of people
    whose comments are gone.
 -  **Workaround**: copy the data you need into a new workbook before you share
    it.
 -  **Status**: Not scheduled.

### Unreadable note drawings are replaced by default boxes

Excel stores the box of a note in a VML drawing. SheetKit keeps the boxes of
notes that you do not change. When the drawing cannot be parsed, or a box does
not name its cell, an edit of the notes on that sheet gives every note a hidden
box of default size.

 -  **Impact**: size, position, and color of the note boxes on that sheet are
    lost.
 -  **Workaround**: none.
 -  **Status**: Behaves as designed.

### Note and thread operations on the same cell are mutually exclusive

Excel stores each threaded comment alongside a legacy note containing a
`[Threaded comment]` placeholder and allows either a note or a thread on a
cell, never both. SheetKit enforces the same rule: `add_comment` and
`remove_comment` return `InvalidArgument` on a cell with a thread, and
`add_threaded_comment` returns `InvalidArgument` on a cell with a note.
Deleting a thread root also deletes its replies.

 -  **Impact**: code that previously overwrote a note with a thread or edited
    the placeholder note directly receives an error instead of silently losing
    the thread in Excel.
 -  **Workaround**: remove the note before adding a thread, and use
    `delete_threaded_comment` to clear a threaded cell. `get_comments` omits
    placeholder notes, so find threaded cells with `get_threaded_comments`.
 -  **Status**: Behaves as designed.


Sheets
------

### Chart, dialog, and macro sheets are read-only

A workbook with a chart sheet, a dialog sheet, or an Excel 4 macro sheet opens,
and saving copies that sheet unchanged. `sheet_names` / `sheetNames` lists it,
and it can be renamed, hidden, and activated. Every operation on its content,
and deleting or copying it, returns `InvalidArgument` with
`sheet '<name>' is a chart sheet and cannot be read or edited`. No API reports
the kind of a sheet.

 -  **Impact**: code that reads every listed sheet fails on such files.
 -  **Workaround**: handle that error in the loop.
 -  **Status**: Not scheduled.

### Some sheets cannot be copied

`copy_sheet` / `copySheet` returns `InvalidArgument` for a sheet with a pivot
table, a slicer, an embedded object, an ActiveX control, a form control with
its own picture, a background picture, or an image in its header or footer. A
copied sheet refers to the original wherever a formula, sparkline, chart, or
linked cell of a form control names the original.

 -  **Impact**: the copy fails and changes nothing.
 -  **Workaround**: copy the sheet in Excel.
 -  **Status**: Not scheduled.

### A hidden sheet can be made active

`set_active_sheet` / `setActiveSheet` accepts a hidden sheet and does not show
it. In a file with several workbook windows it changes only the first window.

 -  **Impact**: the saved file names a hidden sheet as the active one. How Excel
    shows such a file has not been checked.
 -  **Workaround**: check `get_sheet_visibility` / `getSheetVisibility` first.
 -  **Status**: Not scheduled.


Dates
-----

### Times and early dates in 1904 workbooks

The API uses 1900 serials in every workbook. In a workbook with the 1904 date
system, a time without a date, such as a stored `0.5`, reads as `1462.5`
(1904-01-01 12:00). Converting back and forth can change the last digits of a
time by less than a microsecond. A date before 1904-01-01 is stored as a
negative number, which Excel cannot show as a date.

 -  **Impact**: durations need a correction by 1,462 days; Excel does not show
    dates before 1904.
 -  **Workaround**: check `date_system` / `dateSystem`, and subtract 1,462 from
    durations.
 -  **Status**: Behaves as designed.


VBA
---

### VBA source in East Asian codepages is decoded lossily

`get_vba_modules` decodes module source completely for codepages 1252 and 65001
(UTF-8). For codepages 932 (Japanese), 949 (Korean), and 936 (Simplified
Chinese), ASCII and CP932 half-width katakana are preserved while other
double-byte characters become `U+FFFD`. A per-module entry in
`VbaProject::warnings` reports how many sequences were replaced. Other
codepages fall back to lossy UTF-8 decoding with a warning.

 -  **Impact**: non-ASCII identifiers, strings, and comments in those modules
    are unreadable. Saving the workbook preserves the raw VBA project bytes
    unchanged.
 -  **Workaround**: read the raw project with `get_vba_project` and decode it
    with a codepage-aware tool.
 -  **Status**: Not scheduled.


Opening files
-------------

### Compression ratio checks start above a size floor

The per-entry compression ratio limit (default 100:1) applies only to ZIP
entries that decompress above the size floor (default 8 MiB). Smaller entries
skip the ratio check, though they still count toward entry and aggregate size
limits. Above the floor, the ratio applies to the entire entry. A non-empty
entry with zero compressed bytes is always rejected, and setting the floor to
`0` checks every entry.

 -  **Impact**: a valid file with a large, highly repetitive part (over 8 MiB
    and over 100:1) is rejected under default limits.
 -  **Workaround**: open trusted files as [trusted](./trust-levels.md), which
    lifts the ratio limit. On untrusted files, raise
    `OpenOptions::compression_ratio_floor_bytes` (`compressionRatioFloorBytes`
    in Node.js) or `OpenOptions::max_compression_ratio` (`maxCompressionRatio`
    in Node.js) to a larger finite value.
 -  **Status**: Behaves as designed.

### Core parts must have their usual names

SheetKit reads the workbook, stylesheet, shared strings, and theme only from
`xl/workbook.xml`, `xl/styles.xml`, `xl/sharedStrings.xml`, and
`xl/theme/theme1.xml`. A package whose relationships point to another existing
part, such as `xl/styles2.xml`, is rejected with `InvalidArgument`, because two
programs could otherwise see different content in one file. Tables must be
stored in `xl/tables/`. Notes, threads, drawings, charts, pivot tables,
slicers, and document properties can have any name.

 -  **Impact**: valid files from some other programs do not open.
 -  **Workaround**: save the file again in Excel.
 -  **Status**: Behaves as designed.

### A changed part loses details that no model holds

An unchanged part keeps its bytes. When SheetKit has to write a part again, it
drops the following:

 -  comments, processing instructions, and unused namespace declarations;
 -  revision identifiers (`xr:uid`) and other extension attributes on elements
    that SheetKit models;
 -  the layout hints `spans` and `x14ac:dyDescent` of rows, which Excel derives
    from the content;
 -  extension lists and `mc:AlternateContent` directly inside the `hyperlinks`
    and `tableParts` lists of a sheet;
 -  `mc:AlternateContent` in the stylesheet, except around number formats;
 -  elements of `docProps/app.xml` that the file format standard does not name;
 -  custom document properties without a value, name, or valid ID.

An element that SheetKit does not model must be well-formed XML and nest at most
128 levels deep, otherwise reading the sheet fails.

 -  **Impact**: settings that Excel or another program stores in these places
    are lost.
 -  **Workaround**: none.
 -  **Status**: Not scheduled.

### ZIP structure is checked before any part is read

Before reading any part, SheetKit rejects an archive that violates any of the
following checks:

 -  **Central directory size**: exceeds 1 KiB per allowed entry (4 MiB at the
    untrusted default of 4,096 entries; unlimited on trusted opens unless a
    finite entry limit is set).
 -  **Overlapping entries**: entries share or overlap local header or payload
    bytes, or declared compressed sizes extend past the central directory start.
 -  **Header mismatch**: a local file header disagrees with its central
    directory entry on name, Unicode Path or AES extra fields, encryption, data
    descriptor or UTF-8 flags, compression method, CRC-32, sizes, or duplicate
    ZIP64 extra fields. When both headers set the data descriptor flag, the
    local header may leave CRC-32 and sizes zero.
 -  **Duplicate ZIP64 extra fields**: an entry contains more than one ZIP64
    extra field.
 -  **Missing EOCD**: the end-of-central-directory record is absent from the
    last 65,557 bytes of the file (the record plus the maximum ZIP comment),
    causing `Could not find EOCD`.

ZIP64 extra fields supply only sizes and offsets whose 32-bit fields hold
`0xFFFFFFFF` (per APPNOTE 4.5.3). Data descriptors and local entries absent
from the central directory are neither read nor compared. Every read mode stops
reading an entry as soon as decompressed output exceeds the central directory's
declared size. These failures report as ZIP errors rather than resource-limit
errors.

 -  **Impact**: conforming ZIP writers allocate separate local headers and
    payloads and stay well under 1 KiB of central-directory metadata per entry,
    so these checks target malformed or crafted archives.
 -  **Workaround**: raising `OpenOptions::max_zip_entries` (`maxZipEntries` in
    Node.js) or `limits.archive_entries` raises the central-directory bound,
    and opening as trusted lifts it unless a finite entry limit is set. The
    other structural checks cannot be disabled.
 -  **Status**: Behaves as designed.

### Auxiliary parts must be UTF-8 and well-formed

Comments, threaded comments, the person list, tables, document properties,
pivot tables, slicers, drawings, and charts are decoded as strict UTF-8,
matching worksheets and shared strings. Parts encoded in UTF-16 or other
encodings, or malformed XML (such as undeclared entity references like
`&foo;`), are not parsed. The workbook still opens, and saving writes those
original bytes back unchanged.

 -  **Impact**: operations requiring the unreadable part return
    `XmlDeserialize` prefixed with the part path in every read mode (in
    Node.js, the corresponding methods throw):
     -  **Comments and form controls**: `get_comments`, `add_comment`,
        `remove_comment`, and form control methods.
     -  **Threaded comments and persons**: `get_threaded_comments`,
        `add_threaded_comment`, `delete_threaded_comment`, and
        `resolve_threaded_comment`.
     -  **Tables and slicers**: `get_tables`, `add_table`, `delete_table`, and
        `add_slicer`.
     -  **Structural edits**: row or column insertion/removal and sheet
        deletion when they need to update the part.
     -  **Non-error getters and setters**: `get_doc_props`, `get_app_props`,
        `get_custom_property`, `get_persons`, `get_pivot_tables`, and
        picture/chart getters treat the part as absent; `set_doc_props`,
        `set_app_props`, and `set_custom_property` replace an unreadable
        properties part with the new values.
 -  **Workaround**: re-encode or repair the part to valid UTF-8 XML with
    another tool before opening in SheetKit.
 -  **Status**: Not scheduled.

### Markup Compatibility is not interpreted

SheetKit does not process `mc:AlternateContent` or `mc:Ignorable` (ECMA-376
Part 3) inside worksheet cell data. Under `sheetData`, `get_rows` skips rows
wrapped in `mc:AlternateContent`, the streaming reader returns rows from every
branch, and saving drops them. Cell value elements in namespaces listed in
`mc:Ignorable` are read as cell values by both readers and saved as ordinary
values. Standard Excel files use Markup Compatibility only for ignorable
attributes such as `x14ac:dyDescent`, which do not affect cell values and are
read normally.

 -  **Impact**: on a crafted file, SheetKit can report different cell content
    than Excel displays, and saving through SheetKit can alter what Excel shows.
 -  **Workaround**: none in SheetKit. Do not rely on SheetKit's view of cell
    data for untrusted files using Markup Compatibility inside `sheetData`.
 -  **Status**: Not scheduled.

### Some worksheets use the slower general reader

Worksheets matching the schema-ordered XML 1.0 layout written by Excel and
SheetKit use a fast direct reader. XML 1.1 worksheets and worksheets placing
`conditionalFormatting` before `sheetData` fall back to quick-xml's serde
deserializer, spooling `sheetData` to a temporary file when present. Both
readers return identical values and parse errors. See
[Architecture](../architecture.md#how-worksheets-are-read).

 -  **Impact**: fallback worksheets open more slowly. When a worksheet contains
    multiple faults, the general reader may report a different fault first or
    report a different `observed` count on a parsed-element limit error.
 -  **Workaround**: save the file again in Excel or SheetKit to rewrite it as
    schema-ordered XML 1.0.
 -  **Status**: Behaves as designed.

### Some worksheets need a writable temporary directory

When the general reader (used for XML 1.1 worksheets and worksheets with
`conditionalFormatting` before `sheetData`) reads a worksheet, it requires a
writable system temporary directory to spool `sheetData`.

 -  **Impact**: if the temporary directory is missing or unwritable, reading
    such a worksheet fails with an I/O error. Worksheets handled by the direct
    reader are unaffected.
 -  **Workaround**: on Unix, set `TMPDIR` to a writable directory.
 -  **Status**: Not scheduled.

### Whitespace-only rich-text runs lose their whitespace on save

A rich-text run containing only whitespace that was parsed without
`xml:space="preserve"` (for example, from a CDATA section) loses that
whitespace when SheetKit writes the shared string table again, which happens
once an edit adds a new string. After saving and reopening, runs `"a"`, `"  "`,
and `"b"` read back as `"ab"` instead of `"a  b"`.

 -  **Impact**: spacing carried in such runs is lost after a save and reopen.
 -  **Workaround**: none.
 -  **Status**: Not scheduled.


Trusted workbooks
-----------------

### Platform limits still apply

Trusted workbooks lift SheetKit's quantity limits, but host memory, temporary
disk space, the 4 GiB offset limit of raw row buffers, V8's string and array
limits, and Node.js's maximum `Buffer` length still apply. Agile-encrypted
files with very large key-derivation iteration counts run all iterations to
completion.

 -  **Impact**: a trusted operation on huge input can fail with an allocation
    error, `RangeError`, or offset format error instead of a resource-limit
    error, or take a long time to finish.
 -  **Workaround**: pass explicit per-call limits where you need a bound; see
    [Trust Levels](./trust-levels.md#explicit-limits).
 -  **Status**: Behaves as designed.

### Saves above 4 GiB need a ZIP64 reader

Trusted saves write ZIP64 fields for entries and archives exceeding the 4 GiB
ZIP32 limit. Smaller files continue using ZIP32.

 -  **Impact**: tools without ZIP64 support cannot open files above 4 GiB.
    Verified with Microsoft Excel 16.115 for Mac on a 4.94 GB file; other
    applications have not been checked.
 -  **Workaround**: none for files exceeding 4 GiB.
 -  **Status**: Behaves as designed.

### Large encrypted workbooks need temporary disk space

Trusted opens and saves of encrypted packages larger than 256 MiB spool through
temporary files. Saving requires free temporary disk space of about twice the
package size, and opening requires about the package size. Verified with
Microsoft Excel 16.115 for Mac on a 4.94 GB encrypted workbook.

 -  **Impact**: opening or saving a large encrypted workbook fails if the
    temporary directory runs out of space.
 -  **Workaround**: point the system temporary directory (`TMPDIR` on Unix) at
    a volume with sufficient free space.
 -  **Status**: Behaves as designed.


Node.js binding
---------------

### A native panic becomes a JavaScript error, and the instance must be discarded

Every function, method, getter, and constructor in the Node.js binding catches
Rust panics and throws a JavaScript `Error` with `code: 'GenericFailure'`
instead of aborting the process. Async operations (`Workbook.open`,
`openBuffer`, `openWithPassword`, `openBufferWithPassword`, `save`,
`saveWithPassword`, and `writeBuffer`) reject with a fixed message. Synchronous
calls forward the panic message from napi-rs, which can quote text from the
input file. A panic is always a SheetKit bug, and individual panics are fixed
as they are reported.

 -  **Impact**: a panic can abort an operation mid-way, leaving the `Workbook`,
    stream writer, or stream reader in an inconsistent state without marking
    the instance unusable. Stack overflows and double panics (such as panicking
    inside `Drop`) still abort the process.
 -  **Workaround**: after an unexpected native error, discard the affected
    instance without saving and reopen the source file. Do not expose native
    error messages directly to untrusted users. Report the input that caused
    the error.
 -  **Status**: Behaves as designed.

### Some reads fail during an asynchronous save

`getComments` and `getFormControls` throw
`workbook has an async save operation in progress` while the promise of `save`,
`writeBuffer`, or `saveWithPassword` is pending, because they can load parts
into the workbook. Other getters work.

 -  **Impact**: code that reads notes or form controls without awaiting the save
    fails.
 -  **Workaround**: await the save first.
 -  **Status**: Behaves as designed.


WebAssembly and browser build
-----------------------------

These entries apply to `@sheetkit/browser` and `@sheetkit/wasm`. See
[Browser and Web Workers](./browser.md#differences-from-sheetkit-node) for all
differences from `@sheetkit/node`.

### A trap disables the module instance

WebAssembly cannot catch Rust panics, so a panic or an exhausted engine call
stack traps the module (except where formula evaluation stops early with a
resource-limit error, described next). After a trap, the loader rejects all
subsequent calls on that module instance—including existing workbooks, stream
writers, and stream readers—with a fixed-message `Error`
(`code: 'GenericFailure'`). Garbage-collection finalizers and callbacks no
longer enter the module, and a trap inside a callback disables the instance
identically. Panic messages are logged to `console.error` only when loaded with
`debug: true`, because they can quote file content. A panic is always a
SheetKit bug, and individual panics are fixed as they are reported.

 -  **Impact**: a single trap invalidates every workbook held by that module
    instance, losing all unsaved changes.
 -  **Workaround**: reload the page or Web Worker to initialize a fresh module
    instance, then reopen the source files. Running SheetKit inside a Web
    Worker limits reloads to the worker. Report the input that caused the trap.
 -  **Status**: Behaves as designed.

### Formula evaluation depth is capped on WebAssembly

On WebAssembly, recursion runs on the JavaScript engine's call stack, which a
page cannot resize and which can be small in WebKit and Safari module Web
Workers. Across all targets, formula parsing and flat operator chains
(`1+1+...`) do not recurse, and `calculateAll` evaluates cells in dependency
order without deep stack frames.

Expressions, function bodies, operator nodes, binary right-hand operands, and
reference or range reads inside one formula do recurse. On WebAssembly only,
active frames accumulate stack-cost weights (8, 12, 10, 9, 9, and 20,
respectively). An evaluation exceeding a weighted total of 2,600 stops before
trapping with:

~~~~ text
resource limit exceeded: operation=formula_calculate category=formula dimension=nesting_depth limit=2600 observed=<n> stage=calculate
~~~~

This throws a `ResourceLimitError` (`code: 'resource_limit_exceeded'`,
`limit: 2600n`, `stage: 'calculate'`), where `observed` is the weighted total
rather than a nesting count, and leaves the module instance usable. Node.js and
native Rust keep their 1,024-level limit without this cap.

The cap applies to one formula at a time. A chain of formula cells that refer to
one another can have any length, also in `evaluateFormula`. Plain function
nesting works up to the trusted parser limit of 127 levels. Nesting with an
operator at every level is shorter: `1+SUM(` nested 55 times evaluates, and 56
times returns the limit error, while Node.js accepts 127.

The cap is a margin measured in Chromium, Firefox, and WebKit rather than a
guarantee for every engine. Safari itself and mobile browsers were not measured.
A formula that still exceeds the host engine's stack traps and disables the
module instance.

 -  **Impact**: on WebAssembly, a formula with deeply nested operators and
    functions fails with `ResourceLimitError` where Node.js succeeds.
 -  **Workaround**: split the formula over several cells.
 -  **Status**: Behaves as designed.

### Asynchronous methods run on the calling thread

The WebAssembly module is single-threaded. `Workbook.open`, `openBuffer`,
`openWithPassword`, `openBufferWithPassword`, `save`, `saveWithPassword`, and
`writeBuffer` execute on the calling thread before settling their returned
promise, whereas `@sheetkit/node` runs them on a worker thread.

 -  **Impact**: awaiting these methods on a page's main thread blocks rendering
    while large workbooks open or save.
 -  **Workaround**: run SheetKit in a module Web Worker; see
    [Running in a Web Worker](./browser.md#running-in-a-web-worker).
 -  **Status**: Behaves as designed.

### The WebAssembly runtime depends on pre-release packages

`@sheetkit/wasm` pins exact versions of `@emnapi/core` and `@emnapi/runtime`
(`2.0.0-beta.3`), along with `@napi-rs/wasm-runtime` (`1.2.7`).

 -  **Impact**: upstream fixes in newer releases of those packages reach users
    only through a new SheetKit release.
 -  **Workaround**: none.
 -  **Status**: Not scheduled.

### `fromJSON` does not reject a `Proxy`

On Node.js, `fromJSON` rejects any `Proxy` passed as a row with
`JSON import rows must be plain objects`. Browsers provide no reliable way to
detect a `Proxy`, so the browser build reads rows through proxy traps while
still enforcing checks such as enumerable data properties.

 -  **Impact**: a proxy row whose traps return different values across reads is
    imported rather than rejected up front.
 -  **Workaround**: copy rows from untrusted sources into plain objects before
    importing, such as `{ ...row }`.
 -  **Status**: Behaves as designed.

### Memory is capped at 4 GiB

The module runs in WebAssembly linear memory starting at 64 MiB and growing to
at most 4 GiB (or lower when `maximumMemoryPages` is configured). Linear memory
never shrinks while the module is loaded, and browsers may refuse growth before
reaching the cap.

 -  **Impact**: operations requiring more memory than available trap and
    disable the module instance.
 -  **Workaround**: delete files from the in-memory file system once no longer
    needed and drop workbook references so linear memory can be reused. Reload
    the module to return memory to the browser.
 -  **Status**: Behaves as designed.
