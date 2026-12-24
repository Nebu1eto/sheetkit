Excel Compatibility
===================

SheetKit aims for Excel parity: a workbook that SheetKit writes or edits should
open in Microsoft Excel without repair, and calculations or structural edits
should produce the same output as Excel for the same input. SheetKit 1.0+
tightened several behaviors for security and correctness. Some of these changes
break compatibility with earlier SheetKit releases where doing so aligns
behavior with Excel, so this page records each behavior alongside Excel's
output for the same input.


How this was verified
---------------------

**Formula results** come from Microsoft Excel 16.118 for Mac on a computer set
to the region United Kingdom. Excel calculated the formulas of generated
workbooks and saved them, and the saved results are stored with the tests of
SheetKit in `crates/sheetkit-core/tests/data/excel`. The
folder holds more than 68,000 measured results, and its README describes them;
the files show the exact state. Many rows are variations of one function with
blank cells, text, errors, ranges, or arrays as arguments, as ordinary and as
array formulas. The tests compare every row with SheetKit. A row can be marked
in two ways:

 -  `known`: SheetKit gives another result.
    [Differences found with Excel 16.118](#differences-found-with-excel-16-118)
    describes these.
 -  `kept`: SheetKit does not calculate the formula, and the stored result
    stays. See
    [Known Limitations](./known-limitations.md#some-formulas-keep-the-result-stored-in-the-file).

Every other row gives the result of Excel, except for a few cells that the tests
name. Numbers may differ in the last
digits; the tests name a larger tolerance where a function needs one.

The rows were chosen to find differences, so their shares say nothing about the
formulas of a typical workbook. Number formats and charts that 1.3 changed were
compared with the same version of Excel.

**Structural edits, tables, and merged cells** were compared in SheetKit 1.1
with Excel 16.114 for Mac. The same edit was applied through the public
SheetKit API and through AppleScript, and the saved XML was compared. The
AppleScript object model is not identical to the Excel user interface. Where
the two can differ, such as in table naming, the table notes which one was
tested.

Behavior that nobody has compared is listed under
[Assumptions not checked in Excel](#assumptions-not-checked-in-excel).

Each table uses the following status values:

 -  **MATCH**: SheetKit and Excel produced the same result.
 -  **DIFFERS**: the results differ. The Notes column states whether the
    difference is deliberate, a security limit, or an implementation gap.
 -  **NOT VERIFIABLE**: Excel could not be given the same input through
    AppleScript. The Notes column gives the reason.
 -  **N/A**: the behavior has no Excel-visible effect or applies only to the
    Node.js API.

Node.js methods use camelCase versions of the Rust names (`remove_row` is
`removeRow`, `add_table` is `addTable`). Formula results are identical in both
bindings.

### Results that depend on the region

Excel reads dates, times, currency, and separators in text the way the computer
is set up, so `VALUE("1/2/2024")` gives different days in the United States and
the United Kingdom. SheetKit gives the same result on every computer:

| Text                                                 | SheetKit        |
| ---------------------------------------------------- | --------------- |
| `2024-01-02`, `1/2/2024`, `2 Jan 2024`               | January 2, 2024 |
| `2-Jan`, `Jan 2, 2024`, `2 January 2024`, `2024/1/2` | Not a date      |
| `12:30`, `12:30:15.5`, `12:30 PM`                    | A time          |
| `1.5`, `1,234`, `$5`                                 | 1.5, 1234, 5    |
| `1,5`, `€5`                                          | Not a number    |

This applies wherever text becomes a number: `VALUE`, `DATEVALUE`, `TIMEVALUE`,
arithmetic such as `"1/2/2024"+0`, direct arguments, and criteria. With the
region United Kingdom, Excel did not read `$5` or `12:30:15.5`. `NUMBERVALUE`
takes its separators as arguments.

A workbook opened in Excel shows the results that SheetKit stored until Excel
recalculates the formulas.


Aggregate functions
-------------------

The test sheet sets `A1` empty, `A2` = `TRUE`, `A3` = `FALSE`, `A4` = text
`"3"`, `A5` = `5`, and `B1:B3` empty.

| Behavior                                                                   | SheetKit                                            | Excel         | Status | Notes                                                                                                                |
| -------------------------------------------------------------------------- | --------------------------------------------------- | ------------- | ------ | -------------------------------------------------------------------------------------------------------------------- |
| `AVERAGE`, `SUM`, `MIN`, `MAX`, `COUNT` over `A1:A5`                       | `calculate_all` / `evaluate_formula`: 5, 5, 5, 5, 1 | 5, 5, 5, 5, 1 | MATCH  | Booleans, text, and empty cells inside a range argument are ignored.                                                 |
| `AVERAGE(B1:B3)` (all empty) and `AVERAGE(A2:A4)` (only booleans and text) | `#DIV/0!`                                           | `#DIV/0!`     | MATCH  |                                                                                                                      |
| `MIN`, `MAX`, `SUM` over `B1:B3`                                           | 0                                                   | 0             | MATCH  |                                                                                                                      |
| Direct scalar arguments: `AVERAGE(TRUE)`, `SUM("3")`, `SUM(TRUE)`          | 1, 3, 1                                             | 1, 3, 1       | MATCH  | Booleans and numeric text passed directly as scalar arguments are included.                                          |
| `AVERAGE("x")`                                                             | `#VALUE!`                                           | `#VALUE!`     | MATCH  | `calculate_all` and `evaluate_formula` both return the error as a value.                                             |
| `COUNT(TRUE,"3","x")`, `COUNT("3")`, `COUNT(TRUE)`                         | 2, 1, 1                                             | 2, 1, 1       | MATCH  | Booleans and numeric text passed directly to `COUNT` are counted; through cell references, only numbers are counted. |


Date functions
--------------

The table below compares date construction and date-offset functions against
Excel.

| Behavior                                                                       | SheetKit                   | Excel                      | Status | Notes                                                            |
| ------------------------------------------------------------------------------ | -------------------------- | -------------------------- | ------ | ---------------------------------------------------------------- |
| `DATE(10000,1,1)`, `DATE(-1,1,1)`                                              | `#NUM!`                    | `#NUM!`                    | MATCH  |                                                                  |
| `DATE(0,1,1)`, `DATE(9999,12,31)`                                              | 1, 2958465                 | 1 (1900-01-01), 2958465    | MATCH  |                                                                  |
| `DATE(2024,2147483647,1)`, `DATE(2024,40000,1)`                                | `#NUM!`                    | `#NUM!`                    | MATCH  |                                                                  |
| `DATE(2024,1,day)` with `day` = -32768, -5, 32766, 32767                       | 12523, 45286, 78057, 78058 | 12523, 45286, 78057, 78058 | MATCH  |                                                                  |
| `DATE(2024,1,day)` with `day` = 32768, 40000, 65536, -40000, 1E10, -2147483648 | 78058 for every one        | 78058 for every one        | MATCH  | A day outside -32768 to 32767 counts as 32767.                   |
| `EDATE(45000,2147483647)`, `EDATE(45000,-600)`                                 | `#NUM!`, 26738             | `#NUM!`, 26738             | MATCH  |                                                                  |
| `EDATE(0,0)`, `EDATE(-1,0)`                                                    | 0, `#NUM!`                 | 0, `#NUM!`                 | MATCH  | Serial 0 represents 1900-01-00; negative serials return `#NUM!`. |
| `EOMONTH(45000,2147483647)`, `EOMONTH(2958465,0)`, `EOMONTH(2958465,1)`        | `#NUM!`, 2958465, `#NUM!`  | `#NUM!`, 2958465, `#NUM!`  | MATCH  |                                                                  |
| `EOMONTH(1,-1)`, `EOMONTH(31,-1)`                                              | `#NUM!`, `#NUM!`           | `#NUM!`, `#NUM!`           | MATCH  | Results before 1900-01-01 return an error.                       |
| `EOMONTH(0,0)`, `EOMONTH(-1,0)`, `EOMONTH(60,0)`                               | 31, `#NUM!`, 59            | 31, `#NUM!`, 59            | MATCH  |                                                                  |
| `WORKDAY(45000,1E17)`, `WORKDAY(45000,-1E17)`, `WORKDAY(1,1)`                  | `#NUM!`, `#NUM!`, 2        | `#NUM!`, `#NUM!`, 2        | MATCH  | SheetKit bounds the day count before iterating.                  |
| `WORKDAY(0,1)`, `WORKDAY(-1,1)`                                                | 2, `#NUM!`                 | 2, `#NUM!`                 | MATCH  |                                                                  |


Text functions
--------------

The table below compares string-slicing, repetition, and error-propagation
behavior in text functions.

| Behavior                                                                                                           | SheetKit                    | Excel                       | Status | Notes                                                                         |
| ------------------------------------------------------------------------------------------------------------------ | --------------------------- | --------------------------- | ------ | ----------------------------------------------------------------------------- |
| Negative counts: `LEFT("abc",-1)`, `RIGHT("abc",-1)`, `MID("abc",1,-1)`, `REPT("a",-1)`, `REPLACE("abc",1,-1,"x")` | `#VALUE!`                   | `#VALUE!`                   | MATCH  |                                                                               |
| Start below 1: `MID("abc",0,1)`, `REPLACE("abc",0,1,"x")`, `REPLACE("abc",-1,1,"x")`                               | `#VALUE!`                   | `#VALUE!`                   | MATCH  |                                                                               |
| Huge counts: `LEFT("abc",1E10)`, `LEFT("abc",1E300)`, `RIGHT("abc",2147483648)`                                    | `"abc"`                     | `"abc"`                     | MATCH  |                                                                               |
| `MID` past the end: `MID("abc",4,1)`, `MID("abc",32768,1)`, `MID("abc",2147483648,1)`                              | `""`                        | `""`                        | MATCH  |                                                                               |
| `MID("abc",1,2147483647)`                                                                                          | `"abc"`                     | `"abc"`                     | MATCH  |                                                                               |
| `MID("abc",1,2147483648)`, `MID("abc",1,1E10)`, `MID("abc",1E10,1)`                                                | `#VALUE!`                   | `#VALUE!`                   | MATCH  | Start positions above 2147483648 and lengths above 2147483647 are rejected.   |
| `REPT` result length: `LEN(REPT("a",32767))`, `REPT("a",32768)`, `REPT("ab",1E10)`                                 | 32767, `#VALUE!`, `#VALUE!` | 32767, `#VALUE!`, `#VALUE!` | MATCH  | 32,767 characters is Excel's cell text limit.                                 |
| `REPLACE("abc",4,1,"x")`                                                                                           | `"abcx"`                    | `"abcx"`                    | MATCH  |                                                                               |
| `REPLACE` with start or length above 32767: start 32768, 2147483647, 1E10; length 2147483647, 2147483648, 1E10     | `#VALUE!`                   | `#VALUE!`                   | MATCH  |                                                                               |
| `LEN` of an error argument: `LEN(1/0)`, `LEN(REPT("a",32768))`                                                     | `#DIV/0!`, `#VALUE!`        | `#DIV/0!`, `#VALUE!`        | MATCH  | Text functions propagate error arguments.                                     |
| Positions with an emoji: `LEN("😀")`, `FIND("a","😀ab")`, `MID("😀ab",3,1)`, `LEFT("😀ab",1)`                      | 2, 3, `"a"`, `"😀"`         | Same                        | MATCH  | Positions count UTF-16 code units; `LEFT` and `RIGHT` do not cut a character. |
| Joining beyond the limit: `LEN(REPT("a",32767)&"b")`                                                               | 32767                       | 32767                       | MATCH  |                                                                               |
| Text as a number: `"12%"+0`, `VALUE("1,234")`, `VALUE("(5)")`, `HOUR("12:30")`                                     | 0.12, 1234, -5, 12          | Same                        | MATCH  | Other forms [depend on the region](#results-that-depend-on-the-region).       |
| `"ß"="SS"`, `SEARCH("","")`                                                                                        | `TRUE`, `#VALUE!`           | Same                        | MATCH  |                                                                               |


Rounding
--------

The table below compares rounding behavior for extreme exponents and large
magnitudes.

| Behavior                                                 | SheetKit                               | Excel                     | Status | Notes                                                                                                               |
| -------------------------------------------------------- | -------------------------------------- | ------------------------- | ------ | ------------------------------------------------------------------------------------------------------------------- |
| `ROUND(1,309)`, `ROUNDDOWN(1,-309)`, `ROUND(123.456,-2)` | 1, 0, 100                              | 1, 0, 100                 | MATCH  |                                                                                                                     |
| `ROUNDUP(123.456,-400)`                                  | `#NUM!`                                | `#NUM!`                   | MATCH  |                                                                                                                     |
| `ROUND(1.7E308,-308)`                                    | Error when the formula is written      | Formula cannot be entered | MATCH  | Excel accepts numbers up to about `9.99999999999999E+307`. `evaluate_formula` accepts the text and returns `#NUM!`. |
| `ROUND(9E307,-307)`, `ROUND(9.9E307,-307)`               | 9E+307, 1E+308                         | 9E+307, 1E+308            | MATCH  | Rounding works on the value at 15 significant digits.                                                               |
| `0.1+0.2-0.3`, `(0.1+0.2-0.3)`, `SUM(0.1,0.2,-0.3)`      | 0, 5.55E-17, 0                         | 0, 5.55E-17, 0            | MATCH  | The last operator of a formula and the last addition of `SUM` settle a rounding error to 0.                         |
| `FLOOR(0.3,0.1)`, `CEILING(8.4,0.7)`                     | 0.30000000000000004, 8.399999999999999 | Same                      | MATCH  |                                                                                                                     |
| `(-8)^(1/3)`, `(-4)^0.5`                                 | -2, `#NUM!`                            | -2, `#NUM!`               | MATCH  | An odd root of a negative number is a real number.                                                                  |


TEXT number formats
-------------------

The table below compares `TEXT` format-code validation and output precision.

| Behavior                                                         | SheetKit                                         | Excel                    | Status  | Notes                                                                                                                        |
| ---------------------------------------------------------------- | ------------------------------------------------ | ------------------------ | ------- | ---------------------------------------------------------------------------------------------------------------------------- |
| `TEXT(1.25,"# ?/8")`                                             | `"1 2/8"`                                        | `"1 2/8"`                | MATCH   |                                                                                                                              |
| `TEXT(1,"0E+0")`, `TEXT(1,"ŉ0")`                                 | `"1E+0"`, `"ŉ1"`                                 | `"1E+0"`, `"ŉ1"`         | MATCH   |                                                                                                                              |
| `TEXT(1,"ŉE+é")`                                                 | `"ŉ1E+0é"`                                       | `#VALUE!`                | DIFFERS | Security limit. SheetKit produces finite, bounded output for any format code rather than rejecting every code Excel rejects. |
| `TEXT(42949672964294967296,"/?")`, `TEXT(1E15,"/?")`             | `"/42949672964294900000"`, `"/1000000000000000"` | `#VALUE!`, `#VALUE!`     | DIFFERS | Security limit, as above.                                                                                                    |
| `TEXT(1.5,"?/18446744073709551615")`, `TEXT(1.5,"?/1000000000")` | `"3/2"`, `"3/2"`                                 | `#VALUE!`, `#VALUE!`     | DIFFERS | Security limit. SheetKit falls back to a bounded fraction search for unusable denominators.                                  |
| `TEXT(1.5,"?/99999")`                                            | `"149999/99999"`                                 | `"3/9    "`              | DIFFERS | Raw Excel output recorded as returned. SheetKit applies the fixed denominator.                                               |
| `TEXT(12345678901234567890,"0")`                                 | `"12345678901234500000"`                         | `"12345678901234500000"` | MATCH   | A number in a formula is cut after 15 digits.                                                                                |


Arrays, references, and criteria
--------------------------------

The formulas stand in row 2. `A1:C3` holds 1, 2, 3 in column A, 10, 20, 30 in
column B, and 100, 200, 300 in column C. `K1:K9` holds `x`, `y`, `x`, `z`, `x`,
`y`, `z`, `y`, `z`, and `L1:L9` the numbers 1 to 9.

| Behavior                                                         | SheetKit | Excel   | Status | Notes                                                  |
| ---------------------------------------------------------------- | -------- | ------- | ------ | ------------------------------------------------------ |
| `SUM(A1:A3*2)` as an ordinary and as an array formula            | 4, 12    | 4, 12   | MATCH  | The ordinary formula takes the cell in its row.        |
| `SUMPRODUCT((K1:K9="x")*L1:L9)`, `LOOKUP(2,1/(K1:K9="x"),L1:L9)` | 9, 5     | 9, 5    | MATCH  | These functions calculate arrays in ordinary formulas. |
| `SUM({1,2;3,4})`, `SUM(COUNTIF(K1:K9,{"x","y"}))`                | 10, 6    | 10, 6   | MATCH  | Array constants always spread.                         |
| `SUM(IF(TRUE,L1:L9))`                                            | 45       | 45      | MATCH  | `IF` passes a range on.                                |
| `SUM(A1:B2 B2:C3)`, `SUM((A1:A2,C1:C2))`                         | 20, 303  | 20, 303 | MATCH  | Intersection and union.                                |
| `INDEX(A1:B3,2)`                                                 | `#REF!`  | `#REF!` | MATCH  | One number for a range with several rows and columns.  |


Cross-sheet evaluation
----------------------

The test workbook sets `Sheet2!A5` = `1`, `Sheet2!B5` =
`=A5+ROW()+COLUMN()*100`, `Sheet2!C5` = `=SUM(A5:B5)`, and `Sheet1!A5` = `5`.

| Behavior                                     | SheetKit | Excel    | Status | Notes                                                                                        |
| -------------------------------------------- | -------- | -------- | ------ | -------------------------------------------------------------------------------------------- |
| `=Sheet2!B5` on Sheet1                       | 206      | 206      | MATCH  | Unqualified `A5`, `ROW()`, and `COLUMN()` resolve against Sheet2, where the formula resides. |
| `=Sheet2!C5`, `=SUM(Sheet2!A5:B5)` on Sheet1 | 207, 207 | 207, 207 | MATCH  |                                                                                              |


Deleting rows
-------------

Rows 5 and 6 of Sheet1 were deleted (`remove_row` twice in SheetKit, which
gives the same result as `remove_rows("Sheet1", 5, 2)`; deleting
the entire rows for `A5:A6` in Excel) with formulas on Sheet1 and a second
sheet referencing Sheet1.

| Behavior                                                   | SheetKit                          | Excel                     | Status | Notes                                                                              |
| ---------------------------------------------------------- | --------------------------------- | ------------------------- | ------ | ---------------------------------------------------------------------------------- |
| Single reference to a deleted cell: `=A5`, `=Sheet1!A5`    | `=#REF!`, `=Sheet1!#REF!`         | `=#REF!`, `=Sheet1!#REF!` | MATCH  |                                                                                    |
| Range partly deleted: `SUM(A4:A7)`, `SUM(Sheet1!A6:A9)`    | `SUM(A4:A5)`, `SUM(Sheet1!A5:A7)` | Same                      | MATCH  | The range shrinks.                                                                 |
| Range fully deleted: `SUM(A5:A6)`, `SUM(Sheet1!5:5)`       | `SUM(#REF!)`, `SUM(Sheet1!#REF!)` | Same                      | MATCH  |                                                                                    |
| References below the band: `Sheet1!A10`, `SUM(Sheet1!4:7)` | `Sheet1!A8`, `SUM(Sheet1!4:5)`    | Same                      | MATCH  |                                                                                    |
| Whole-column reference: `SUM(A:A)`                         | Unchanged                         | Unchanged                 | MATCH  |                                                                                    |
| Merged cells `C5:D6`, `E4:E7`, `F8:G9`                     | Removed, `E4:E5`, `F6:G7`         | Same                      | MATCH  |                                                                                    |
| Data validations `H5`, `H8`, `H3:H7` (identical rules)     | Removed, `H6`, `H3:H5`            | One rule on `H3:H6`       | MATCH  | The same cells are covered; Excel merges identical rules into one `sqref` on save. |
| Conditional formats `I5:I6`, `I4:I8`                       | Removed, `I4:I6`                  | Same                      | MATCH  |                                                                                    |
| Hyperlinks on `J5`, `J8`                                   | Removed, `J6`                     | Same                      | MATCH  |                                                                                    |
| Comments on `L5`, `L8`                                     | Removed, `L6`                     | Same                      | MATCH  |                                                                                    |
| Row page breaks below rows 5 and 8                         | Removed, below row 6              | Same                      | MATCH  |                                                                                    |


Inserting rows and columns
--------------------------

After the deletion above, one column was inserted before column A and one row
before row 1 (`insert_cols` and `insert_rows` in SheetKit; inserting an entire
column and an entire row in Excel).

| Behavior                                                                  | SheetKit                                           | Excel | Status | Notes                                                                                                                               |
| ------------------------------------------------------------------------- | -------------------------------------------------- | ----- | ------ | ----------------------------------------------------------------------------------------------------------------------------------- |
| Whole-column references: `SUM(A:A)`, `SUM(Sheet1!B:B)`, `SUM(Sheet1!A:B)` | `SUM(B:B)`, `SUM(Sheet1!C:C)`, `SUM(Sheet1!B:C)`   | Same  | MATCH  |                                                                                                                                     |
| Whole-row references: `SUM(2:2)`, `SUM(Sheet1!1:1)`, `SUM(Sheet1!4:5)`    | `SUM(3:3)`, `SUM(Sheet1!2:2)`, `SUM(Sheet1!5:6)`   | Same  | MATCH  | Whole-column and whole-row references shift and evaluate. See [Whole-column and whole-row references](../api-reference/formula.md). |
| Merges, conditional formats, hyperlinks, comments, page breaks            | `F5:F6`, `G7:H8`; `J5:J7`; `K7`; `M7`; below row 7 | Same  | MATCH  | Data validations cover the same cells; Excel merges identical rules on save.                                                        |


Tables
------

Table names were set with `add_table` in SheetKit. In Excel, they were set by
assigning `name` on a list object through AppleScript, saving the workbook, and
inspecting the saved `name` and `displayName` attributes (the Excel UI table
name box was not tested).

| Behavior                                                                                              | SheetKit                                                                                                                                                                | Excel                                                                         | Status  | Notes                                                                                                                                              |
| ----------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------- | ------- | -------------------------------------------------------------------------------------------------------------------------------------------------- |
| Name that differs only in case from an existing table (`sales`, `SALES` when `Sales` exists)          | `add_table` returns an error (“table ‘sales’ already exists”)                                                                                                           | Accepted; saved `name="sales"`, `displayName="sales_1"`                       | DIFFERS | Deliberate. Excel's object model renames `displayName`; SheetKit rejects duplicate names instead of renaming silently.                             |
| Name that is a cell reference (`A1`, `XFD1048576`, `R1C1`, `R`, `C`, `RC`, `R1`)                      | Error (“must not be a cell reference”)                                                                                                                                  | `A1` saved as `displayName="A1_"`; `R1C1` as `"_R1C1"`                        | DIFFERS | Deliberate, as above. Both accept `XFE1` (beyond the last column).                                                                                 |
| Name with a space (`Bad Name`)                                                                        | Error (“contains invalid character”)                                                                                                                                    | Saved as `displayName="Bad_Name"`                                             | DIFFERS | Deliberate, as above.                                                                                                                              |
| Name starting with a digit (`1abc`)                                                                   | Error (“must start with a letter, underscore, or backslash”)                                                                                                            | Saved as `displayName="_1abc"`                                                | DIFFERS | Deliberate, as above.                                                                                                                              |
| 256-character name; 255-character name                                                                | Error; accepted                                                                                                                                                         | Error -10006 (“Can't set name”); accepted                                     | MATCH   |                                                                                                                                                    |
| `_ok`, `\back`, `a.b`                                                                                 | Accepted                                                                                                                                                                | Accepted                                                                      | MATCH   |                                                                                                                                                    |
| Totals row present                                                                                    | `TableConfig` column with `totals_row_function` or `totals_row_label` writes `totalsRowCount="1"`; table `ref` includes the totals row and `autoFilter` ref excludes it | `totalsRowCount="1"`, `ref="A1:B4"`, `autoFilter ref="A1:B3"`                 | MATCH   |                                                                                                                                                    |
| `SUBTOTAL` function numbers for `sum`, `average`, `count`, `countNums`, `min`, `max`, `stdDev`, `var` | 109, 101, 103, 102, 105, 104, 107, 110                                                                                                                                  | 109, 101, 103, 102, 105, 104, 107, 110                                        | MATCH   |                                                                                                                                                    |
| Accepted totals function names                                                                        | `none`, `sum`, `average`, `count`, `countNums`, `min`, `max`, `stdDev`, `var`; `custom` is rejected                                                                     | Same names plus `custom`                                                      | DIFFERS | Not supported. Custom totals formulas require `totalsRowFormula`, which `TableConfig` cannot set. See [Known Limitations](./known-limitations.md). |
| Totals cell formula text                                                                              | `SUBTOTAL(109,[Qty])`                                                                                                                                                   | Displays `=SUBTOTAL(109,[Qty])` in the cell; saves `SUBTOTAL(109,Sales[Qty])` | MATCH   | Excel opens SheetKit's syntax without repair and calculates it.                                                                                    |


Merged cells
------------

The table below compares overlapping and repeated cell-merge operations.

| Behavior                                       | SheetKit                                                                                | Excel                           | Status                               | Notes                                                                                                                       |
| ---------------------------------------------- | --------------------------------------------------------------------------------------- | ------------------------------- | ------------------------------------ | --------------------------------------------------------------------------------------------------------------------------- |
| Merging `B2:C3` when `A1:B2` is already merged | `Workbook::merge_cells` and `StreamWriter::add_merge_cell` return a merge overlap error | Accepted; merge becomes `A1:C3` | DIFFERS                              | Deliberate. SheetKit rejects overlapping merges instead of enlarging the existing merge.                                    |
| Merging the same range again (`E1:F2` twice)   | `StreamWriter::add_merge_cell`: no-op; `Workbook::merge_cells`: overlap error           | No-op                           | MATCH (stream), DIFFERS (`Workbook`) | Deliberate for `Workbook`. Calling `merge_cells` again on an existing merge returns an error rather than ignoring the call. |


Comments and shared strings
---------------------------

The table below compares legacy notes, threaded comments, and rich-text shared
strings.

| Behavior                                                     | SheetKit                                   | Excel                                          | Status         | Notes                                                                       |
| ------------------------------------------------------------ | ------------------------------------------ | ---------------------------------------------- | -------------- | --------------------------------------------------------------------------- |
| Notes list on a sheet with one note and one threaded comment | `get_comments` returns only the note       | `Excel comments` count is 1 (the note)         | MATCH          | Excel does not list the `[Threaded comment]` legacy comment part as a note. |
| Threaded comment content as shown in Excel                   | `get_threaded_comments` returns the thread | Not readable                                   | NOT VERIFIABLE | Excel's AppleScript dictionary cannot access threaded comments.             |
| Plain `Hello` in `A1` and bold rich text `Hello` in `A2`     | Two shared string entries                  | `A1` characters not bold, `A2` characters bold | MATCH          | Both cells preserve separate formatting.                                    |


Not Excel-visible
-----------------

The table below covers internal package bookkeeping and Node.js binding
argument validation.

| Behavior                                                                                                      | SheetKit                                                                                                                                          | Excel | Status | Notes                                                                          |
| ------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------- | ----- | ------ | ------------------------------------------------------------------------------ |
| Deleting the hyperlink on one of two cells that share a relationship                                          | `delete_cell_hyperlink` removes the relationship only when no remaining hyperlink uses it                                                         | n/a   | N/A    | Package bookkeeping.                                                           |
| New relationship ids                                                                                          | Uses the lowest unused `rIdN`, reusing gaps                                                                                                       | n/a   | N/A    | Package bookkeeping.                                                           |
| Node.js integer arguments (rows, columns, counts, style ids, outline levels, numeric style and option fields) | Non-finite, fractional, unsafe (`> Number.MAX_SAFE_INTEGER`), and out-of-range values throw “`<name>` must be an integer from `<min>` to `<max>`“ | n/a   | N/A    | API contract. Earlier releases let napi truncate, wrap, or convert `NaN` to 0. |


Summary
-------

The differences in the tables above fall into two categories:

 -  **Security limits**: the `TEXT` format code rows. SheetKit keeps formatting
    bounded instead of rejecting format codes that Excel rejects.
 -  **Deliberate differences**: table naming (rejecting invalid or duplicate
    names instead of renaming) and merged cells (rejecting overlaps instead of
    enlarging). Custom totals functions are not supported.


Differences found with Excel 16.118
-----------------------------------

These formulas give another result than Excel. Formulas that SheetKit does not
calculate at all are listed in
[Known Limitations](./known-limitations.md#some-formulas-keep-the-result-stored-in-the-file).

 -  **Bessel functions.** `BESSELI`, `BESSELJ`, `BESSELK`, and `BESSELY` of
    Excel are correct to about eight digits. `BESSELK(2,2)` is 0.25375976 in
    Excel and 0.2537597545660559 in SheetKit.
 -  **Complex numbers.** The last digits of the `IM` functions can differ.
    `IMCSCH` has the opposite sign in Excel when the real part is below about
    -355, and `IMEXP` and `IMCOT` of some huge numbers are `#NUM!` in SheetKit.
 -  **Distributions.** Excel loses digits in the far tails and in some
    inverses, and `BINOM.INV` and `CRITBINOM` can differ by one. Functions that
    search for their result, such as `IRR`, `RATE`, and `YIELD`, agree to about
    seven digits. When several rates solve `XIRR`, SheetKit can return another
    one than Excel.
 -  **Regression.** `TREND` and `GROWTH` in an array formula in one cell are
    `#VALUE!` when a text or an error follows the first new x value. Excel
    returns the first result.
 -  **Extreme arguments.** `POWER(-1,x)` from `x` = 1E14 on is `#NUM!` in Excel
    and calculated in SheetKit. `RATE` and `XIRR` above 1E+15, `WEEKNUM` with a
    negative type, and `ACCRINT` with the date 1900-02-29 also differ. The last
    digits of large `MULTINOMIAL` results differ.
 -  **Lists that are not sorted.** An approximate `MATCH` or `LOOKUP` in an
    unsorted list with mixed types can find another row.
 -  **Dynamic arrays that meet.** When two dynamic arrays without stored cells
    would fill the same cell, Excel calculated the lower one first and blocked
    the upper one. SheetKit does it the other way round.
 -  **Order of text.** Excel sorts Hangul, kana, and Han characters by the
    language of the system, SheetKit by code point. Excel also ignores control
    and zero-width characters, and treats a no-break space as a space and a
    letter with a separate accent as the combined letter. SheetKit does not.
 -  **Names.** The name of a sheet that refers to another name of that sheet can
    resolve differently when it is used from a third sheet.
 -  **`LOG10 (A1)` with a space.** Excel reads an intersection with the cell
    `LOG10`, SheetKit the function.
 -  **`DCOUNT` and `DCOUNTA`** with a field that `IF` or `CHOOSE` leaves out are
    `#VALUE!` in SheetKit. Excel counts the records.


Assumptions not checked in Excel
--------------------------------

SheetKit 1.3 implements the following behavior from Microsoft's documentation,
the file format standard (ECMA-376), or the content of files that Excel wrote.
Automated tests cover SheetKit's side. Nobody has confirmed these points in
Excel itself.

### Formulas

 -  `LOG` results within 1E-12 of an integer become that integer.
 -  A reference in a shared formula that would leave the grid stops at its edge.
 -  `COUNTA` over a missing sheet is 1.
 -  In a 1904 workbook, `DATEVALUE` of a date before 1904 is `#VALUE!`.

### Edits

 -  A range that ends on the last row or column stays there when rows or columns
    are inserted before its end. Selections, pane corners, hyperlink targets,
    and drawings stay at the edge as well.
 -  An insertion that would push a part of a table, merge, filter, rule, or
    print area off the grid is refused.
 -  `delete_sheet` writes `#REF!` in place of the whole reference. Excel keeps
    the cell behind it, as in `#REF!A1`.
 -  Hiding or deleting the active sheet activates the next visible sheet, or
    the nearest one before it.
 -  A form control whose linked cell is deleted links to `#REF!`.
 -  The cell text limit of 32,767 counts UTF-16 code units.

### Saved files

 -  Excel rebuilds a missing calculation chain without a message.
 -  A solid fill in a conditional format is drawn from its background color.
    SheetKit writes the color as foreground and background.
 -  Stacked 2D bars need an overlap of 100 to appear in one column.
 -  The colors of the sparkline style presets come from the
    [rust\_xlsxwriter][rust_xlsxwriter] library.
 -  The sheet protection attributes mean “locked”, as the standard says.
 -  Excel opens a workbook whose only visible sheet is a chart sheet, and
    accepts retained revision and extension data in a workbook that another
    program edited.
 -  A pivot chart becomes an ordinary chart when the name of its pivot table is
    removed from it.
 -  Excel ignores old sheet names in the title list of `docProps/app.xml`.
 -  `location` on an external link is joined to the target with `#`.

[rust_xlsxwriter]: https://crates.io/crates/rust_xlsxwriter
