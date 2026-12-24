Formula evaluation
==================

SheetKit parses formulas with a nom-based parser and evaluates them against
workbook data or a custom `CellDataProvider`. The evaluator supports
480 Excel functions, defined names, tables, and arrays.


Evaluating formulas
-------------------

Use `set_cell_formula` / `setCellFormula` and `fill_formula` / `fillFormula` to
store formulas in cells, `evaluate_formula` / `evaluateFormula` to compute a
single formula on demand, and `calculate_all` / `calculateAll` to recalculate
every formula cell in dependency order.

### `set_cell_formula(sheet, cell, formula)` / `setCellFormula(sheet, cell, formula, limits?)`

Set a formula on a single cell. In Rust, use `set_cell_formula_with_limits` to
pass explicit `FormulaLimits`.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();
wb.set_cell_formula("Sheet1", "C1", "SUM(A1:B1)")?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellFormula("Sheet1", "C1", "SUM(A1:B1)");
~~~~

### `fill_formula(sheet, range, formula)` / `fillFormula(sheet, range, formula, limits?)`

Fill a single-column range with a formula, shifting row references by the row
offset from the first cell in the range. Absolute row references such as `$1`
stay fixed. Whole rows (`3:3`) and references over several sheets
(`Jan:Dec!A1`) shift as well. Multi-column ranges and descending ranges return
an `InvalidCellReference` error, and a reference that would leave the grid
returns `InvalidRowNumber`.

In Rust, use `fill_formula_with_limits` to pass explicit `FormulaLimits`.

**Rust:**

~~~~ rust
// Sets D2 = SUM(A2:C2), D3 = SUM(A3:C3), ..., D10 = SUM(A10:C10)
wb.fill_formula("Sheet1", "D2:D10", "SUM(A2:C2)")?;

// Absolute references stay fixed: E2 = $A$1*B2, E3 = $A$1*B3, E4 = $A$1*B4
wb.fill_formula("Sheet1", "E2:E4", "$A$1*B2")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.fillFormula("Sheet1", "D2:D10", "SUM(A2:C2)");
wb.fillFormula("Sheet1", "E2:E4", "$A$1*B2");
~~~~

### `evaluate_formula(sheet, formula)` / `evaluateFormula(sheet, formula, limits?)`

Evaluate a single formula string in the context of `sheet` against the current
workbook data without modifying any cell. In Rust, use
`evaluate_formula_with_limits` to pass explicit `FormulaLimits`.

A failure that Excel shows in a cell is the result, not an error:
`Ok(CellValue::Error(code))` in Rust, and the code as a string in TypeScript.

| Result    | Cause                                                                            |
| --------- | -------------------------------------------------------------------------------- |
| `#NAME?`  | Unknown function or name                                                         |
| `#VALUE!` | Wrong number of arguments, or text where a number is needed                      |
| `#REF!`   | Reference to a sheet that does not exist, or to cells outside the grid           |
| `#NUM!`   | Result that is not a finite number, or an argument outside the function's domain |
| `#CALC!`  | Empty array, such as `FILTER` without a match, or a function as the result       |
| Any code  | An error cell or error argument that the formula reads                           |

Syntax errors, circular references, exceeded limits, and formulas that SheetKit
[does not calculate](../guide/known-limitations.md#some-formulas-keep-the-result-stored-in-the-file)
return `Err` in Rust and throw in TypeScript. `IFERROR` and `IFNA` handle the
results in the table but not these failures.

The text is calculated as an ordinary formula and gives one value. For an array
it is the first element; use
[`evaluate_formula_array`](#evaluate-formula-array-sheet-formula-evaluateformulaarray-sheet-formula-limits)
to get all of them. Each formula that the evaluated one refers to is evaluated
once, except for those that
[`calculate_all`](#calculate-all-calculateall-limits) does not recalculate,
which read as their stored result. In a 1904 workbook, a date result is a 1900
serial like every date value of the API, while a number computed from a date,
such as `A1+0`, is the stored 1904 number.

**Rust:**

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
wb.set_cell_value("Sheet1", "A1", CellValue::Number(10.0))?;
wb.set_cell_value("Sheet1", "A2", CellValue::Number(20.0))?;

let result: CellValue = wb.evaluate_formula("Sheet1", "SUM(A1:A2)")?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellValue("Sheet1", "A1", 10);
wb.setCellValue("Sheet1", "A2", 20);

const result = wb.evaluateFormula("Sheet1", "SUM(A1:A2)");
// returns: string | number | boolean | DateValue | null
~~~~

### `evaluate_formula_array(sheet, formula)` / `evaluateFormulaArray(sheet, formula, limits?)`

Evaluate a formula as an array formula and return every element of its result,
row by row: `Vec<Vec<CellValue>>` in Rust and `CellValue[][]` in TypeScript. A
single value is one row with one element. A blank element is `CellValue::Empty`
or `null`. Errors are those of `evaluate_formula`, and a result with more than
2,097,152 elements is an error. In Rust, use
`evaluate_formula_array_with_limits` to pass explicit `FormulaLimits`.

The same text can give different values as an ordinary and as an array formula,
in Excel as well. With 1, 2, 3 in `A1:A3`, `SUM(A1:A3*2)` is 12 here. An
ordinary formula multiplies only the cell in its own row, and
`evaluate_formula`, which has no row, uses the first cell and returns 2.

**Rust:**

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
for (row, value) in [(1, 1), (2, 2), (3, 3)] {
    wb.set_cell_value("Sheet1", &format!("A{row}"), CellValue::from(value))?;
}

let doubled = wb.evaluate_formula_array("Sheet1", "A1:A3*2")?;
assert_eq!(doubled.len(), 3);
assert_eq!(doubled[2][0], CellValue::Number(6.0));
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setSheetData("Sheet1", [[1], [2], [3]]);

const doubled = wb.evaluateFormulaArray("Sheet1", "A1:A3*2");
// [[2], [4], [6]]
~~~~

### `calculate_all()` / `calculateAll(limits?)`

Recalculate all formula cells across every sheet and write the computed results
back into the cells. SheetKit builds a dependency graph and evaluates formulas
in topological order using Kahn's algorithm. In Rust, use
`calculate_all_with_limits` to pass explicit `FormulaLimits`.

A formula that SheetKit cannot calculate keeps the result stored in the file,
and other formulas read that result. Examples are unknown functions, references
to other workbooks, and data tables. The result can be out of date, and SheetKit
does not report which cells were kept. Without a stored result, an unknown
function or name gives `#NAME?` and any other formula of this kind `#VALUE!`.
See
[Known Limitations](../guide/known-limitations.md#some-formulas-keep-the-result-stored-in-the-file)
for the full list. Cells that share a filled-down formula are calculated like
any other formula.

An array formula over several cells is calculated once and gives all of them
their values. A result of one row or one column repeats, a cell without an
element is `#N/A`, and further elements are dropped. A cell that belongs to such
a formula, entered in Excel with Ctrl+Shift+Enter, cannot be written on its
own: `set_cell_value` / `setCellValue` and the other setters return
`InvalidArgument` unless they also write the first cell, which replaces the
formula.

Excel does not open a file with a cell that holds `#CALC!`, `#SPILL!`,
`#FIELD!`, `#BLOCKED!`, `#UNKNOWN!`, `#CONNECT!`, or `#PYTHON!`. A formula cell
stores `#VALUE!` for these results, while other formulas still read the real
code.

A dynamic array that Excel stored, such as `FILTER` or `SORT` with its spilled
cells, is recalculated with its current size: new cells get values, and cells
that the result left become blank. Formulas that read these cells follow in the
same call. A cell with content, also an empty text, blocks a result of several
cells, and so do a table, another array, the edge of the sheet, and merged
cells outside the range that the file stores for the array. A cell that only
has a style does not. Formulas that read the first cell then see `#SPILL!`, and
the cell stores `#VALUE!`. An array whose size is random, as in
`SEQUENCE(RANDBETWEEN(2,60))`, keeps its stored cells. A write into a cell that
a dynamic array fills is accepted, as in Excel, and blocks the array until that
cell is cleared and the workbook calculated again. Clearing a filled cell
changes nothing. A write into the first cell replaces the formula and clears
the other cells. A dynamic array that reads its own cells is a circular
reference. When arrays that depend on each other do not settle within 16
passes, all dynamic arrays of the workbook keep their stored results. In rare
cases such arrays end the calculation with a circular reference error, although
their final sizes have no cycle.

**Rust:**

~~~~ rust
wb.calculate_all()?;
~~~~

**TypeScript:**

~~~~ typescript
wb.calculateAll();
~~~~

Circular references return `Error::CircularReference`
(`circular reference detected at ...`). `calculate_all` / `calculateAll` counts
the references of every branch, so `IF(FALSE,A1,1)` in `A1` is circular. When a
function such as `SUM` takes its range from `INDEX`, constant row and column
numbers count as if the selected range were written. With calculated numbers,
only the cells that are read can make a cycle. `ROW`,
`ROWS`, `COLUMN`, and `COLUMNS` do not depend on the cells of their reference.
A chain of formula cells can have any length; within one formula, evaluation
recursion is capped at 1,024 levels. On WebAssembly, a weighted stack cap
applies as well; see
[Formula evaluation depth is capped on WebAssembly](../guide/known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).


Comparison and conversion rules
-------------------------------

 -  Numbers are compared at 15 significant digits, so `0.1+0.2=0.3` is `TRUE`.
    This applies to comparison operators, `SWITCH`, and criteria. Lookups,
    `MODE`, and `RANK` compare the exact value, so `MATCH(0.1+0.2,A1:A9,0)`
    does not find a cell that holds 0.3.
 -  When the last `+` or `-` of a formula leaves only a rounding error, the
    result is 0: `0.1+0.2-0.3` is 0, but `(0.1+0.2-0.3)` is 5.55E-17. `SUM` and
    `AVERAGE` do the same with their last addition.
 -  Digits after the 15th of a number written in a formula count as 0.
 -  Text is compared without regard to letter case in any script, and `"ß"`
    equals `"ss"`.
 -  Where a number is expected, text such as `"12%"`, `"1,234"`, `"(5)"`,
    `"$5"`, `"12:30"`, `"2024-01-02"`, `"1/2/2024"` (January 2), and
    `"2 Jan 2024"` is converted. The same forms are read on every computer; see
    [Results that depend on the region](../guide/excel-compatibility.md#results-that-depend-on-the-region).
    Text in a cell of a range, as in `SUM(A1:A9)`, is not converted. Text such
    as `"nan"` or `"inf"` is not a number.
 -  Text positions and lengths count UTF-16 code units: `LEN("😀")` is 2.
    `LEFT` and `RIGHT` count such a character as 1.
 -  A number joined to text uses at most 15 significant digits: `1E20&""` is
    `1E+20`. Numbers are written out up to a length of 20 characters. `&`
    and `CONCATENATE` cut their result at 32,767 code units, while functions
    such as `CONCAT` and `REPT` return `#VALUE!` for longer text.
 -  `ROUND`, `ROUNDUP`, `ROUNDDOWN`, and `INT` work on the value at 15
    significant digits, so `ROUND(1.005,2)` is `1.01` and `INT(4.1*100)` is
    `410`. `MOD` uses the exact values.
 -  Where an argument must be an integer, the fraction is cut off. `LEFT`,
    `RIGHT`, `INDEX`, `VLOOKUP`, `ROUND`, `DATE`, and many others first take a
    number at most 2.4E-7 below an integer as that integer, so
    `LEFT("abcdef",3-1E-9)` is `abc`. `MID`, `CHOOSE`, `OFFSET`, `ROUNDUP`,
    `TRUNC`, and `EDATE` do not: `CHOOSE(3-1E-9,"a","b","c")` is `b`. `LARGE`
    rounds its position up and `SMALL` down.
 -  A function returns the first error among its arguments. Branches that `IF`,
    `IFS`, `CHOOSE`, `SWITCH`, or `IFERROR` does not take are not evaluated.
 -  `AND`, `OR`, and `XOR` ignore blank cells and text other than `"TRUE"` and
    `"FALSE"`. They return `#VALUE!` when no logical value is left. Every
    argument is evaluated, so `OR(TRUE,1/0)` is `#DIV/0!`.
 -  Criteria with `<`, `<=`, `>`, or `>=` match only cells of the same type as
    the operand: `"<5"` matches numbers and `"<b"` matches text. `"*"` matches
    only text. Criteria such as `">=2/1/2024"` compare dates.
 -  Dates follow Excel's 1900 calendar: `DAY(0)` is `0` and `DATE(1900,2,29)`
    is `60`. A number outside the date system is `#NUM!`. Date functions round
    to the nearest second before they separate the day from the time. Date
    functions and criteria use the date system of the workbook.
 -  Exact `MATCH`, `VLOOKUP`, and `HLOOKUP` of a text value accept the wildcards
    `*` and `?`. Write `~*`, `~?`, or `~~` for the characters themselves.
 -  Approximate lookups search in halves and compare only values of the same
    type, so the list must be sorted.
 -  `SUMIF` and `AVERAGEIF` give the last range the shape of the first one,
    starting from its top-left cell. `calculate_all` / `calculateAll` counts
    every formula cell of that shape towards `operation_dependency_edges`, also
    for a call in a branch that is not taken. A short last range such as `B1`
    in `SUMIF(C1:C10000,1,B1)` therefore costs as much as `B1:B10000`. The
    ranges of `SUMIFS`, `COUNTIFS`, and `AVERAGEIFS` must have the same shape.
 -  Sheet names match in any letter case.


Names, tables, and array syntax
-------------------------------

Formulas can use the following besides functions, cells, and ranges:

| Syntax                                      | Example                                  |
| ------------------------------------------- | ---------------------------------------- |
| Array constant                              | `SUM({1,2;3,4})`                         |
| Defined name, of the workbook or of a sheet | `Rate*2`, `Jan!Rate`                     |
| Structured reference                        | `SUM(Sales[Qty])`, `[@Qty]*2`            |
| Reference over several sheets               | `SUM(Jan:Mar!A1)`                        |
| Intersection and union                      | `SUM(A1:B2 B2:C3)`, `SUM((A1:A2,C1:C2))` |
| Range from a calculated reference           | `SUM(A1:INDEX(A:A,5))`                   |
| Call of a function value                    | `LAMBDA(x,x+1)(4)`                       |
| One value of a range or an array            | `@A1:A3`                                 |
| Cells that the array in D1 fills            | `SUM(D1#)`                               |

An ordinary formula in a cell treats a range where one value is expected as
Excel did before dynamic arrays: it takes the cell in the formula's row or
column. `SUM(A1:A3*2)` in row 2 is therefore `A2*2`. Functions such as
`SUMPRODUCT`, `LOOKUP`, `INDEX`, and `MMULT` calculate every element of their
array arguments also in an ordinary formula, and array constants always spread.

`TAKE`, `DROP`, `XLOOKUP`, `IFS`, `SWITCH`, and `A1#` can select several cells.
As the whole of an ordinary formula, they give the cell in the formula's row or
column. Inside an argument that accepts several values, all cells count:
`SUM(SWITCH(1,1,A1:A2)*2)` uses both.

`@` takes the cell in the formula's row or column from a range, and the first
element from an array. It is `#VALUE!` when no cell is in line, for a range with
several rows and columns, and for a union.

`A1#` stands for the cells that the dynamic array in `A1` fills now. For an
array formula entered with Ctrl+Shift+Enter it is the whole range if `A1` is
its first cell, and for an ordinary formula the cell itself. It is `#REF!` for
a constant, a blank cell, another cell of an array, a range, and a union.
`INDIRECT("A1#")` works for dynamic arrays only. You can write both
operators in a formula. As in a file from Excel, `@A1:A3` is stored and read
back as `_xlfn.SINGLE(A1:A3)`, and `A1#` as `_xlfn.ANCHORARRAY(A1)`.

References to the current row of a table also get the form that Excel stores:
`Sales[@Qty]` becomes `Sales[[#This Row],[Qty]]`. `[@Qty]` and `[Qty]`, which
are valid in cells of the table only, get the name of the table as well. Stream
writers do not know the tables of the workbook and store `[@Qty]` as typed, so
write the table name there.

### Function names in the file

Excel stores functions newer than Excel 2007 with a prefix, as in `_xlfn.IFS`,
and shows `#NAME?` for the plain name. SheetKit adds the prefix when you write a
formula to a cell, a stream, a defined name, a data validation, or a conditional
format, so `get_cell_value` / `getCellValue` returns `_xlfn.IFS(1,2)` after you
set `IFS(1,2)`. Both forms calculate the same. Formulas of opened files are not
changed.

White space between the name of a function and its parenthesis is removed at the
same time, because Excel reads `SUM (A1:A2)` in a file as `#NAME?` and does not
open a file with `SUBTOTAL (9,A1:A2)`. Between references it stays, as in
`A1:B2 (B1:C3)`, where it is the intersection. `LOG10 (A1)` stays as well,
because `LOG10` is also a cell.

A formula with a number whose exponent is outside -309 to 307, such as `1E308`,
is refused with `InvalidArgument`, because Excel reports a file that contains it
as damaged. `evaluate_formula` / `evaluateFormula` accepts such a number.


Whole-column and whole-row references
-------------------------------------

Formulas support whole-column references (`A:A`, `$A:$C`, `b:a`, `Sheet1!A:B`,
`'My Sheet'!$B:$B`) and whole-row references (`1:1`, `$2:3`, `Sheet1!1:3`). A
column range spans rows 1 through 1,048,576, and a row range spans columns `A`
through `XFD`, so `ROWS(A:A)` returns 1,048,576 and `COLUMNS(1:1)` returns
16,384.

Columns past `XFD` (such as `XFE:XFE`), row `0`, rows past 1,048,576, and mixed
bounds (`A:B1`, `A:1`, `1:2A`) fail to parse.

**Rust:**

~~~~ rust
let total = wb.evaluate_formula("Sheet1", "SUM(A:A)")?;
let hits = wb.evaluate_formula("Sheet1", "COUNTIF(Data!B:B,\">100\")")?;
~~~~

**TypeScript:**

~~~~ typescript
const total = wb.evaluateFormula("Sheet1", "SUM(A:A)");
const hits = wb.evaluateFormula("Sheet1", 'COUNTIF(Data!B:B,">100")');
~~~~

Regardless of trust level, range evaluation visits only cells that hold values.
`FormulaLimits` counts a range of more than 65,536 cells by its used cells, as
described in [Formula limits](#formula-limits).


Blank cells in formulas
-----------------------

Blank cell handling matches Excel's rules across criteria functions, lookups,
comparisons, and implicit intersection:

 -  **Criteria functions**: `""` matches blank cells and empty text, `"="`
    matches only blank cells, and `"<>"` matches every non-blank cell. With an
    operand, a blank cell matches only `<>`.
 -  **Lookups**: a blank lookup value evaluates to `0`, and lookup functions
    skip blank cells in the lookup range.
 -  **Results and comparisons**: a formula whose result is blank stores `0`,
    and comparisons treat a blank cell as `0`, `""`, or `FALSE` according to
    the other operand.
 -  **Ranges in single-value positions**: when a formula cell uses a range
    where a scalar is expected (such as `=A1:A5*2`), `calculate_all` /
    `calculateAll` selects the cell intersecting the formula's row or column
    (both for a rectangle) and returns `#VALUE!` when none intersects.
    `evaluate_formula` / `evaluateFormula` has no formula cell and reads the
    first cell of the range.

See
[Blank cells in formulas](../guide/migration-v1-1.md#blank-cells-in-formulas)
for verified examples.


Formula limits                                                 {#formula-limits}
--------------------------------------------------------------------------------

Every formula parse, mutation, and calculation runs under a `FormulaLimits`
budget.

 -  **Rust**: `set_cell_formula_with_limits`, `fill_formula_with_limits`,
    `evaluate_formula_with_limits`, `evaluate_formula_array_with_limits`, and
    `calculate_all_with_limits` accept
    `FormulaLimits` as their last argument. Methods without `_with_limits` use
    `wb.default_formula_limits()`, which selects defaults for the workbook's
    [trust level](../guide/trust-levels.md). `FormulaLimits::secure_default()`
    and `FormulaLimits::default()` return the untrusted defaults, and
    `FormulaLimits::for_trust(trust)` returns the profile for a given `Trust`.
 -  **TypeScript**: `setCellFormula`, `fillFormula`, `evaluateFormula`,
    `evaluateFormulaArray`, and `calculateAll` accept an optional
    `FormulaLimits` object as their last argument. Omitted fields fall back to
    the workbook's defaults. Every provided value must be a non-negative safe
    integer.

`per_formula_*` limits bound a single formula. `operation_*` limits accumulate
over one operation: a full `calculate_all` / `calculateAll`, a single
`evaluate_formula` / `evaluateFormula` call, or one formula mutation
(`set_cell_formula`, `fill_formula`). On an untrusted workbook, any value above
its ceiling fails with a resource-limit error before the operation begins. On a
trusted workbook, explicit values apply without ceilings except
`per_formula_nesting_depth` (max 128) and `per_formula_binary_chain_depth` (max
4,096).

### `FormulaLimits` fields

The table below lists all `FormulaLimits` fields and their Rust and TypeScript
types.

| Field (Rust / TS)                                               | Rust Type | TS Type   | Description                                                                         |
| --------------------------------------------------------------- | --------- | --------- | ----------------------------------------------------------------------------------- |
| `per_formula_input_bytes` / `perFormulaInputBytes`              | `u64`     | `number?` | UTF-8 bytes of one formula's text                                                   |
| `per_formula_nesting_depth` / `perFormulaNestingDepth`          | `u64`     | `number?` | Nested functions, parentheses, and unary operators in one formula                   |
| `per_formula_binary_chain_depth` / `perFormulaBinaryChainDepth` | `u64`     | `number?` | Binary operators chained in one formula                                             |
| `per_formula_tokens` / `perFormulaTokens`                       | `u64`     | `number?` | Lexical tokens in one formula                                                       |
| `per_formula_ast_nodes` / `perFormulaAstNodes`                  | `u64`     | `number?` | Parsed syntax-tree nodes in one formula                                             |
| `per_formula_read_bytes` / `perFormulaReadBytes`                | `u64`     | `number?` | Memory one formula may hold from cell reads                                         |
| `per_formula_output_bytes` / `perFormulaOutputBytes`            | `u64`     | `number?` | UTF-8 bytes of one string value built by a formula                                  |
| `operation_input_bytes` / `operationInputBytes`                 | `u64`     | `number?` | Total formula text bytes parsed or scanned                                          |
| `operation_tokens` / `operationTokens`                          | `u64`     | `number?` | Total lexical tokens across all parsed formulas                                     |
| `operation_ast_nodes` / `operationAstNodes`                     | `u64`     | `number?` | Total syntax-tree nodes retained during one calculation                             |
| `operation_range_cells` / `operationRangeCells`                 | `u64`     | `number?` | Total cells of read ranges or targeted by a mutation                                |
| `operation_dependency_edges` / `operationDependencyEdges`       | `u64`     | `number?` | Dependency-graph work between formula cells during calculation                      |
| `operation_ready_queue_ops` / `operationReadyQueueOps`          | `u64`     | `number?` | Ready-queue pushes and pops while ordering formulas (two per formula)               |
| `operation_evaluation_steps` / `operationEvaluationSteps`       | `u64`     | `number?` | Evaluated syntax-tree nodes plus loop steps inside functions                        |
| `operation_match_work` / `operationMatchWork`                   | `u64`     | `number?` | Comparisons, elements that array functions make, and steps of statistical functions |
| `operation_output_bytes` / `operationOutputBytes`               | `u64`     | `number?` | Total string bytes produced by evaluation or written by mutations                   |
| `operation_read_bytes` / `operationReadBytes`                   | `u64`     | `number?` | Total text bytes copied from cells (counted apart from `operation_output_bytes`)    |

### Defaults, trusted profiles, and ceilings

This table shows the untrusted defaults (`FormulaLimits::secure_default()`),
trusted defaults (`FormulaLimits::for_trust(Trust::Trusted)`), and untrusted
hard ceilings for each field.

| Field (Rust / TS)                                               | Default (Untrusted) | Trusted   | Untrusted Ceiling |
| --------------------------------------------------------------- | ------------------- | --------- | ----------------- |
| `per_formula_input_bytes` / `perFormulaInputBytes`              | 32,768              | 32,768    | 65,536            |
| `per_formula_nesting_depth` / `perFormulaNestingDepth`          | 64                  | 128       | 128               |
| `per_formula_binary_chain_depth` / `perFormulaBinaryChainDepth` | 512                 | 4,096     | 4,096             |
| `per_formula_tokens` / `perFormulaTokens`                       | 16,384              | 65,536    | 65,536            |
| `per_formula_ast_nodes` / `perFormulaAstNodes`                  | 16,384              | 32,768    | 32,768            |
| `per_formula_read_bytes` / `perFormulaReadBytes`                | 256 MiB             | Unlimited | 4 GiB             |
| `per_formula_output_bytes` / `perFormulaOutputBytes`            | 1 MiB               | Unlimited | 64 MiB            |
| `operation_input_bytes` / `operationInputBytes`                 | 256 MiB             | Unlimited | 4 GiB             |
| `operation_tokens` / `operationTokens`                          | 268,435,456         | Unlimited | 4,294,967,296     |
| `operation_ast_nodes` / `operationAstNodes`                     | 16,777,216          | Unlimited | 67,108,864        |
| `operation_range_cells` / `operationRangeCells`                 | 268,435,456         | Unlimited | 4,294,967,296     |
| `operation_dependency_edges` / `operationDependencyEdges`       | 67,108,864          | Unlimited | 1,073,741,824     |
| `operation_ready_queue_ops` / `operationReadyQueueOps`          | 8,388,608           | Unlimited | 33,554,432        |
| `operation_evaluation_steps` / `operationEvaluationSteps`       | 67,108,864          | Unlimited | 1,073,741,824     |
| `operation_match_work` / `operationMatchWork`                   | 4,294,967,296       | Unlimited | 68,719,476,736    |
| `operation_output_bytes` / `operationOutputBytes`               | 1 GiB               | Unlimited | 16 GiB            |
| `operation_read_bytes` / `operationReadBytes`                   | 4 GiB               | Unlimited | 64 GiB            |

### Budget accounting and failure behavior

Key accounting rules govern formula budgets:

 -  **Formula count preflight**: `calculate_all` counts formula cells before
    parsing any formula and checks two `operation_ready_queue_ops` per formula.
    Under the untrusted default, one calculation holds at most 4,194,304
    formulas.
 -  **Range cell charging**: before reading a range, SheetKit charges
    `operation_range_cells` and, for each counted cell, one `CellValue` slot (32
    bytes on 64-bit targets) of `per_formula_read_bytes`. A range of up to
    65,536 cells counts with its whole area, blank cells included. A larger
    range, such as `A:D`, counts with its used cells, the stored rows in which
    it has none, and 64 for the read itself. At untrusted defaults, one
    calculation can therefore read a table of 1,000 rows and four columns about
    65,000 times through `A:D`.
 -  **Arrays**: one array has at most 2,097,152 elements, on trusted workbooks
    too. The elements that a calculation produces count towards
    `operation_output_bytes`, and texts in arrays can take a quarter of that
    limit at a time. A function takes at most 16,777,216 numbers from arrays;
    cell ranges do not count.
 -  **Defined names**: every use of a name counts the text of its formula
    towards `operation_input_bytes` and its nodes towards
    `per_formula_ast_nodes`.
 -  **Recursion depth**: evaluation recursion within one formula is capped at
    `1,024` levels on native Rust and Node.js. On WebAssembly, active recursive
    frames also accumulate stack-cost weights against a `2,600` cap to stop
    before trapping the JS engine stack; see
    [Formula evaluation depth is capped on WebAssembly](../guide/known-limitations.md#formula-evaluation-depth-is-capped-on-webassembly).
 -  **Error dimensions**: exceeding a limit returns
    `Error::ResourceLimitExceeded` in Rust (or throws `ResourceLimitError` in
    TypeScript, checked with `isResourceLimitError`). `per_formula_read_bytes`
    reports `retained_bytes`, `per_formula_output_bytes` /
    `operation_output_bytes` / `operation_read_bytes` report `output_bytes`,
    and formula count exhaustion reports `operation_count`. A failed operation
    changes no cell.
 -  **Trust hint**: when an exceeded limit equals an untrusted default, the
    message ends with the [trust hint](../guide/trust-levels.md#the-error-hint).

### Time of one calculation

The limits count work, not time. At the untrusted defaults, one calculation can
take up to about half a minute of CPU time. The slowest formulas found are exact
lookups over arrays: `XMATCH` with 4,000 values in 1,000,000 elements ended
with a limit error after about 25 seconds on an Apple M-series computer. To
stop earlier, lower `operation_match_work` / `operationMatchWork`, and for sums
over many ranges also `operation_range_cells` / `operationRangeCells`. Trusted
workbooks have neither limit.

Because the untrusted defaults allow large workbooks, pass tighter limits when
evaluating untrusted files. See
[Untrusted input](../guide/migration-v1-1.md#untrusted-input) for a
conservative profile.

**Rust:**

~~~~ rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1_000_000,
    operation_output_bytes: 64 * 1024 * 1024,
    ..wb.default_formula_limits()
};
wb.calculate_all_with_limits(limits)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.calculateAll({
  operationRangeCells: 1_000_000,
  operationOutputBytes: 64 * 1024 * 1024,
});
~~~~


Custom cell data providers
--------------------------

In Rust, the evaluator reads cells through
`sheetkit_core::formula::CellDataProvider`. Workbook methods use a built-in
provider; implement `CellDataProvider` to evaluate parsed formulas with
`sheetkit_core::formula::evaluate` against your own data source.

Implementing `occupied_cells` lets the evaluator skip empty cells in large
ranges:

~~~~ rust
fn occupied_cells(
    &self,
    sheet: &str,
    area: CellArea,
    out: &mut Vec<(u32, u32)>,
) -> Result<OccupiedCells>;
~~~~

An implementation appends to `out`, in row-major order (row, then column), the
`(col, row)` coordinate of every cell in `area` (an inclusive 1-based
`CellArea`) that can read as anything other than `CellValue::Empty`, then
returns `OccupiedCells::Listed`. Any omitted position must read as `Empty` and
must not hold a formula; extra positions are permitted. Grow `out` with
`try_reserve` and return an error if allocation fails.

The default implementation returns `OccupiedCells::Unsupported`, causing the
evaluator to call `get_cell` for every coordinate in the area (17,179,869,184
calls for a whole-sheet range). Implement `occupied_cells` whenever your
formulas evaluate large or whole-column ranges.

Some low-level public helpers (`Evaluator::expand_range`,
`Evaluator::flatten_args_to_values`,
`functions::collect_criteria_range_values`, `build_dependency_graph`, and
`build_dependency_graph_from_parsed`) still scan every coordinate of a range.
The built-in formula functions and `calculate_all` do not use those helpers.
`flatten_args_to_values` and `collect_criteria_range_values` are deprecated
since 1.3, and the two graph functions are planned for removal in 2.0.

A custom provider evaluates in the 1900 date system. Call
`Evaluator::with_date_system` to use the 1904 system. A range whose two ends
name different sheets is `#REF!`.


Supported functions
-------------------

SheetKit calculates 480 functions. Function names are case-insensitive, and
an unknown name evaluates to `#NAME?`. Arguments and results are those of Excel;
[Excel Compatibility](../guide/excel-compatibility.md#differences-found-with-excel-16-118)
lists the results that differ, and
[Known Limitations](../guide/known-limitations.md#some-formulas-keep-the-result-stored-in-the-file)
the functions of Excel that are missing.

### Math and trigonometry

`ABS`, `ACOS`, `ACOSH`, `ACOT`, `ACOTH`, `AGGREGATE`, `ARABIC`, `ASIN`, `ASINH`,
`ATAN`, `ATAN2`, `ATANH`, `BASE`, `CEILING`, `CEILING.MATH`, `CEILING.PRECISE`,
`COMBIN`, `COMBINA`, `COS`, `COSH`, `COT`, `COTH`, `CSC`, `CSCH`, `DECIMAL`,
`DEGREES`, `EVEN`, `EXP`, `FACT`, `FACTDOUBLE`, `FLOOR`, `FLOOR.MATH`,
`FLOOR.PRECISE`, `GCD`, `INT`, `ISO.CEILING`, `LCM`, `LN`, `LOG`, `LOG10`,
`MDETERM`, `MINVERSE`, `MMULT`, `MOD`, `MROUND`, `MULTINOMIAL`, `MUNIT`, `ODD`,
`PERCENTOF`, `PI`, `POWER`, `PRODUCT`, `QUOTIENT`, `RADIANS`, `RAND`,
`RANDARRAY`, `RANDBETWEEN`, `ROMAN`, `ROUND`, `ROUNDDOWN`, `ROUNDUP`, `SEC`,
`SECH`, `SEQUENCE`, `SERIESSUM`, `SIGN`, `SIN`, `SINH`, `SQRT`, `SQRTPI`,
`SUBTOTAL`, `SUM`, `SUMIF`, `SUMIFS`, `SUMPRODUCT`, `SUMSQ`, `SUMX2MY2`,
`SUMX2PY2`, `SUMXMY2`, `TAN`, `TANH`, `TRUNC`

### Statistical

`AVEDEV`, `AVERAGE`, `AVERAGEA`, `AVERAGEIF`, `AVERAGEIFS`, `BETA.DIST`,
`BETA.INV`, `BETADIST`, `BETAINV`, `BINOM.DIST`, `BINOM.DIST.RANGE`,
`BINOM.INV`, `BINOMDIST`, `CHIDIST`, `CHIINV`, `CHISQ.DIST`, `CHISQ.DIST.RT`,
`CHISQ.INV`, `CHISQ.INV.RT`, `CHISQ.TEST`, `CHITEST`, `CONFIDENCE`,
`CONFIDENCE.NORM`, `CONFIDENCE.T`, `CORREL`, `COUNT`, `COUNTA`, `COUNTBLANK`,
`COUNTIF`, `COUNTIFS`, `COVAR`, `COVARIANCE.P`, `COVARIANCE.S`, `CRITBINOM`,
`DEVSQ`, `EXPON.DIST`, `EXPONDIST`, `F.DIST`, `F.DIST.RT`, `F.INV`, `F.INV.RT`,
`F.TEST`, `FDIST`, `FINV`, `FISHER`, `FISHERINV`, `FORECAST`, `FORECAST.LINEAR`,
`FREQUENCY`, `FTEST`, `GAMMA`, `GAMMA.DIST`, `GAMMA.INV`, `GAMMADIST`,
`GAMMAINV`, `GAMMALN`, `GAMMALN.PRECISE`, `GAUSS`, `GEOMEAN`, `GROWTH`,
`HARMEAN`, `HYPGEOM.DIST`, `HYPGEOMDIST`, `INTERCEPT`, `KURT`, `LARGE`,
`LINEST`, `LOGEST`, `LOGINV`, `LOGNORM.DIST`, `LOGNORM.INV`, `LOGNORMDIST`,
`MAX`, `MAXA`, `MAXIFS`, `MEDIAN`, `MIN`, `MINA`, `MINIFS`, `MODE`, `MODE.MULT`,
`MODE.SNGL`, `NEGBINOM.DIST`, `NEGBINOMDIST`, `NORM.DIST`, `NORM.INV`,
`NORM.S.DIST`, `NORM.S.INV`, `NORMDIST`, `NORMINV`, `NORMSDIST`, `NORMSINV`,
`PEARSON`, `PERCENTILE`, `PERCENTILE.EXC`, `PERCENTILE.INC`, `PERCENTRANK`,
`PERCENTRANK.EXC`, `PERCENTRANK.INC`, `PERMUT`, `PERMUTATIONA`, `PHI`,
`POISSON`, `POISSON.DIST`, `PROB`, `QUARTILE`, `QUARTILE.EXC`, `QUARTILE.INC`,
`RANK`, `RANK.AVG`, `RANK.EQ`, `RSQ`, `SKEW`, `SKEW.P`, `SLOPE`, `SMALL`,
`STANDARDIZE`, `STDEV`, `STDEV.P`, `STDEV.S`, `STDEVA`, `STDEVP`, `STDEVPA`,
`STEYX`, `T.DIST`, `T.DIST.2T`, `T.DIST.RT`, `T.INV`, `T.INV.2T`, `T.TEST`,
`TDIST`, `TINV`, `TREND`, `TRIMMEAN`, `TTEST`, `VAR`, `VAR.P`, `VAR.S`, `VARA`,
`VARP`, `VARPA`, `WEIBULL`, `WEIBULL.DIST`, `Z.TEST`, `ZTEST`

### Logical and LAMBDA

`AND`, `BYCOL`, `BYROW`, `FALSE`, `IF`, `IFERROR`, `IFNA`, `IFS`, `LAMBDA`,
`LET`, `MAKEARRAY`, `MAP`, `NOT`, `OR`, `REDUCE`, `SCAN`, `SWITCH`, `TRUE`,
`XOR`

### Lookup, reference, and arrays

`ADDRESS`, `AREAS`, `CHOOSE`, `CHOOSECOLS`, `CHOOSEROWS`, `COLUMN`, `COLUMNS`,
`DROP`, `EXPAND`, `FILTER`, `FORMULATEXT`, `HLOOKUP`, `HSTACK`, `HYPERLINK`,
`INDEX`, `INDIRECT`, `LOOKUP`, `MATCH`, `OFFSET`, `ROW`, `ROWS`, `SORT`,
`SORTBY`, `TAKE`, `TOCOL`, `TOROW`, `TRANSPOSE`, `TRIMRANGE`, `UNIQUE`,
`VLOOKUP`, `VSTACK`, `WRAPCOLS`, `WRAPROWS`, `XLOOKUP`, `XMATCH`

### Text

`ARRAYTOTEXT`, `BAHTTEXT`, `CHAR`, `CLEAN`, `CODE`, `CONCAT`, `CONCATENATE`,
`EXACT`, `FIND`, `FIXED`, `LEFT`, `LEN`, `LOWER`, `MID`, `NUMBERVALUE`,
`PROPER`, `REPLACE`, `REPT`, `RIGHT`, `SEARCH`, `SUBSTITUTE`, `T`, `TEXT`,
`TEXTAFTER`, `TEXTBEFORE`, `TEXTJOIN`, `TEXTSPLIT`, `TRIM`, `UNICHAR`,
`UNICODE`, `UPPER`, `VALUE`, `VALUETOTEXT`

### Date and time

`DATE`, `DATEDIF`, `DATEVALUE`, `DAY`, `DAYS`, `DAYS360`, `EDATE`, `EOMONTH`,
`HOUR`, `ISOWEEKNUM`, `MINUTE`, `MONTH`, `NETWORKDAYS`, `NETWORKDAYS.INTL`,
`NOW`, `SECOND`, `TIME`, `TIMEVALUE`, `TODAY`, `WEEKDAY`, `WEEKNUM`, `WORKDAY`,
`WORKDAY.INTL`, `YEAR`, `YEARFRAC`

### Information

`CELL`, `ERROR.TYPE`, `ISBLANK`, `ISERR`, `ISERROR`, `ISEVEN`, `ISFORMULA`,
`ISLOGICAL`, `ISNA`, `ISNONTEXT`, `ISNUMBER`, `ISODD`, `ISOMITTED`, `ISREF`,
`ISTEXT`, `N`, `NA`, `SHEET`, `SHEETS`, `TYPE`

### Financial

`ACCRINT`, `ACCRINTM`, `AMORDEGRC`, `AMORLINC`, `COUPDAYBS`, `COUPDAYS`,
`COUPDAYSNC`, `COUPNCD`, `COUPNUM`, `COUPPCD`, `CUMIPMT`, `CUMPRINC`, `DB`,
`DDB`, `DISC`, `DOLLARDE`, `DOLLARFR`, `DURATION`, `EFFECT`, `FV`, `FVSCHEDULE`,
`INTRATE`, `IPMT`, `IRR`, `ISPMT`, `MDURATION`, `MIRR`, `NOMINAL`, `NPER`,
`NPV`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `PDURATION`, `PMT`,
`PPMT`, `PRICE`, `PRICEDISC`, `PRICEMAT`, `PV`, `RATE`, `RECEIVED`, `RRI`,
`SLN`, `SYD`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `VDB`, `XIRR`, `XNPV`,
`YIELD`, `YIELDDISC`, `YIELDMAT`

### Engineering

`BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`, `BIN2DEC`, `BIN2HEX`, `BIN2OCT`,
`BITAND`, `BITLSHIFT`, `BITOR`, `BITRSHIFT`, `BITXOR`, `COMPLEX`, `CONVERT`,
`DEC2BIN`, `DEC2HEX`, `DEC2OCT`, `DELTA`, `ERF`, `ERF.PRECISE`, `ERFC`,
`ERFC.PRECISE`, `GESTEP`, `HEX2BIN`, `HEX2DEC`, `HEX2OCT`, `IMABS`, `IMAGINARY`,
`IMARGUMENT`, `IMCONJUGATE`, `IMCOS`, `IMCOSH`, `IMCOT`, `IMCSC`, `IMCSCH`,
`IMDIV`, `IMEXP`, `IMLN`, `IMLOG10`, `IMLOG2`, `IMPOWER`, `IMPRODUCT`, `IMREAL`,
`IMSEC`, `IMSECH`, `IMSIN`, `IMSINH`, `IMSQRT`, `IMSUB`, `IMSUM`, `IMTAN`,
`OCT2BIN`, `OCT2DEC`, `OCT2HEX`

### Database

`DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`,
`DSTDEVP`, `DSUM`, `DVAR`, `DVARP`

### Notes on single functions

 -  `CELL` knows the types `address`, `col`, `row`, `contents`, and `type`;
    `address` works only for a cell of the same sheet.
 -  `DATE` returns `#NUM!` when the resulting date is before `1899-12-31`
    (serial `0`) or after `9999-12-31`, and for a month before January 1900.
    `DATE(1900, 1, 0)` returns `0`. A negative month or day with a fraction is
    rounded down. As in
    Excel, a day outside -32768 to 32767 counts as 32767.
 -  `LAMBDA` can call itself through a defined name, at most 5,001 calls deep.
 -  `RAND`, `RANDBETWEEN`, and `RANDARRAY` give new values in every calculation.
 -  In `PMT`, `PV`, `FV`, `NPER`, `RATE`, `IPMT`, and `PPMT`, every payment type
    except 0 means payments at the beginning of the period.
 -  `TEXT` returns `#VALUE!` for a format code of more than 255 UTF-16 code
    units.
 -  `XMATCH` and `XLOOKUP` do not support match mode 3 (regular expressions).

### `TODAY` and `NOW`

`TODAY()` and `NOW()` resolve the local time zone through
`jiff::tz::TimeZone::system()`:

 -  **Five-minute cache**: a successful lookup is cached for up to five
    minutes. Set `TZ` before starting the process to avoid reusing a previously
    cached zone.
 -  **Lookup order**: on a cache miss, `jiff` checks `TZ` first (including on
    Windows) before falling back to the platform setting, resolving names
    against its selected time-zone database (which may be bundled).
 -  **Fallback behavior**: an unresolvable `TZ` or a failed platform lookup is
    not cached and yields `Etc/Unknown`, which behaves as UTC.
 -  **Platform notes**: on Windows, `jiff` maps Windows time-zone keys to IANA
    zones; behavior with automatic daylight-saving adjustment disabled has not
    been verified.
 -  **Clock bounds**: system clocks before 1970 or outside `jiff`'s instant
    range (`-009999-01-02T01:59:59Z` through `9999-12-30T22:00:00.999999999Z`)
    return `#NUM!`.
