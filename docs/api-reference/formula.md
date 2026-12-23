Formula evaluation
==================

SheetKit parses formulas with a nom-based parser and evaluates them against
workbook data or a custom `CellDataProvider`. The evaluator supports 164 Excel
functions across nine categories.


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

| Result    | Cause                                                                                                            |
| --------- | ---------------------------------------------------------------------------------------------------------------- |
| `#NAME?`  | Unknown function or name. Defined names are not resolved, and neither is text such as `Rate1` that names no cell |
| `#VALUE!` | Wrong number of arguments, or text where a number is needed                                                      |
| `#REF!`   | Reference to a sheet that does not exist, or to cells outside the grid                                           |
| `#NUM!`   | Result that is not a finite number, or an argument outside the function's domain                                 |
| Any code  | An error cell or error argument that the formula reads                                                           |

Syntax errors, circular references, and exceeded limits return `Err` in Rust and
throw in TypeScript. `IFERROR` and `IFNA` handle the results in the table but
not these failures.

Each formula that the evaluated one refers to is evaluated once, except for
those that [`calculate_all`](#calculate-all-calculateall-limits) does not
recalculate, which read as their stored result. In a 1904 workbook, a date
result is a 1900 serial like every date value of the API, while a number
computed from a date, such as `A1+0`, is the stored 1904 number.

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

### `calculate_all()` / `calculateAll(limits?)`

Recalculate all formula cells across every sheet and write the computed results
back into the cells. SheetKit builds a dependency graph and evaluates formulas
in topological order using Kahn's algorithm. In Rust, use
`calculate_all_with_limits` to pass explicit `FormulaLimits`.

A formula that SheetKit cannot calculate keeps the result stored in the file,
and other formulas read that result. Examples are unknown functions, defined
names, structured references, array constants, references to other workbooks,
and formulas that need array evaluation. The result can be out of date, and
SheetKit does not report which cells were kept. See
[Known Limitations](../guide/known-limitations.md#some-formulas-keep-the-result-stored-in-the-file)
for the full list. Cells that share a filled-down formula are calculated like
any other formula.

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
 -  Text is compared without regard to letter case in any script.
 -  A number joined to text uses at most 15 significant digits: `1E20&""` is
    `1E+20`. Numbers are written out up to a length of 20 characters.
 -  Text such as `"nan"` or `"inf"` is not a number.
 -  `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `FLOOR`, `CEILING`, and `INT` work on the
    value at 15 significant digits, so `ROUND(1.005,2)` is `1.01` and
    `INT(4.1*100)` is `410`. `MOD` uses the exact values.
 -  A function returns the first error among its arguments. Branches that `IF`,
    `IFS`, `CHOOSE`, `SWITCH`, or `IFERROR` does not take are not evaluated.
 -  `AND`, `OR`, and `XOR` ignore blank cells and text other than `"TRUE"` and
    `"FALSE"`. They return `#VALUE!` when no logical value is left. Every
    argument is evaluated, so `OR(TRUE,1/0)` is `#DIV/0!`.
 -  Criteria with `<`, `<=`, `>`, or `>=` match only cells of the same type as
    the operand: `"<5"` matches numbers and `"<b"` matches text. `"*"` matches
    only text.
 -  Dates follow Excel's 1900 calendar: `DAY(0)` is `0` and `DATE(1900,2,29)`
    is `60`. A number outside the date system is `#NUM!`. Date functions round
    to the nearest second before they separate the day from the time.
 -  Exact `MATCH`, `VLOOKUP`, and `HLOOKUP` of a text value accept the wildcards
    `*` and `?`. Write `~*`, `~?`, or `~~` for the characters themselves.
 -  `SUMIF` and `AVERAGEIF` give the last range the shape of the first one,
    starting from its top-left cell. `calculate_all` / `calculateAll` counts
    every formula cell of that shape towards `operation_dependency_edges`, also
    for a call in a branch that is not taken. A short last range such as `B1`
    in `SUMIF(C1:C10000,1,B1)` therefore costs as much as `B1:B10000`.
 -  Criteria such as `">=2/1/2024"` compare dates. `YYYY-MM-DD` and `MM/DD/YYYY`
    are recognized.
 -  Sheet names match in any letter case. The function prefixes `_xlfn.` and
    `_xlws.` are ignored.
 -  Date functions and criteria use the date system of the workbook.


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
However, `FormulaLimits` still charges each range by its rectangular area
before reading any cell, as described in [Formula limits](#formula-limits).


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
    `evaluate_formula_with_limits`, and `calculate_all_with_limits` accept
    `FormulaLimits` as their last argument. Methods without `_with_limits` use
    `wb.default_formula_limits()`, which selects defaults for the workbook's
    [trust level](../guide/trust-levels.md). `FormulaLimits::secure_default()`
    and `FormulaLimits::default()` return the untrusted defaults, and
    `FormulaLimits::for_trust(trust)` returns the profile for a given `Trust`.
 -  **TypeScript**: `setCellFormula`, `fillFormula`, `evaluateFormula`, and
    `calculateAll` accept an optional `FormulaLimits` object as their last
    argument. Omitted fields fall back to the workbook's defaults. Every
    provided value must be a non-negative safe integer.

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

| Field (Rust / TS)                                               | Rust Type | TS Type   | Description                                                                      |
| --------------------------------------------------------------- | --------- | --------- | -------------------------------------------------------------------------------- |
| `per_formula_input_bytes` / `perFormulaInputBytes`              | `u64`     | `number?` | UTF-8 bytes of one formula's text                                                |
| `per_formula_nesting_depth` / `perFormulaNestingDepth`          | `u64`     | `number?` | Nested functions, parentheses, and unary operators in one formula                |
| `per_formula_binary_chain_depth` / `perFormulaBinaryChainDepth` | `u64`     | `number?` | Binary operators chained in one formula                                          |
| `per_formula_tokens` / `perFormulaTokens`                       | `u64`     | `number?` | Lexical tokens in one formula                                                    |
| `per_formula_ast_nodes` / `perFormulaAstNodes`                  | `u64`     | `number?` | Parsed syntax-tree nodes in one formula                                          |
| `per_formula_read_bytes` / `perFormulaReadBytes`                | `u64`     | `number?` | Memory one formula may hold from cell reads, charged by range area               |
| `per_formula_output_bytes` / `perFormulaOutputBytes`            | `u64`     | `number?` | UTF-8 bytes of one string value built by a formula                               |
| `operation_input_bytes` / `operationInputBytes`                 | `u64`     | `number?` | Total formula text bytes parsed or scanned                                       |
| `operation_tokens` / `operationTokens`                          | `u64`     | `number?` | Total lexical tokens across all parsed formulas                                  |
| `operation_ast_nodes` / `operationAstNodes`                     | `u64`     | `number?` | Total syntax-tree nodes retained during one calculation                          |
| `operation_range_cells` / `operationRangeCells`                 | `u64`     | `number?` | Total cells in read range areas or targeted by a mutation                        |
| `operation_dependency_edges` / `operationDependencyEdges`       | `u64`     | `number?` | Dependency-graph work between formula cells during calculation                   |
| `operation_ready_queue_ops` / `operationReadyQueueOps`          | `u64`     | `number?` | Ready-queue pushes and pops while ordering formulas (two per formula)            |
| `operation_evaluation_steps` / `operationEvaluationSteps`       | `u64`     | `number?` | Evaluated syntax-tree nodes plus loop steps inside functions                     |
| `operation_match_work` / `operationMatchWork`                   | `u64`     | `number?` | Wildcard and criteria matching work                                              |
| `operation_output_bytes` / `operationOutputBytes`               | `u64`     | `number?` | Total string bytes produced by evaluation or written by mutations                |
| `operation_read_bytes` / `operationReadBytes`                   | `u64`     | `number?` | Total text bytes copied from cells (counted apart from `operation_output_bytes`) |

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
 -  **Range area charging**: before reading any cell in a range, SheetKit
    charges one unit of `operation_range_cells` and one `CellValue` slot (32
    bytes on 64-bit targets) of `per_formula_read_bytes` per cell in the
    rectangle, including empty cells. On an untrusted workbook, one whole
    column (`1,048,576` cells) costs `1,048,576` range cells and `32 MiB` of
    `per_formula_read_bytes`. At untrusted defaults, one formula can read about
    8 whole columns, one calculation can read about 256, and a whole-sheet
    range (`A1:XFD1048576`) is rejected before any cell is read. A whole row
    costs `16,384` cells.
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


Supported functions (164)
-------------------------

Function names are case-insensitive, and unsupported function names evaluate to
`#NAME?`. Alongside function calls, the evaluator supports cell references
(`A1`, `$B$2`), range references (`A1:C10`), whole-column and whole-row
references (`A:A`, `1:1`), cross-sheet references (`Sheet2!A1`), and standard
operators (`+`, `-`, `*`, `/`, `^`, `&`, and comparison operators).

### Math (24)

| Function      | Description                              |
| ------------- | ---------------------------------------- |
| `SUM`         | Sum of values                            |
| `ABS`         | Absolute value                           |
| `INT`         | Round down to nearest integer            |
| `ROUND`       | Round to a specified number of digits    |
| `MOD`         | Remainder after division                 |
| `POWER`       | Number raised to a power                 |
| `SQRT`        | Positive square root                     |
| `SUMIF`       | Conditional sum                          |
| `SUMIFS`      | Multi-criteria conditional sum           |
| `ROUNDUP`     | Round away from zero                     |
| `ROUNDDOWN`   | Round toward zero                        |
| `CEILING`     | Round up to nearest multiple             |
| `FLOOR`       | Round down to nearest multiple           |
| `SIGN`        | Sign of a number (`-1`, `0`, or `1`)     |
| `RAND`        | Random number between `0` and `1`        |
| `RANDBETWEEN` | Random integer between two bounds        |
| `PI`          | Value of pi                              |
| `LOG`         | Logarithm to a specified base            |
| `LOG10`       | Base-10 logarithm                        |
| `LN`          | Natural logarithm                        |
| `EXP`         | `e` raised to a power                    |
| `PRODUCT`     | Product of values                        |
| `QUOTIENT`    | Integer portion of division              |
| `FACT`        | Factorial of a number (`#NUM!` from 171) |

### Statistical (15)

| Function     | Description                                |
| ------------ | ------------------------------------------ |
| `AVERAGE`    | Arithmetic mean                            |
| `COUNT`      | Count of numeric cells                     |
| `COUNTA`     | Count of non-empty cells                   |
| `MIN`        | Minimum value                              |
| `MAX`        | Maximum value                              |
| `AVERAGEIF`  | Conditional arithmetic mean                |
| `AVERAGEIFS` | Multi-criteria conditional arithmetic mean |
| `COUNTBLANK` | Count of empty cells                       |
| `COUNTIF`    | Conditional cell count                     |
| `COUNTIFS`   | Multi-criteria conditional cell count      |
| `MEDIAN`     | Median value                               |
| `MODE`       | Most frequently occurring value            |
| `LARGE`      | N-th largest value                         |
| `SMALL`      | N-th smallest value                        |
| `RANK`       | Rank of a number in a list                 |

### Logical (11)

| Function  | Description                                           |
| --------- | ----------------------------------------------------- |
| `IF`      | Conditional branch                                    |
| `AND`     | Logical conjunction                                   |
| `OR`      | Logical disjunction                                   |
| `NOT`     | Logical negation                                      |
| `TRUE`    | Logical `TRUE` constant                               |
| `FALSE`   | Logical `FALSE` constant                              |
| `IFERROR` | Fallback value when an expression errors              |
| `IFNA`    | Fallback value when an expression evaluates to `#N/A` |
| `IFS`     | Multi-condition branch                                |
| `SWITCH`  | Value-matched multi-branch selection                  |
| `XOR`     | Exclusive logical disjunction                         |

### Text and conversion (19)

| Function      | Description                                                                                                 |
| ------------- | ----------------------------------------------------------------------------------------------------------- |
| `LEN`         | Character length of text                                                                                    |
| `LOWER`       | Convert text to lowercase                                                                                   |
| `UPPER`       | Convert text to uppercase                                                                                   |
| `TRIM`        | Remove leading, trailing, and repeated spaces (only the space character)                                    |
| `LEFT`        | Leftmost characters                                                                                         |
| `RIGHT`       | Rightmost characters                                                                                        |
| `MID`         | Substring from a starting position                                                                          |
| `CONCATENATE` | Join text strings                                                                                           |
| `CONCAT`      | Join text strings and ranges                                                                                |
| `FIND`        | Case-sensitive substring search                                                                             |
| `SEARCH`      | Case-insensitive substring search                                                                           |
| `SUBSTITUTE`  | Replace matching text occurrences                                                                           |
| `REPLACE`     | Replace characters by position                                                                              |
| `REPT`        | Repeat text a given number of times                                                                         |
| `EXACT`       | Case-sensitive exact comparison                                                                             |
| `T`           | Return text value or empty string                                                                           |
| `PROPER`      | Capitalize the first letter of each word                                                                    |
| `VALUE`       | Convert numeric text to a number                                                                            |
| `TEXT`        | Format a number with a format string; text uses the text section, and logical values give `TRUE` or `FALSE` |

### Information (13)

| Function     | Description                                         |
| ------------ | --------------------------------------------------- |
| `ISNUMBER`   | Test whether a value is a number                    |
| `ISTEXT`     | Test whether a value is text                        |
| `ISBLANK`    | Test whether a cell is blank                        |
| `ISERROR`    | Test whether a value is any error, including `#N/A` |
| `ISERR`      | Test whether a value is an error other than `#N/A`  |
| `ISNA`       | Test whether a value is `#N/A`                      |
| `ISLOGICAL`  | Test whether a value is boolean                     |
| `ISEVEN`     | Test whether a number is even                       |
| `ISODD`      | Test whether a number is odd                        |
| `TYPE`       | Numeric code for a value's data type                |
| `N`          | Convert a value to a number                         |
| `NA`         | Return the `#N/A` error                             |
| `ERROR.TYPE` | Numeric code corresponding to an error value        |

### Date and time (17)

| Function      | Description                                                   |
| ------------- | ------------------------------------------------------------- |
| `DATE`        | Serial date from year, month, and day                         |
| `TODAY`       | Current local date                                            |
| `NOW`         | Current local date and time                                   |
| `YEAR`        | Year component of a date                                      |
| `MONTH`       | Month component of a date                                     |
| `DAY`         | Day of month component of a date                              |
| `HOUR`        | Hour component of a time                                      |
| `MINUTE`      | Minute component of a time                                    |
| `SECOND`      | Second component of a time                                    |
| `DATEDIF`     | Difference between two dates                                  |
| `EDATE`       | Date offset by a number of months                             |
| `EOMONTH`     | Last day of the month after an offset                         |
| `DATEVALUE`   | Parse a date string into a serial number                      |
| `WEEKDAY`     | Day of the week index (return types 1 to 3 and 11 to 17)      |
| `WEEKNUM`     | Week number in the year (return types 1, 2, 11 to 17, and 21) |
| `NETWORKDAYS` | Working days between two dates                                |
| `WORKDAY`     | Date offset by working days                                   |

`DATE` returns `#NUM!` when the resulting date is before `1899-12-31` (serial
`0`) or after `9999-12-31`; `DATE(1900, 1, 0)` returns `0`.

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

### Lookup (11)

| Function  | Description                                                                      |
| --------- | -------------------------------------------------------------------------------- |
| `VLOOKUP` | Vertical table lookup                                                            |
| `HLOOKUP` | Horizontal table lookup                                                          |
| `INDEX`   | Value at a row and column offset; an offset of 0 selects the whole column or row |
| `MATCH`   | Relative position of a matching item                                             |
| `LOOKUP`  | Vector or array lookup                                                           |
| `ROW`     | Row number of a reference                                                        |
| `COLUMN`  | Column number of a reference                                                     |
| `ROWS`    | Number of rows in a reference                                                    |
| `COLUMNS` | Number of columns in a reference                                                 |
| `CHOOSE`  | Select a value from arguments by index                                           |
| `ADDRESS` | Cell address string from row and column numbers                                  |

### Financial (21)

| Function   | Description                                      |
| ---------- | ------------------------------------------------ |
| `FV`       | Future value of an investment                    |
| `PV`       | Present value of an investment                   |
| `NPV`      | Net present value with periodic cash flows       |
| `IRR`      | Internal rate of return with periodic cash flows |
| `PMT`      | Periodic loan payment                            |
| `IPMT`     | Interest portion of a periodic payment           |
| `PPMT`     | Principal portion of a periodic payment          |
| `RATE`     | Interest rate per period                         |
| `NPER`     | Number of payment periods                        |
| `DB`       | Fixed-declining balance depreciation             |
| `DDB`      | Double-declining balance depreciation            |
| `SLN`      | Straight-line depreciation                       |
| `SYD`      | Sum-of-years' digits depreciation                |
| `EFFECT`   | Effective annual interest rate                   |
| `NOMINAL`  | Nominal annual interest rate                     |
| `DOLLARDE` | Convert fractional dollar price to decimal       |
| `DOLLARFR` | Convert decimal dollar price to fractional       |
| `CUMIPMT`  | Cumulative interest paid between two periods     |
| `CUMPRINC` | Cumulative principal paid between two periods    |
| `XNPV`     | Net present value for irregular cash flows       |
| `XIRR`     | Internal rate of return for irregular cash flows |

### Engineering (33)

| Function      | Description                                           |
| ------------- | ----------------------------------------------------- |
| `BIN2DEC`     | Convert binary to decimal                             |
| `BIN2HEX`     | Convert binary to hexadecimal                         |
| `BIN2OCT`     | Convert binary to octal                               |
| `DEC2BIN`     | Convert decimal to binary                             |
| `DEC2HEX`     | Convert decimal to hexadecimal                        |
| `DEC2OCT`     | Convert decimal to octal                              |
| `HEX2BIN`     | Convert hexadecimal to binary                         |
| `HEX2DEC`     | Convert hexadecimal to decimal                        |
| `HEX2OCT`     | Convert hexadecimal to octal                          |
| `OCT2BIN`     | Convert octal to binary                               |
| `OCT2DEC`     | Convert octal to decimal                              |
| `OCT2HEX`     | Convert octal to hexadecimal                          |
| `DELTA`       | Test whether two values are equal                     |
| `GESTEP`      | Test whether a number meets a threshold               |
| `ERF`         | Error function                                        |
| `ERFC`        | Complementary error function                          |
| `COMPLEX`     | Create a complex number from real and imaginary parts |
| `IMREAL`      | Real coefficient of a complex number                  |
| `IMAGINARY`   | Imaginary coefficient of a complex number             |
| `IMABS`       | Absolute value (modulus) of a complex number          |
| `IMARGUMENT`  | Argument (theta angle) of a complex number            |
| `IMCONJUGATE` | Complex conjugate                                     |
| `IMSUM`       | Sum of complex numbers                                |
| `IMSUB`       | Difference of two complex numbers                     |
| `IMPRODUCT`   | Product of complex numbers                            |
| `IMDIV`       | Quotient of two complex numbers                       |
| `IMPOWER`     | Complex number raised to a power                      |
| `IMSQRT`      | Square root of a complex number                       |
| `CONVERT`     | Convert a number between measurement units            |
| `BESSELI`     | Modified Bessel function `In(x)`                      |
| `BESSELJ`     | Bessel function `Jn(x)`                               |
| `BESSELK`     | Modified Bessel function `Kn(x)`                      |
| `BESSELY`     | Bessel function `Yn(x)`                               |
