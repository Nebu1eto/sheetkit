Formulas and analytics
======================

Evaluate Excel formulas against workbook data and build pivot tables to
summarize worksheet ranges.


Formula evaluation
------------------

SheetKit evaluates single formulas with `evaluate_formula` / `evaluateFormula`
and recalculates every formula cell in topological dependency order with
`calculate_all` / `calculateAll`. The engine supports 480 Excel functions,
defined names, table references, array constants, and array formulas. Results
are compared with Excel; [Excel Compatibility](./excel-compatibility.md)
describes how, and what differs.

For the list of supported functions, custom `CellDataProvider`
integration, and `FormulaLimits` configuration, see the
[Formula API reference](../api-reference/formula.md).

A failure that Excel shows in a cell, such as `#DIV/0!` or `#NAME?`, is the
result of the evaluation: `CellValue::Error` in Rust and the error text in
TypeScript. Syntax errors, circular references, and exceeded limits are returned
as errors or thrown. `calculate_all` / `calculateAll` keeps the stored result of
formulas that SheetKit cannot calculate, such as references to other workbooks;
see
[Known Limitations](./known-limitations.md#some-formulas-keep-the-result-stored-in-the-file).

### Rust

Set cell values, evaluate a standalone formula, and recalculate stored formula
cells.

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();

wb.set_cell_value("Sheet1", "A1", CellValue::from(10))?;
wb.set_cell_value("Sheet1", "A2", CellValue::from(20))?;
wb.set_cell_value("Sheet1", "A3", CellValue::from(30))?;

// Evaluate a single formula without storing it in a cell
let result = wb.evaluate_formula("Sheet1", "SUM(A1:A3)")?;

// Store a formula in A4 and recalculate all formula cells
wb.set_cell_value(
    "Sheet1",
    "A4",
    CellValue::Formula {
        expr: "SUM(A1:A3)".into(),
        result: None,
    },
)?;
wb.calculate_all()?;
~~~~

### TypeScript

Set values, evaluate a formula string, or recalculate all stored formulas in
dependency order.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.setCellValue('Sheet1', 'A1', 10);
wb.setCellValue('Sheet1', 'A2', 20);
wb.setCellValue('Sheet1', 'A3', 30);

// Evaluate a single formula without storing it in a cell
const result = wb.evaluateFormula('Sheet1', 'SUM(A1:A3)');

// Store a formula in A4 and recalculate all formula cells
wb.setCellFormula('Sheet1', 'A4', 'SUM(A1:A3)');
wb.calculateAll();
~~~~


Array results
-------------

`evaluate_formula` / `evaluateFormula` gives one value.
`evaluate_formula_array` / `evaluateFormulaArray` returns every element, for
functions such as `FILTER`, `SORT`, and `MMULT`.

### Rust

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
for (row, value) in [(1, 30), (2, 10), (3, 20)] {
    wb.set_cell_value("Sheet1", &format!("A{row}"), CellValue::from(value))?;
}

let sorted = wb.evaluate_formula_array("Sheet1", "SORT(A1:A3)")?;
assert_eq!(sorted[0][0], CellValue::Number(10.0));
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.setSheetData('Sheet1', [[30], [10], [20]]);

const sorted = wb.evaluateFormulaArray('Sheet1', 'SORT(A1:A3)');
// [[10], [20], [30]]
~~~~

A formula set with `set_cell_formula` / `setCellFormula` is an ordinary formula
and fills only its own cell; see
[Known Limitations](./known-limitations.md#dynamic-array-formulas-cannot-be-created).
Array formulas that a file already holds are calculated with all of their
cells. A dynamic array grows and shrinks with its result, and `SUM(D1#)` adds
the cells that the one in `D1` fills. A cell with content in the way blocks it;
see
[`calculate_all`](../api-reference/formula.md#calculate-all-calculateall-limits).


Whole-column and whole-row references
-------------------------------------

Formulas can reference whole columns (`A:A`, `$B:$D`, `Sheet2!C:C`) and whole
rows (`1:1`, `Sheet2!2:5`). Regardless of workbook trust level, range
evaluation visits only cells that hold values.

`FormulaLimits` counts a range of more than 65,536 cells by its used cells, so a
whole column over a small table costs little. Under untrusted defaults, one
calculation can read about 268 million cells. Trusted workbooks, including every
newly created workbook, have no such limit. Open large files from trusted
sources as trusted when many formulas read long ranges.

### Rust

Open a trusted file with `OpenOptions` before evaluating whole-column or
whole-row formulas.

~~~~ rust
use sheetkit::{OpenOptions, Trust, Workbook};

let opts = OpenOptions::new().trust(Trust::Trusted);
let wb = Workbook::open_with_options("sales.xlsx", &opts)?;

let col_total = wb.evaluate_formula("Sheet1", "SUM(A:A)")?;
let row_total = wb.evaluate_formula("Sheet1", "SUM(1:1)")?;
~~~~

### TypeScript

Pass `{ trust: 'trusted' }` to `Workbook.open` when opening large workbooks
that reference whole columns.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('sales.xlsx', { trust: 'trusted' });

const colTotal = wb.evaluateFormula('Sheet1', 'SUM(A:A)');
const rowTotal = wb.evaluateFormula('Sheet1', 'SUM(1:1)');
~~~~

For details on trust profiles and formula resource budgets, see
[Trust levels](./trust-levels.md) and the
[Formula API reference](../api-reference/formula.md).


Blank cells in formulas
-----------------------

Formula evaluation handles blank cells according to Excel rules:

 -  **Criteria functions** (`COUNTIF`, `SUMIF`, `AVERAGEIF`, and `*IFS`): `""`
    matches blank cells and empty text, `"="` matches only blank cells, and
    `"<>"` matches every non-blank cell. With an operand, a blank cell matches
    only `<>`.
 -  **Lookups** (`VLOOKUP`, `HLOOKUP`, `MATCH`, and `LOOKUP`): a blank lookup
    value evaluates to `0`, blank cells in the lookup range do not match, and
    approximate lookups pass over blank cells.
 -  **Formula results and comparisons**: a formula whose result is blank stores
    `0`, and comparisons treat a blank cell as `0`, `""`, or `FALSE` depending
    on the other operand.
 -  **Ranges in single-value positions**: when a stored formula uses a range
    where a scalar is expected (such as `=A1:A5*2`), `calculate_all` /
    `calculateAll` applies implicit intersection using the formula's row or
    column and returns `#VALUE!` if no cell intersects. `evaluate_formula` /
    `evaluateFormula` has no formula cell and reads the first cell of the range.

For the complete set of blank-cell rules and verified examples, see the
[Formula API reference](../api-reference/formula.md) and
[Migrating to 1.1](./migration-v1-1.md#blank-cells-in-formulas).


Pivot tables
------------

Pivot tables summarize a source cell range into a structured report with row
fields, column fields, and aggregated data fields. Both the source sheet and
the target sheet must already exist in the workbook before calling
`add_pivot_table` / `addPivotTable`.

For full configuration structs and `PivotTableInfo` fields, see
[Pivot tables API reference](../api-reference/advanced.md#pivot-tables).

### Rust

Create both source and target sheets, populate source data, and add a pivot
table with `PivotTableConfig`.

~~~~ rust
use sheetkit::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();
wb.new_sheet("Data")?;
wb.new_sheet("PivotSheet")?;

// Populate source data on "Data"
wb.set_cell_value("Data", "A1", CellValue::from("Region"))?;
wb.set_cell_value("Data", "B1", CellValue::from("Revenue"))?;
wb.set_cell_value("Data", "A2", CellValue::from("East"))?;
wb.set_cell_value("Data", "B2", CellValue::from(1000))?;
wb.set_cell_value("Data", "A3", CellValue::from("West"))?;
wb.set_cell_value("Data", "B3", CellValue::from(2000))?;

wb.add_pivot_table(&PivotTableConfig {
    name: "SalesPivot".into(),
    source_sheet: "Data".into(),
    source_range: "A1:B3".into(),
    target_sheet: "PivotSheet".into(),
    target_cell: "A1".into(),
    rows: vec![PivotField { name: "Region".into() }],
    columns: vec![],
    data: vec![PivotDataField {
        name: "Revenue".into(),
        function: AggregateFunction::Sum,
        display_name: Some("Total Revenue".into()),
    }],
})?;

let tables = wb.get_pivot_tables();
wb.delete_pivot_table("SalesPivot")?;
~~~~

### TypeScript

Pass an object matching `JsPivotTableConfig` to `addPivotTable`.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.newSheet('Data');
wb.newSheet('PivotSheet');

// Populate source data on "Data"
wb.setCellValue('Data', 'A1', 'Region');
wb.setCellValue('Data', 'B1', 'Revenue');
wb.setCellValue('Data', 'A2', 'East');
wb.setCellValue('Data', 'B2', 1000);
wb.setCellValue('Data', 'A3', 'West');
wb.setCellValue('Data', 'B3', 2000);

wb.addPivotTable({
    name: 'SalesPivot',
    sourceSheet: 'Data',
    sourceRange: 'A1:B3',
    targetSheet: 'PivotSheet',
    targetCell: 'A1',
    rows: [{ name: 'Region' }],
    columns: [],
    data: [{
        name: 'Revenue',
        function: 'sum',
        displayName: 'Total Revenue',
    }],
});

const tables = wb.getPivotTables();
wb.deletePivotTable('SalesPivot');
~~~~

### Supported aggregate functions

Pivot data fields support 11 aggregate functions. TypeScript matches function
names case-insensitively.

| Rust Variant                   | TypeScript String            | Description                   |
| ------------------------------ | ---------------------------- | ----------------------------- |
| `AggregateFunction::Sum`       | `"sum"`                      | Sum of values                 |
| `AggregateFunction::Count`     | `"count"`                    | Count of entries              |
| `AggregateFunction::Average`   | `"average"`                  | Arithmetic mean               |
| `AggregateFunction::Max`       | `"max"`                      | Maximum value                 |
| `AggregateFunction::Min`       | `"min"`                      | Minimum value                 |
| `AggregateFunction::Product`   | `"product"`                  | Product of values             |
| `AggregateFunction::CountNums` | `"countNums"`                | Count of numeric values       |
| `AggregateFunction::StdDev`    | `"stdDev"`                   | Sample standard deviation     |
| `AggregateFunction::StdDevP`   | `"stdDevP"` (or `"stdDevp"`) | Population standard deviation |
| `AggregateFunction::Var`       | `"var"`                      | Sample variance               |
| `AggregateFunction::VarP`      | `"varP"` (or `"varp"`)       | Population variance           |
