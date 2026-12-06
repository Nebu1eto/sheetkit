Benchmark Fixture Matrix
========================

`benchmarks/node/generate-fixtures.ts` deterministically generates the 12
benchmark fixture files and writes them to `benchmarks/node/fixtures/`.


Fixture overview
----------------

The table below lists all generated fixtures, their on-disk sizes, dimensions,
and size categories.

| File                   | Size (bytes) | Rows    | Columns | Sheets | Size Category |
| ---------------------- | ------------ | ------- | ------- | ------ | ------------- |
| `scale-1k.xlsx`        | 76,556       | 1,001   | 10      | 1      | Small         |
| `scale-10k.xlsx`       | 744,616      | 10,001  | 10      | 1      | Medium        |
| `scale-100k.xlsx`      | 7,582,314    | 100,001 | 10      | 1      | Large         |
| `large-data.xlsx`      | 7,545,321    | 50,001  | 20      | 1      | Large         |
| `strings.xlsx`         | 1,402,734    | 20,001  | 10      | 1      | Medium        |
| `multi-sheet.xlsx`     | 3,771,540    | 50,010  | 10      | 10     | Large         |
| `comments.xlsx`        | 176,212      | 2,001   | 5       | 1      | Small         |
| `formulas.xlsx`        | 577,635      | 10,001  | 7       | 1      | Medium        |
| `heavy-styles.xlsx`    | 364,058      | 5,001   | 10      | 1      | Medium        |
| `data-validation.xlsx` | 289,242      | 5,001   | 8       | 1      | Medium        |
| `merged-cells.xlsx`    | 22,701       | 500     | 8       | 1      | Small         |
| `mixed-workload.xlsx`  | 412,710      | ~5,012  | 15      | 3      | Medium        |

Row counts include the header row. Size categories are grouped by file size:
Small (`< 200 KB`), Medium (`200 KB–2 MB`), and Large (`> 2 MB`).


Detailed fixture descriptions
-----------------------------

### `scale-1k.xlsx`

This fixture serves as the scaling series baseline with 1,000 data rows, 1
header row, and 10 columns (`A–J`).

 -  **Content pattern**: 3-column repeating cycle (`col % 3 == 0`: integer
    `row * (col + 1)`; `col % 3 == 1`: string `R{row}C{col}`; `col % 3 == 2`:
    float `(row * col) / 100`).
 -  **Header row**: `Col_1` through `Col_10`.
 -  **Cell density**: Dense (every cell populated).
 -  **Cell types**: Integer, string, float.
 -  **Features**: None (no styles, comments, formulas, validation, or merged
    cells).
 -  **Primary use**: Read/write scaling baseline and overhead measurement.

### `scale-10k.xlsx`

This fixture forms the scaling series midpoint, using the same structure as
`scale-1k.xlsx` with 10,000 data rows.

 -  **Content pattern**: Identical to `scale-1k.xlsx`.
 -  **Cell density**: Dense.
 -  **Cell types**: Integer, string, float.
 -  **Features**: None.
 -  **Primary use**: Read/write scaling midpoint and linear scaling validation.

### `scale-100k.xlsx`

This fixture forms the scaling series upper bound, using the same structure as
`scale-1k.xlsx` with 100,000 data rows.

 -  **Content pattern**: Identical to `scale-1k.xlsx`.
 -  **Cell density**: Dense.
 -  **Cell types**: Integer, string, float.
 -  **Features**: None.
 -  **Primary use**: Read/write scaling upper bound, large-file behavior, and
    memory pressure testing.

### `large-data.xlsx`

This fixture models a high-volume mixed-type workload with 50,000 data rows, 1
header row, and 20 columns (`A–T`).

 -  **Content pattern**: 4-column repeating cycle (`col % 4 == 0`: integer
    `row * (col + 1)`; `col % 4 == 1`: string `Row{r}_Col{c+1}`;
    `col % 4 == 2`: float `(row * (col + 1)) / 100`; `col % 4 == 3`: boolean
    `row % 2 == 0`).
 -  **Header row**: `Column_1` through `Column_20`.
 -  **Cell density**: Dense (1,000,000 data cells).
 -  **Cell types**: Integer, string, float, boolean.
 -  **Features**: None.
 -  **Primary use**: Large read/write throughput, random-access cell lookup,
    and buffer round-trip baseline.

### `strings.xlsx`

This fixture stresses the Shared String Table (SST) with 20,000 data rows, 1
header row, and 10 columns (`A–J`).

 -  **Content pattern**: String values derived from a 20-word NATO phonetic
    alphabet list via deterministic selection (`words[(r * N) % 20]`).
 -  **Header row**: `Full_Name`, `Email`, `Department`, `Address`,
    `Description`, `City`, `Country`, `Phone`, `Title`, `Bio`.
 -  **Cell density**: Dense (200,000 string cells).
 -  **Cell types**: String only.
 -  **Features**: None (SST is the stress target).
 -  **Primary use**: Shared string table performance, string deserialization
    throughput, and SST deduplication efficiency.

### `multi-sheet.xlsx`

This fixture models a multi-sheet workbook with 10 sheets, each containing
5,000 data rows, 1 header row, and 10 columns (`A–J`).

 -  **Sheets**: `Sheet1` through `Sheet10`.
 -  **Content pattern**: Alternating integer (`row * (col + 1) + sheet * 1000`)
    on even columns and string (`S{sheet+1}_R{row}_C{col+1}`) on odd columns.
 -  **Header row**: `Header_1` through `Header_10` (identical across all
    sheets).
 -  **Cell density**: Dense (500,000 total cells across all sheets).
 -  **Cell types**: Integer, string.
 -  **Features**: None.
 -  **Primary use**: Multi-sheet iteration overhead, per-sheet memory
    allocation, and sheet switching cost.

### `comments.xlsx`

This fixture tests comment-heavy workbooks with 2,000 data rows, 1 header row,
and 5 columns (`A–E`).

 -  **Content pattern**: `ID` (integer), `Name` (string), `Score` (integer
    0–99), `Status` (`"Flagged"` or `"OK"`), and `Review_Notes` (string).
 -  **Comment placement**: Every row has a comment on the `Score` cell (column
    C, 2,000 comments), and rows where `r % 3 == 0` also have a comment on the
    `Status` cell (column D, ~667 comments), totaling ~2,667 comments.
 -  **Comment structure**: Author field plus text body, using `"Reviewer"` for
    score comments and `"Manager"` for status comments.
 -  **Cell density**: Dense.
 -  **Cell types**: Integer, string.
 -  **Features**: Comments (2,667 total).
 -  **Primary use**: Comment read/write performance and comment XML parsing
    overhead.

### `formulas.xlsx`

This fixture models a formula-heavy workbook with 10,000 data rows, 1 header
row, and 7 columns (`A–G`).

 -  **Content pattern**: 2 data columns (`A`: float `r * 1.5`, `B`: float
    `(r % 100) + 0.5`) and 5 formula columns (`C`: `A+B`, `D`: `A*B`, `E`:
    `AVERAGE(A,B)`, `F`: `MAX(A,B)`, `G`: `IF(A>B,"A","B")`).
 -  **Header row**: `Value_A`, `Value_B`, `Sum`, `Product`, `Average`, `Max`,
    `Condition`.
 -  **Cell density**: Dense (70,000 cells: 20,000 data + 50,000 formula).
 -  **Cell types**: Float (data columns), formula (5 columns).
 -  **Formula types**: Arithmetic (`+`, `*`), statistical (`AVERAGE`, `MAX`),
    logical (`IF`).
 -  **Features**: Formulas (50,000 formula cells).
 -  **Primary use**: Formula storage/retrieval performance and formula XML
    serialization cost.

### `heavy-styles.xlsx`

This fixture models a style-heavy workbook with 5,000 data rows, 1 header row,
and 10 columns (`A–J`).

 -  **Content pattern**: 5-column repeating cycle (`col % 5 == 0`: integer ID;
    `col % 5 == 1`: string name; `col % 5 == 2`: float amount; `col % 5 == 3`:
    float rate 0.00–0.99; `col % 5 == 4`: string notes).
 -  **Header row**: `ID`, `Name`, `Amount`, `Rate`, `Date`, `Category`,
    `Score`, `Percent`, `Notes`, `Status`.
 -  **Style definitions** (5 styles, cycled per column):
     -  Bold: font bold, size 12, Arial, blue solid fill, thin borders, center
        alignment.
     -  Number: `numFmtId` 4 (`#,##0.00`), Calibri 11, hair bottom border.
     -  Percent: `numFmtId` 10 (`0.00%`), Calibri 11 italic, yellow solid fill.
     -  Date: custom format `yyyy-mm-dd`, Calibri 11.
     -  Wrap: `wrapText` alignment, Calibri 10, gray solid fill.
 -  **Cell density**: Dense (50,000 styled cells + 10 styled header cells).
 -  **Cell types**: Integer, string, float.
 -  **Features**: Styles (5 distinct style definitions applied to every cell).
 -  **Primary use**: Style XML parsing/serialization cost, style deduplication
    performance, and `styles.xml` size impact.

### `data-validation.xlsx`

This fixture tests worksheet data validation with 5,000 data rows, 1 header
row, and 8 columns (`A–H`).

 -  **Content pattern**: `Status` (string from list), `Priority` (string from
    list), `Score` (integer 0–100), `Rate` (float 0.00–0.99), `Quantity`
    (integer), `Department` (string), `Code` (string `X{padded_number}`), and
    `Notes` (string).
 -  **Header row**: `Status`, `Priority`, `Score`, `Rate`, `Quantity`,
    `Department`, `Code`, `Notes`.
 -  **Validation rules** (8 rules, one per column):
     -  A: List validation (`Active,Inactive,Pending,Closed,Archived`), error
        message.
     -  B: List validation (`Critical,High,Medium,Low`).
     -  C: Whole number between 0 and 100, error message.
     -  D: Decimal between 0 and 1, input prompt.
     -  E: Whole number `>= 0`.
     -  F: Text length `<= 30` characters, error message.
     -  G: Custom formula (`ISNUMBER(FIND(LEFT(G2,1),"ABC...Z"))`).
     -  H: Text length between 0 and 500.
 -  **Cell density**: Dense.
 -  **Cell types**: String, integer, float.
 -  **Features**: Data validation (8 rules spanning 5,000 rows each).
 -  **Primary use**: Validation rule read/write overhead and worksheet
    extension XML cost.

### `merged-cells.xlsx`

This fixture tests merged-cell handling across 500 total rows and 8 columns
(`A–H`).

 -  **Content pattern**: 100 sections, each containing 1 title row (string
    merged across `A:H`), 1 sub-header row (4 strings, each merged across 2
    columns: `A:B`, `C:D`, `E:F`, `G:H`), and 3 data rows (8 integers per row).
 -  **Total merge regions**: 500 (100 title merges + 400 sub-header merges).
 -  **Cell density**: Mixed (title and sub-header rows are sparse; data rows
    are dense).
 -  **Cell types**: String (titles, sub-headers), integer (data).
 -  **Features**: Merged cells (500 merge regions).
 -  **Primary use**: Merge region read/write performance and sparse row
    handling.

### `mixed-workload.xlsx`

This fixture simulates a realistic ERP-style workbook with 3 sheets combining
styles, formulas, validation, comments, and merged cells.

 -  **Sheet 1 (`Sheet1`: Invoice list)**: 3,000 data rows, 2 header rows, and 8
    columns (`A–H`) containing `Invoice_ID`, `Customer`, `Amount`, `Tax`
    (`C*0.1`), `Total` (`C+D`), `Status` (with list validation), `Due_Date`,
    and `Notes` (every 5th row). Includes bold headers, currency formatting,
    merged `A1:H1` title, and ~750 comments on overdue `Status` cells.
 -  **Sheet 2 (`Employees`: Employee directory)**: 2,000 data rows, 1 header
    row, and 15 columns (`A–O`) containing employee fields, `Total_Comp`
    formula (`G*(1+H)`), currency/percent styles, and validation rules on
    `Department`, `Salary` (30k–500k), and `Bonus_Rate` (0–0.5).
 -  **Sheet 3 (`Summary`: Dashboard)**: 9 rows and 4 columns (`A–D`) containing
    a merged `A1:D1` title and 7 cross-sheet summary metrics (`COUNTA`, `SUM`,
    `AVERAGE`, `MAX` referencing `Sheet1` and `Employees`).
 -  **Total features**: 3 sheets, ~5,012 rows, 3 style definitions, ~5,007
    formula cells, 4 validation rules, ~750 comments, and 2 merged regions.
 -  **Primary use**: Combined feature overhead measurement on a mixed-feature
    workbook.


Fixture categories
------------------

### Scaling series

These three fixtures share an identical 10-column structure (repeating integer,
string, and float columns with no extra features) at increasing row counts for
linear scaling analysis.

| Fixture           | Data Rows | Total Cells |
| ----------------- | --------- | ----------- |
| `scale-1k.xlsx`   | 1,000     | 10,000      |
| `scale-10k.xlsx`  | 10,000    | 100,000     |
| `scale-100k.xlsx` | 100,000   | 1,000,000   |

### Feature-specific

Each fixture in the table below isolates a single Excel feature for targeted
benchmarking.

| Fixture                | Target Feature  | Feature Volume                           |
| ---------------------- | --------------- | ---------------------------------------- |
| `comments.xlsx`        | Comments        | ~2,667 comments                          |
| `formulas.xlsx`        | Formulas        | 50,000 formula cells                     |
| `heavy-styles.xlsx`    | Styles          | 5 style definitions, 50,000 styled cells |
| `data-validation.xlsx` | Data validation | 8 validation rules x 5,000 rows          |
| `merged-cells.xlsx`    | Merged cells    | 500 merge regions                        |

### Workload profiles

The table below lists fixtures that represent end-to-end spreadsheet workloads.

| Fixture               | Profile               | Workload Summary                      |
| --------------------- | --------------------- | ------------------------------------- |
| `large-data.xlsx`     | High-volume data dump | 1M cells, 4 data types, no features   |
| `strings.xlsx`        | Text-heavy export     | 200K string cells, SST stress         |
| `multi-sheet.xlsx`    | Multi-tab report      | 10 sheets, 500K total cells           |
| `mixed-workload.xlsx` | ERP document          | All features combined across 3 sheets |


Content type matrix
-------------------

The table below shows which cell value types and sparsity patterns each fixture
contains.

| Fixture                | Integer | Float | String | Boolean | Formula | Sparse  |
| ---------------------- | ------- | ----- | ------ | ------- | ------- | ------- |
| `scale-1k.xlsx`        | Yes     | Yes   | Yes    | No      | No      | No      |
| `scale-10k.xlsx`       | Yes     | Yes   | Yes    | No      | No      | No      |
| `scale-100k.xlsx`      | Yes     | Yes   | Yes    | No      | No      | No      |
| `large-data.xlsx`      | Yes     | Yes   | Yes    | Yes     | No      | No      |
| `strings.xlsx`         | No      | No    | Yes    | No      | No      | No      |
| `multi-sheet.xlsx`     | Yes     | No    | Yes    | No      | No      | No      |
| `comments.xlsx`        | Yes     | No    | Yes    | No      | No      | No      |
| `formulas.xlsx`        | No      | Yes   | No     | No      | Yes     | No      |
| `heavy-styles.xlsx`    | Yes     | Yes   | Yes    | No      | No      | No      |
| `data-validation.xlsx` | Yes     | Yes   | Yes    | No      | No      | No      |
| `merged-cells.xlsx`    | Yes     | No    | Yes    | No      | No      | Yes     |
| `mixed-workload.xlsx`  | Yes     | Yes   | Yes    | No      | Yes     | Partial |


Feature presence matrix
-----------------------

The table below summarizes which Excel features appear in each fixture.

| Fixture                | Styles       | Comments    | Formulas     | Validation    | Merged Cells | Multi-Sheet |
| ---------------------- | ------------ | ----------- | ------------ | ------------- | ------------ | ----------- |
| `scale-1k.xlsx`        | -            | -           | -            | -             | -            | -           |
| `scale-10k.xlsx`       | -            | -           | -            | -             | -            | -           |
| `scale-100k.xlsx`      | -            | -           | -            | -             | -            | -           |
| `large-data.xlsx`      | -            | -           | -            | -             | -            | -           |
| `strings.xlsx`         | -            | -           | -            | -             | -            | -           |
| `multi-sheet.xlsx`     | -            | -           | -            | -             | -            | Yes (10)    |
| `comments.xlsx`        | -            | Yes (2,667) | -            | -             | -            | -           |
| `formulas.xlsx`        | -            | -           | Yes (50,000) | -             | -            | -           |
| `heavy-styles.xlsx`    | Yes (5 defs) | -           | -            | -             | -            | -           |
| `data-validation.xlsx` | -            | -           | -            | Yes (8 rules) | -            | -           |
| `merged-cells.xlsx`    | -            | -           | -            | -             | Yes (500)    | -           |
| `mixed-workload.xlsx`  | Yes (3 defs) | Yes (~750)  | Yes (~5,007) | Yes (4 rules) | Yes (2)      | Yes (3)     |


Benchmark scenario mapping
--------------------------

The table below maps each benchmark scenario in `benchmark.ts` to its input
fixture.

| Benchmark Scenario     | Fixture Used                                         |
| ---------------------- | ---------------------------------------------------- |
| Read Large Data        | `large-data.xlsx`                                    |
| Read Heavy Styles      | `heavy-styles.xlsx`                                  |
| Read Multi-Sheet       | `multi-sheet.xlsx`                                   |
| Read Formulas          | `formulas.xlsx`                                      |
| Read Strings           | `strings.xlsx`                                       |
| Read Data Validation   | `data-validation.xlsx`                               |
| Read Comments          | `comments.xlsx`                                      |
| Read Merged Cells      | `merged-cells.xlsx`                                  |
| Read Mixed Workload    | `mixed-workload.xlsx`                                |
| Read Scale 1k/10k/100k | `scale-1k.xlsx`, `scale-10k.xlsx`, `scale-100k.xlsx` |
| Random-Access Read     | `large-data.xlsx`                                    |
| Write benchmarks       | Generated in-memory (no fixture file read)           |
| Buffer Round-Trip      | Generated in-memory                                  |
| Streaming Write        | Generated in-memory                                  |
| Mixed Workload Write   | Generated in-memory                                  |


Fixture generation
------------------

### Regenerating fixtures

Run `pnpm generate` from `benchmarks/node` to regenerate all 12 fixture files
using `tsx generate-fixtures.ts` and `@sheetkit/node`:

~~~~ bash
cd benchmarks/node
pnpm generate
~~~~

### Prerequisites

Before regenerating fixtures, complete these two setup steps:

1.  Build the SheetKit native module: `cd packages/sheetkit && pnpm build`
2.  Install benchmark dependencies: `cd benchmarks/node && pnpm install`

### Determinism

The generator produces identical cell content on every run, though file-level
byte equality is not guaranteed across regenerations for three reasons:

 -  ZIP compression can produce different byte sequences across library
    versions.
 -  XML serialization order within the ZIP archive can vary.
 -  Timestamps in ZIP entry metadata can differ.

Cell values, formulas, styles, comments, validation rules, and merged regions
remain stable across runs, and on-disk file sizes stay within a few percent of
the documented sizes.

### Adding new fixtures

Follow these steps to add a new benchmark fixture:

1.  Add a generator function to `generate-fixtures.ts`.
2.  Call it from the main block at the bottom of the file.
3.  Add the fixture to `.gitignore` if fixtures are excluded from version
    control, or commit it.
4.  Update this document with the new fixture's metadata.
5.  Add read/write benchmark scenarios in `benchmark.ts` as needed.
