## Freeze/Split Panes

Freeze panes lock rows and/or columns so they remain visible while scrolling.

### `set_panes(sheet, cell)` / `setPanes(sheet, cell)`

Freeze rows and columns. The `cell` argument identifies the top-left cell of the scrollable area:

- `"A2"` freezes row 1
- `"B1"` freezes column A
- `"B2"` freezes row 1 and column A
- `"C3"` freezes rows 1-2 and columns A-B

**Rust:**

```rust
wb.set_panes("Sheet1", "B2")?; // freeze row 1 + column A
```

**TypeScript:**

```typescript
wb.setPanes("Sheet1", "B2");
```

### `unset_panes(sheet)` / `unsetPanes(sheet)`

Remove any freeze or split panes from a sheet.

**Rust:**

```rust
wb.unset_panes("Sheet1")?;
```

**TypeScript:**

```typescript
wb.unsetPanes("Sheet1");
```

### `get_panes(sheet)` / `getPanes(sheet)`

Get the current freeze pane cell reference, or `None`/`null` if no panes are set.

**Rust:**

```rust
let pane: Option<String> = wb.get_panes("Sheet1")?;
```

**TypeScript:**

```typescript
const pane: string | null = wb.getPanes("Sheet1");
```

---

## Page Layout

Page layout settings control how a sheet appears when printed.

### Margins

#### `set_page_margins` / `setPageMargins`

Set page margins in inches. Every margin must be a finite number no less than 0; otherwise an `InvalidArgument` error is returned.

**Rust:**

```rust
use sheetkit::page_layout::PageMarginsConfig;

wb.set_page_margins("Sheet1", &PageMarginsConfig {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
})?;
```

**TypeScript:**

```typescript
wb.setPageMargins("Sheet1", {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
});
```

#### `get_page_margins` / `getPageMargins`

Get page margins for a sheet. Returns default values if not explicitly set.

**Rust:**

```rust
let margins = wb.get_page_margins("Sheet1")?;
```

**TypeScript:**

```typescript
const margins = wb.getPageMargins("Sheet1");
```

### Page Setup

#### `set_page_setup` / `setPageSetup`

Set paper size, orientation, scale, and fit-to-page options.

**Rust:**

```rust
use sheetkit::page_layout::{Orientation, PaperSize};

wb.set_page_setup("Sheet1", Some(Orientation::Landscape), Some(PaperSize::A4), Some(100), None, None)?;
```

**TypeScript:**

```typescript
wb.setPageSetup("Sheet1", {
    paperSize: "a4",       // "letter" | "tabloid" | "legal" | "a3" | "a4" | "a5" | "b4" | "b5"
    orientation: "landscape",  // "portrait" | "landscape"
    scale: 100,            // 10-400
    fitToWidth: 1,         // number of pages wide
    fitToHeight: 1,        // number of pages tall
});
```

#### `get_page_setup` / `getPageSetup`

Get the current page setup for a sheet.

**TypeScript:**

```typescript
const setup = wb.getPageSetup("Sheet1");
// { paperSize?: string, orientation?: string, scale?: number, fitToWidth?: number, fitToHeight?: number }
```

### Print Options

#### `set_print_options` / `setPrintOptions`

Set print options: gridlines, headings, and centering.

**Rust:**

```rust
wb.set_print_options("Sheet1", Some(true), Some(false), Some(true), None)?;
```

**TypeScript:**

```typescript
wb.setPrintOptions("Sheet1", {
    gridLines: true,
    headings: false,
    horizontalCentered: true,
    verticalCentered: false,
});
```

#### `get_print_options` / `getPrintOptions`

Get print options for a sheet.

**TypeScript:**

```typescript
const opts = wb.getPrintOptions("Sheet1");
```

### Header and Footer

#### `set_header_footer` / `setHeaderFooter`

Set header and/or footer text for printing. Uses Excel formatting codes:

- `&L` left section
- `&C` center section
- `&R` right section
- `&P` page number
- `&N` total pages
- `&D` date
- `&T` time
- `&F` file name

**Rust:**

```rust
wb.set_header_footer("Sheet1", Some("&CMonthly Report"), Some("&LPage &P of &N"))?;
```

**TypeScript:**

```typescript
wb.setHeaderFooter("Sheet1", "&CMonthly Report", "&LPage &P of &N");
```

#### `get_header_footer` / `getHeaderFooter`

Get header and footer text for a sheet.

**Rust:**

```rust
let (header, footer) = wb.get_header_footer("Sheet1")?;
```

**TypeScript:**

```typescript
const result = wb.getHeaderFooter("Sheet1");
// { header?: string, footer?: string }
```

### Page Breaks

#### `insert_page_break` / `insertPageBreak`

Insert a horizontal page break before the given 1-based row number.

**Rust:**

```rust
wb.insert_page_break("Sheet1", 20)?;
```

**TypeScript:**

```typescript
wb.insertPageBreak("Sheet1", 20);
```

#### `remove_page_break` / `removePageBreak`

Remove a page break at the given row.

**Rust:**

```rust
wb.remove_page_break("Sheet1", 20)?;
```

**TypeScript:**

```typescript
wb.removePageBreak("Sheet1", 20);
```

#### `get_page_breaks` / `getPageBreaks`

Get all row page break positions (1-based).

**Rust:**

```rust
let breaks: Vec<u32> = wb.get_page_breaks("Sheet1")?;
```

**TypeScript:**

```typescript
const breaks: number[] = wb.getPageBreaks("Sheet1");
```

---

## Defined Names

Defined names (named ranges) assign a symbolic name to a cell reference or formula. Names can be workbook-scoped (visible from all sheets) or sheet-scoped (visible only within a specific sheet).

### `set_defined_name` / `setDefinedName`

Add or update a defined name. If a name with the same name and scope already exists, its value and comment are updated (no duplication).

The value cannot be empty or whitespace only. The name cannot be an A1 or R1C1 reference, including forms with omitted parts such as `RC`, `R1C`, and `RC2`, and cannot match any table name or display name, ignoring case and scope. These cases return `InvalidDefinedName`. A workbook file whose `definedName` element has no text still opens; the value reads as an empty string.

**Rust:**

```rust
// Workbook-scoped name
wb.set_defined_name("SalesTotal", "Sheet1!$B$10", None, None)?;

// Sheet-scoped name with comment
wb.set_defined_name("LocalRange", "Sheet1!$A$1:$D$10", Some("Sheet1"), Some("Local data range"))?;
```

**TypeScript:**

```typescript
// Workbook-scoped name
wb.setDefinedName({ name: "SalesTotal", value: "Sheet1!$B$10" });

// Sheet-scoped name with comment
wb.setDefinedName({
    name: "LocalRange",
    value: "Sheet1!$A$1:$D$10",
    scope: "Sheet1",
    comment: "Local data range",
});
```

### `get_defined_name` / `getDefinedName`

Get a defined name by name and optional scope. Returns `None`/`null` if not found.

**Rust:**

```rust
// Get workbook-scoped name
if let Some(info) = wb.get_defined_name("SalesTotal", None)? {
    println!("Refers to: {}", info.value);
}

// Get sheet-scoped name
if let Some(info) = wb.get_defined_name("LocalRange", Some("Sheet1"))? {
    println!("Sheet-scoped: {}", info.value);
}
```

**TypeScript:**

```typescript
// Get workbook-scoped name
const info = wb.getDefinedName("SalesTotal");
if (info) {
    console.log(`Refers to: ${info.value}`);
}

// Get sheet-scoped name
const local = wb.getDefinedName("LocalRange", "Sheet1");
```

### `get_all_defined_names` / `getDefinedNames`

List all defined names in the workbook.

**Rust:**

```rust
let names = wb.get_all_defined_names();
for dn in &names {
    println!("{}: {} (scope: {:?})", dn.name, dn.value, dn.scope);
}
```

**TypeScript:**

```typescript
const names = wb.getDefinedNames();
for (const dn of names) {
    console.log(`${dn.name}: ${dn.value} (scope: ${dn.scope ?? "workbook"})`);
}
```

### `delete_defined_name` / `deleteDefinedName`

Delete a defined name by name and optional scope. Returns an error if the name does not exist.

**Rust:**

```rust
wb.delete_defined_name("SalesTotal", None)?;
wb.delete_defined_name("LocalRange", Some("Sheet1"))?;
```

**TypeScript:**

```typescript
wb.deleteDefinedName("SalesTotal");
wb.deleteDefinedName("LocalRange", "Sheet1");
```

### DefinedNameInfo

| Field | Rust Type | TypeScript Type | Description |
| --- | --- | --- | --- |
| `name` | `String` | `string` | The defined name |
| `value` | `String` | `string` | The reference or formula |
| `scope` | `DefinedNameScope` | `string?` | Sheet name if sheet-scoped, or `None`/`undefined` if workbook-scoped |
| `comment` | `Option<String>` | `string?` | Optional comment |

> Defined names cannot contain `\ / ? * [ ]` characters and cannot start or end with whitespace.

---

## Document Properties

Document properties store metadata about the workbook file.

### Core Properties

#### `set_doc_props` / `setDocProps`

Set core document properties (title, creator, etc.).

**Rust:**

```rust
use sheetkit::doc_props::DocProperties;

wb.set_doc_props(DocProperties {
    title: Some("Annual Report".to_string()),
    creator: Some("Finance Team".to_string()),
    subject: Some("Financial Summary".to_string()),
    ..Default::default()
});
```

**TypeScript:**

```typescript
wb.setDocProps({
    title: "Annual Report",
    creator: "Finance Team",
    subject: "Financial Summary",
});
```

#### `get_doc_props` / `getDocProps`

Get core document properties.

**Rust:**

```rust
let props = wb.get_doc_props();
```

**TypeScript:**

```typescript
const props = wb.getDocProps();
```

#### Core Properties Fields

| Field | Type | Description |
| --- | --- | --- |
| `title` | `Option<String>` / `string?` | Document title |
| `subject` | `Option<String>` / `string?` | Subject |
| `creator` | `Option<String>` / `string?` | Author name |
| `keywords` | `Option<String>` / `string?` | Keywords |
| `description` | `Option<String>` / `string?` | Description/comments |
| `last_modified_by` | `Option<String>` / `string?` | Last editor |
| `revision` | `Option<String>` / `string?` | Revision number |
| `created` | `Option<String>` / `string?` | Creation timestamp (ISO 8601) |
| `modified` | `Option<String>` / `string?` | Last modified timestamp |
| `category` | `Option<String>` / `string?` | Category |
| `content_status` | `Option<String>` / `string?` | Content status |

### Application Properties

#### `set_app_props` / `setAppProps`

Set application properties.

**Rust:**

```rust
use sheetkit::doc_props::AppProperties;

wb.set_app_props(AppProperties {
    application: Some("SheetKit".to_string()),
    company: Some("Acme Corp".to_string()),
    ..Default::default()
});
```

**TypeScript:**

```typescript
wb.setAppProps({
    application: "SheetKit",
    company: "Acme Corp",
});
```

#### `get_app_props` / `getAppProps`

Get application properties.

#### Application Properties Fields

| Field | Type | Description |
| --- | --- | --- |
| `application` | `Option<String>` / `string?` | Application name |
| `doc_security` | `Option<u32>` / `number?` | Document security level |
| `company` | `Option<String>` / `string?` | Company name |
| `app_version` | `Option<String>` / `string?` | Application version |
| `manager` | `Option<String>` / `string?` | Manager name |
| `template` | `Option<String>` / `string?` | Template name |

### Custom Properties

Custom properties store arbitrary key-value metadata.

#### `set_custom_property` / `setCustomProperty`

Set a custom property. Accepts String, Int, Float, Bool, or DateTime values.

**Rust:**

```rust
use sheetkit::doc_props::CustomPropertyValue;

wb.set_custom_property("Department", CustomPropertyValue::String("Engineering".to_string()));
wb.set_custom_property("Version", CustomPropertyValue::Int(3));
wb.set_custom_property("Approved", CustomPropertyValue::Bool(true));
```

**TypeScript:**

```typescript
wb.setCustomProperty("Department", "Engineering");
wb.setCustomProperty("Version", 3);
wb.setCustomProperty("Approved", true);
```

> Note: In TypeScript, numeric values are automatically distinguished as integer or float. Integer-like numbers (no fractional part) within the i32 range are stored as `Int`; others are stored as `Float`.

#### `get_custom_property` / `getCustomProperty`

Get a custom property value, or `None`/`null` if not found.

**Rust:**

```rust
if let Some(value) = wb.get_custom_property("Department") {
    // value is CustomPropertyValue
}
```

**TypeScript:**

```typescript
const value = wb.getCustomProperty("Department");
// string | number | boolean | null
```

#### `delete_custom_property` / `deleteCustomProperty`

Delete a custom property. Returns `true` if it existed.

**Rust:**

```rust
let existed: bool = wb.delete_custom_property("Department");
```

**TypeScript:**

```typescript
const existed: boolean = wb.deleteCustomProperty("Department");
```

---

## Workbook Protection

Workbook protection prevents structural changes to the workbook (adding, removing, or renaming sheets).

### `protect_workbook` / `protectWorkbook`

Protect the workbook with optional password and lock settings.

**Rust:**

```rust
use sheetkit::protection::WorkbookProtectionConfig;

wb.protect_workbook(WorkbookProtectionConfig {
    password: Some("secret".to_string()),
    lock_structure: true,
    lock_windows: false,
    lock_revision: false,
});
```

**TypeScript:**

```typescript
wb.protectWorkbook({
    password: "secret",
    lockStructure: true,
    lockWindows: false,
    lockRevision: false,
});
```

### `unprotect_workbook` / `unprotectWorkbook`

Remove workbook protection.

**Rust:**

```rust
wb.unprotect_workbook();
```

**TypeScript:**

```typescript
wb.unprotectWorkbook();
```

### `is_workbook_protected` / `isWorkbookProtected`

Check whether the workbook is protected.

**Rust:**

```rust
let protected: bool = wb.is_workbook_protected();
```

**TypeScript:**

```typescript
const isProtected: boolean = wb.isWorkbookProtected();
```

### WorkbookProtectionConfig

| Field | Type | Description |
| --- | --- | --- |
| `password` | `Option<String>` / `string?` | Password (hashed with legacy Excel algorithm) |
| `lock_structure` | `bool` / `boolean?` | Prevent adding/removing/renaming sheets |
| `lock_windows` | `bool` / `boolean?` | Prevent moving/resizing workbook windows |
| `lock_revision` | `bool` / `boolean?` | Lock revision tracking |

> Note: The password uses the legacy Excel hash algorithm, which is NOT cryptographically secure. It provides only basic deterrence.

---

## Sheet Protection

Sheet protection prevents editing of cells within a single sheet. You can optionally specify a password and grant specific permissions.

### `protect_sheet` / `protectSheet`

Protect a sheet with optional password and granular permission settings. All permission booleans default to `false` (forbidden). Set a permission to `true` to allow that action even when the sheet is protected.

**Rust:**

```rust
use sheetkit::sheet::SheetProtectionConfig;

wb.protect_sheet("Sheet1", &SheetProtectionConfig {
    password: Some("mypass".to_string()),
    format_cells: true,
    insert_rows: true,
    sort: true,
    ..SheetProtectionConfig::default()
})?;
```

**TypeScript:**

```typescript
wb.protectSheet("Sheet1", {
    password: "mypass",
    formatCells: true,
    insertRows: true,
    sort: true,
});

// Protect with defaults (all actions forbidden, no password)
wb.protectSheet("Sheet1");
```

### `unprotect_sheet` / `unprotectSheet`

Remove protection from a sheet.

**Rust:**

```rust
wb.unprotect_sheet("Sheet1")?;
```

**TypeScript:**

```typescript
wb.unprotectSheet("Sheet1");
```

### `is_sheet_protected` / `isSheetProtected`

Check if a sheet is protected.

**Rust:**

```rust
let protected: bool = wb.is_sheet_protected("Sheet1")?;
```

**TypeScript:**

```typescript
const isProtected: boolean = wb.isSheetProtected("Sheet1");
```

### SheetProtectionConfig

| Field | Rust Type | TypeScript Type | Default | Description |
| --- | --- | --- | --- | --- |
| `password` | `Option<String>` | `string?` | `None` | Password (hashed with legacy Excel algorithm) |
| `select_locked_cells` / `selectLockedCells` | `bool` | `boolean?` | `false` | Allow selecting locked cells |
| `select_unlocked_cells` / `selectUnlockedCells` | `bool` | `boolean?` | `false` | Allow selecting unlocked cells |
| `format_cells` / `formatCells` | `bool` | `boolean?` | `false` | Allow formatting cells |
| `format_columns` / `formatColumns` | `bool` | `boolean?` | `false` | Allow formatting columns |
| `format_rows` / `formatRows` | `bool` | `boolean?` | `false` | Allow formatting rows |
| `insert_columns` / `insertColumns` | `bool` | `boolean?` | `false` | Allow inserting columns |
| `insert_rows` / `insertRows` | `bool` | `boolean?` | `false` | Allow inserting rows |
| `insert_hyperlinks` / `insertHyperlinks` | `bool` | `boolean?` | `false` | Allow inserting hyperlinks |
| `delete_columns` / `deleteColumns` | `bool` | `boolean?` | `false` | Allow deleting columns |
| `delete_rows` / `deleteRows` | `bool` | `boolean?` | `false` | Allow deleting rows |
| `sort` | `bool` | `boolean?` | `false` | Allow sorting |
| `auto_filter` / `autoFilter` | `bool` | `boolean?` | `false` | Allow using auto-filter |
| `pivot_tables` / `pivotTables` | `bool` | `boolean?` | `false` | Allow using pivot tables |

> Note: The password uses the legacy Excel hash algorithm, which is NOT cryptographically secure. It provides only basic deterrence.

---

## Formula Evaluation

SheetKit includes a formula evaluator that supports 164 Excel functions. Formulas are parsed using a nom-based parser and evaluated against the current workbook data.

### `set_cell_formula` / `setCellFormula`

Set a formula on a single cell.

**Rust:**

```rust
wb.set_cell_formula("Sheet1", "C1", "SUM(A1:B1)")?;
```

**TypeScript:**

```typescript
wb.setCellFormula("Sheet1", "C1", "SUM(A1:B1)");
```

### `fill_formula` / `fillFormula`

Fill a single-column range with a formula, automatically adjusting row references for each row. Absolute row references (`$1`) are not adjusted. The first cell in the range gets the formula as-is; subsequent cells have their row references shifted by the row offset.

**Rust:**

```rust
// Sets D2 = SUM(A2:C2), D3 = SUM(A3:C3), ..., D10 = SUM(A10:C10)
wb.fill_formula("Sheet1", "D2:D10", "SUM(A2:C2)")?;

// Absolute references are preserved:
// E2 = $A$1*B2, E3 = $A$1*B3, E4 = $A$1*B4
wb.fill_formula("Sheet1", "E2:E4", "$A$1*B2")?;
```

**TypeScript:**

```typescript
wb.fillFormula("Sheet1", "D2:D10", "SUM(A2:C2)");
wb.fillFormula("Sheet1", "E2:E4", "$A$1*B2");
```

> Note: Only single-column ranges are supported (e.g., `"D2:D10"`). Multi-column ranges return an error.

### `evaluate_formula` / `evaluateFormula`

Evaluate a single formula string in the context of a specific sheet.

**Rust:**

```rust
let result: CellValue = wb.evaluate_formula("Sheet1", "SUM(A1:A10)")?;
```

**TypeScript:**

```typescript
const result = wb.evaluateFormula("Sheet1", "SUM(A1:A10)");
// returns: string | number | boolean | DateValue | null
```

### `calculate_all` / `calculateAll`

Recalculate all formula cells in the workbook. Uses a dependency graph with topological sort (Kahn's algorithm) to ensure formulas are calculated in the correct order.

**Rust:**

```rust
wb.calculate_all()?;
```

**TypeScript:**

```typescript
wb.calculateAll();
```

### Whole-column and whole-row references

Formulas can refer to whole columns and whole rows: `A:A`, `$A:$C`, `b:a`, `Sheet1!A:B`, `'My Sheet'!$B:$B`, `1:1`, `$2:3`, and `Sheet1!1:3`. A column range covers rows 1 to 1,048,576 and a row range columns `A` to `XFD`, so `ROWS(A:A)` is 1,048,576 and `COLUMNS(1:1)` is 16,384. Columns beyond `XFD`, row 0, rows beyond 1,048,576, and mixed forms such as `A:B1` or `A:1` are parse errors.

**Rust:**

```rust
let total = wb.evaluate_formula("Sheet1", "SUM(A:A)")?;
let hits = wb.evaluate_formula("Sheet1", "COUNTIF(Data!B:B,\">100\")")?;
```

**TypeScript:**

```typescript
const total = wb.evaluateFormula("Sheet1", "SUM(A:A)");
const hits = wb.evaluateFormula("Sheet1", 'COUNTIF(Data!B:B,">100")');
```

A range read visits only the cells that hold values. The limits still charge each range by its area, as described below.

### Blank cells and ranges in one-value positions

Blank cells follow Excel's rules. In criteria, `""` matches blank cells and empty text, `"="` only blank cells, and `"<>"` every cell that is not blank; with an operand, a blank cell matches only `<>`. A blank lookup value means 0, and lookups pass over blank cells. A formula whose result is blank stores 0, and comparisons treat a blank as 0, `""`, or `FALSE` according to the other operand.

When a formula cell uses a range where one value is expected, such as `=A1:A5*2`, `calculate_all` takes the cell in the formula's row or column (both for a rectangle) and gives `#VALUE!` when there is none, as Excel's implicit intersection does. `evaluate_formula` has no formula cell and reads the first cell of the range. [Migrating to 1.1](../guide/migration-v1-1.md#blank-cells-in-formulas) lists the verified cases.

### Formula Limits

Every formula operation runs under a `FormulaLimits` budget. In Rust, `set_cell_formula_with_limits`, `fill_formula_with_limits`, `evaluate_formula_with_limits`, and `calculate_all_with_limits` take it as their last argument; the methods without `_with_limits` use `wb.default_formula_limits()`, the defaults for the workbook's [trust level](../guide/trust-levels.md). `FormulaLimits::secure_default()` and `FormulaLimits::default()` return the untrusted defaults. In Node.js, `setCellFormula`, `fillFormula`, `evaluateFormula`, and `calculateAll` take an optional `FormulaLimits` object as their last argument, and omitted fields use the workbook's defaults.

`per_formula_*` limits apply to one formula. `operation_*` limits add up over one operation: a whole `calculate_all`, one `evaluate_formula` call, or one formula edit. Node.js requires each value to be a finite, non-negative safe integer. On an untrusted workbook, a value above its ceiling is rejected with a resource-limit error before anything runs. A trusted workbook has no ceilings except that nesting depth stays at most 128 and binary chain depth at most 4,096.

| Rust field | Node.js field | Default | Trusted | Ceiling | Bounds |
| --- | --- | --- | --- | --- | --- |
| `per_formula_input_bytes` | `perFormulaInputBytes` | 32,768 | 32,768 | 65,536 | UTF-8 bytes of one formula's text |
| `per_formula_nesting_depth` | `perFormulaNestingDepth` | 64 | 128 | 128 | Nested functions, parentheses, and unary operators in one formula |
| `per_formula_binary_chain_depth` | `perFormulaBinaryChainDepth` | 512 | 4,096 | 4,096 | Binary operators chained in one formula |
| `per_formula_tokens` | `perFormulaTokens` | 16,384 | 65,536 | 65,536 | Tokens in one formula |
| `per_formula_ast_nodes` | `perFormulaAstNodes` | 16,384 | 32,768 | 32,768 | Parsed nodes in one formula |
| `per_formula_read_bytes` | `perFormulaReadBytes` | 256 MiB | unlimited | 4 GiB | Memory one formula holds in values copied from the cells it reads, charged by range area |
| `per_formula_output_bytes` | `perFormulaOutputBytes` | 1 MiB | unlimited | 64 MiB | UTF-8 bytes of one text value a formula builds, for example with `&`, `CONCAT`, `REPT`, `SUBSTITUTE`, or `TEXT` |
| `operation_input_bytes` | `operationInputBytes` | 256 MiB | unlimited | 4 GiB | Formula text parsed or scanned |
| `operation_tokens` | `operationTokens` | 268,435,456 | unlimited | 4,294,967,296 | Tokens across all formulas |
| `operation_ast_nodes` | `operationAstNodes` | 16,777,216 | unlimited | 67,108,864 | Parsed nodes kept during one calculation |
| `operation_range_cells` | `operationRangeCells` | 268,435,456 | unlimited | 4,294,967,296 | Cells in the area of each range read, empty cells included, or targeted by a formula edit |
| `operation_dependency_edges` | `operationDependencyEdges` | 67,108,864 | unlimited | 1,073,741,824 | References between formula cells while ordering a calculation |
| `operation_ready_queue_ops` | `operationReadyQueueOps` | 8,388,608 | unlimited | 33,554,432 | Ordering work, two per formula |
| `operation_evaluation_steps` | `operationEvaluationSteps` | 67,108,864 | unlimited | 1,073,741,824 | Evaluated nodes plus loop work inside functions |
| `operation_match_work` | `operationMatchWork` | 4,294,967,296 | unlimited | 68,719,476,736 | Wildcard and criteria matching |
| `operation_output_bytes` | `operationOutputBytes` | 1 GiB | unlimited | 16 GiB | All text that evaluation produces, including intermediate values, plus the formula text and results a formula edit writes |
| `operation_read_bytes` | `operationReadBytes` | 4 GiB | unlimited | 64 GiB | All cell text copied into formula evaluation, counted separately from `operation_output_bytes` |

The Default column applies to untrusted workbooks, the Trusted column to trusted ones (including every new workbook), and the Ceiling column to explicit values on untrusted workbooks. Explicit values still apply on trusted workbooks.

`calculate_all` counts the formula cells before parsing any and checks two ready-queue operations per formula, so one calculation holds at most 4,194,304 formulas at the default.

Each range read is charged by its area before any cell is read: one unit of `operation_range_cells` and one `CellValue` slot (32 bytes on 64-bit builds) of `per_formula_read_bytes` per cell in the rectangle, empty cells included. The cells actually read are only those that hold values, so the charge is an upper bound on the work. On an untrusted workbook, one whole column costs 1,048,576 range cells and 32 MiB of the formula's read window. At the defaults, one calculation can read about 256 whole columns and one formula about 8, and a whole-sheet range such as `A1:XFD1048576` is rejected before any cell is read. A whole row costs 16,384 cells.

Exceeding a limit raises a resource-limit error (`Error::ResourceLimitExceeded` in Rust; check it with `isResourceLimitError` in Node.js) that carries the category, dimension, limit, observed value, and stage. `per_formula_read_bytes` reports the dimension `retained_bytes`; `per_formula_output_bytes`, `operation_read_bytes`, and `operation_output_bytes` report `output_bytes`; too many formulas reports `operation_count`. A failed operation changes no cell.

When the exceeded limit is an untrusted default, the message ends with the [trust hint](../guide/trust-levels.md#the-error-hint).

The defaults admit large workbooks, and evaluating a hostile file under them can use several gigabytes of memory. For untrusted files, pass lower limits; [Migrating to 1.1](../guide/migration-v1-1.md#untrusted-input) shows a conservative profile.

**Rust:**

```rust
use sheetkit::FormulaLimits;

let limits = FormulaLimits {
    operation_range_cells: 1_000_000,
    operation_output_bytes: 64 * 1024 * 1024,
    ..wb.default_formula_limits()
};
wb.calculate_all_with_limits(limits)?;
```

**TypeScript:**

```typescript
wb.calculateAll({ operationRangeCells: 1_000_000, operationOutputBytes: 64 * 1024 * 1024 });
```

### Custom cell data providers

The evaluator reads cells through the `CellDataProvider` trait in `sheetkit_core::formula`. Workbook methods use a built-in provider; implement the trait to evaluate formulas against your own data with `sheetkit_core::formula::evaluate`.

`occupied_cells(sheet, area, out)` lets the evaluator read a large range over its occupied cells only. An implementation appends to `out`, in row-major order (row, then column), the `(col, row)` of every cell in `area` (a `CellArea` with inclusive 1-based `min_col`, `min_row`, `max_col`, and `max_row`) that can read as anything other than `CellValue::Empty`, and returns `OccupiedCells::Listed`. A position it does not append must read as `Empty` and must not hold a formula; listing extra positions is allowed. Grow `out` with `try_reserve` and return an error when allocation fails.

The default implementation returns `OccupiedCells::Unsupported`, and the evaluator then reads every position of the area through `get_cell`, as before. Existing implementations compile and behave unchanged, but a whole-sheet range then costs 17,179,869,184 calls to `get_cell`. Implement `occupied_cells` when your formulas use large or whole-column ranges.

Some public helpers still read every position of a range: `Evaluator::expand_range`, `Evaluator::flatten_args_to_values`, and `functions::collect_criteria_range_values` build a value for every cell in the area, and `build_dependency_graph` and `build_dependency_graph_from_parsed` count each cell of a range against the untrusted default dependency-edge limit. The evaluator's own functions and `calculate_all` do not use them.

### Supported Functions (164)

#### Math (23 functions)

`SUM`, `ABS`, `INT`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `MOD`, `POWER`, `SQRT`, `CEILING`, `FLOOR`, `SIGN`, `RAND`, `RANDBETWEEN`, `PI`, `LOG`, `LOG10`, `LN`, `EXP`, `PRODUCT`, `QUOTIENT`, `FACT`, `SUMIF`, `SUMIFS`

#### Statistical (15 functions)

`AVERAGE`, `COUNT`, `COUNTA`, `MIN`, `MAX`, `AVERAGEIF`, `AVERAGEIFS`, `COUNTBLANK`, `COUNTIF`, `COUNTIFS`, `MEDIAN`, `MODE`, `LARGE`, `SMALL`, `RANK`

#### Text (18 functions)

`LEN`, `LOWER`, `UPPER`, `TRIM`, `LEFT`, `RIGHT`, `MID`, `CONCATENATE`, `CONCAT`, `FIND`, `SEARCH`, `SUBSTITUTE`, `REPLACE`, `REPT`, `EXACT`, `T`, `PROPER`, `VALUE`, `TEXT`

#### Logical (11 functions)

`IF`, `AND`, `OR`, `NOT`, `TRUE`, `FALSE`, `IFERROR`, `IFNA`, `IFS`, `SWITCH`, `XOR`

#### Information (13 functions)

`ISNUMBER`, `ISTEXT`, `ISBLANK`, `ISERROR`, `ISERR`, `ISNA`, `ISLOGICAL`, `ISEVEN`, `ISODD`, `TYPE`, `N`, `NA`, `ERROR.TYPE`

#### Date/Time (17 functions)

`DATE`, `TODAY`, `NOW`, `YEAR`, `MONTH`, `DAY`, `HOUR`, `MINUTE`, `SECOND`, `DATEDIF`, `EDATE`, `EOMONTH`, `DATEVALUE`, `WEEKDAY`, `WEEKNUM`, `NETWORKDAYS`, `WORKDAY`

`DATE` returns `#NUM!` when the resulting date is before `1899-12-31` (serial `0`) or after `9999-12-31` (`DATE(1900,1,0)` returns `0`).

`TODAY()` and `NOW()` resolve the local time zone through `jiff::tz::TimeZone::system()`, which first reuses a cached successful lookup for up to five minutes. On a cache miss, it checks `TZ` when set (including on Windows) before the platform setting. Jiff resolves zone names in its selected time-zone database, which may be bundled. Set `TZ` before starting the process to avoid reusing a previously cached zone. A set `TZ` it cannot resolve or a failed platform lookup is not cached and yields `Etc/Unknown`, which behaves like UTC. On Windows, jiff maps the Windows time-zone key to an IANA zone; behavior with Windows' automatic daylight-saving adjustment disabled has not been verified. Clock readings before 1970 or outside jiff's instant range (`-009999-01-02T01:59:59Z` through `9999-12-30T22:00:00.999999999Z`) no longer cause a panic (1.0.1 panicked for clocks before 1970); out-of-range clocks return `#NUM!`.

#### Lookup (11 functions)

`VLOOKUP`, `HLOOKUP`, `INDEX`, `MATCH`, `LOOKUP`, `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `CHOOSE`, `ADDRESS`

#### Financial (21 functions)

`FV`, `PV`, `NPV`, `IRR`, `PMT`, `IPMT`, `PPMT`, `RATE`, `NPER`, `DB`, `DDB`, `SLN`, `SYD`, `EFFECT`, `NOMINAL`, `DOLLARDE`, `DOLLARFR`, `CUMIPMT`, `CUMPRINC`, `XNPV`, `XIRR`

#### Engineering (33 functions)

`BIN2DEC`, `BIN2HEX`, `BIN2OCT`, `DEC2BIN`, `DEC2HEX`, `DEC2OCT`, `HEX2BIN`, `HEX2DEC`, `HEX2OCT`, `OCT2BIN`, `OCT2DEC`, `OCT2HEX`, `DELTA`, `GESTEP`, `ERF`, `ERFC`, `COMPLEX`, `IMREAL`, `IMAGINARY`, `IMABS`, `IMARGUMENT`, `IMCONJUGATE`, `IMSUM`, `IMSUB`, `IMPRODUCT`, `IMDIV`, `IMPOWER`, `IMSQRT`, `CONVERT`, `BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`

> Note: Function names are case-insensitive. Unsupported functions return an error. The evaluator supports cell references (A1, $B$2), range references (A1:C10), whole-column and whole-row references (A:A, 1:1), cross-sheet references (Sheet2!A1), and standard arithmetic operators (+, -, *, /, ^, &, comparison operators).

---

## Pivot Tables

Pivot tables summarize data from a source range into a structured report.

### `add_pivot_table` / `addPivotTable`

Add a pivot table to the workbook.

**Rust:**

```rust
use sheetkit::pivot::{PivotTableConfig, PivotField, PivotDataField, AggregateFunction};

let config = PivotTableConfig {
    name: "SalesPivot".to_string(),
    source_sheet: "Data".to_string(),
    source_range: "A1:D100".to_string(),
    target_sheet: "PivotSheet".to_string(),
    target_cell: "A1".to_string(),
    rows: vec![PivotField { name: "Region".to_string() }],
    columns: vec![PivotField { name: "Quarter".to_string() }],
    data: vec![PivotDataField {
        name: "Revenue".to_string(),
        function: AggregateFunction::Sum,
        display_name: Some("Total Revenue".to_string()),
    }],
};
wb.add_pivot_table(&config)?;
```

**TypeScript:**

```typescript
wb.addPivotTable({
    name: "SalesPivot",
    sourceSheet: "Data",
    sourceRange: "A1:D100",
    targetSheet: "PivotSheet",
    targetCell: "A1",
    rows: [{ name: "Region" }],
    columns: [{ name: "Quarter" }],
    data: [{
        name: "Revenue",
        function: "sum",
        displayName: "Total Revenue",
    }],
});
```

> Note (Node.js): each `data[].function` must be a supported aggregate (`sum`, `count`, `average`, `max`, `min`, `product`, `countNums`, `stdDev`, `stdDevP`, `var`, `varP`). Unknown values return an error.

### `get_pivot_tables` / `getPivotTables`

Get all pivot tables in the workbook.

**Rust:**

```rust
let tables: Vec<PivotTableInfo> = wb.get_pivot_tables();
for t in &tables {
    println!("{}: {} -> {}", t.name, t.source_range, t.location);
}
```

**TypeScript:**

```typescript
const tables = wb.getPivotTables();
```

### `delete_pivot_table` / `deletePivotTable`

Delete a pivot table by name.

**Rust:**

```rust
wb.delete_pivot_table("SalesPivot")?;
```

**TypeScript:**

```typescript
wb.deletePivotTable("SalesPivot");
```

### PivotTableConfig

| Field | Type | Description |
| --- | --- | --- |
| `name` | `String` / `string` | Pivot table name |
| `source_sheet` | `String` / `string` | Source data sheet name |
| `source_range` | `String` / `string` | Source data range (e.g., "A1:D100") |
| `target_sheet` | `String` / `string` | Target sheet for the pivot table |
| `target_cell` | `String` / `string` | Top-left cell of the pivot table |
| `rows` | `Vec<PivotField>` / `PivotField[]` | Row fields |
| `columns` | `Vec<PivotField>` / `PivotField[]` | Column fields |
| `data` | `Vec<PivotDataField>` / `PivotDataField[]` | Data/value fields |

### PivotDataField

| Field | Type | Description |
| --- | --- | --- |
| `name` | `String` / `string` | Column name from source data header |
| `function` | `AggregateFunction` / `string` | Aggregate function |
| `display_name` | `Option<String>` / `string?` | Custom display name |

### Aggregate Functions

| Rust | TypeScript | Description |
| --- | --- | --- |
| `AggregateFunction::Sum` | `"sum"` | Sum of values |
| `AggregateFunction::Count` | `"count"` | Count of entries |
| `AggregateFunction::Average` | `"average"` | Average |
| `AggregateFunction::Max` | `"max"` | Maximum |
| `AggregateFunction::Min` | `"min"` | Minimum |
| `AggregateFunction::Product` | `"product"` | Product |
| `AggregateFunction::CountNums` | `"countNums"` | Count of numeric values |
| `AggregateFunction::StdDev` | `"stdDev"` | Standard deviation (sample) |
| `AggregateFunction::StdDevP` | `"stdDevP"` | Standard deviation (population) |
| `AggregateFunction::Var` | `"var"` | Variance (sample) |
| `AggregateFunction::VarP` | `"varP"` | Variance (population) |

---

## StreamWriter

`StreamWriter` provides a forward-only streaming API for writing large sheets. `StreamWriter` spools completed row XML to a temporary file instead of keeping all rows in memory; it buffers the current row and keeps sheet metadata such as column settings and merged ranges in memory. Each `write_row()` call serializes the row as XML and writes it through a `BufWriter` to a temporary file created with `tempfile::tempfile()`. Dropping an unapplied writer closes that file; applying the writer flushes the buffer and transfers the file to the workbook, which reads the recorded row bytes from it into the ZIP archive on each save without loading the full sheet into memory. On Unix, `tempfile::tempfile()` creates the file without a directory entry where supported, and otherwise creates it by name and attempts to unlink it immediately; on Windows, it marks the file delete-on-close.

Rows must be written in ascending order. Streamed sheets use inline strings, so they do not need to remap shared-string table (SST) indexes. Cell values in streamed sheets cannot be read directly after `apply_stream_writer` -- save and reopen the workbook to read the data.

`apply_stream_writer` accepts cell, row, and column style IDs that are not registered yet, so styles can be added with `add_style` after streaming. Every save checks them: `save`, `save_to_buffer`, the password saves, and their Node.js sync and async forms fail with `StyleNotFound` (`style not found: <id>`, naming the largest missing ID) while a streamed cell, row, or column uses an ID that does not exist in the stylesheet. The check runs before any output is written, so an existing destination file is left unchanged. Style indexes in worksheets loaded from a file are not checked and are written back unchanged.

### Basic Workflow

1. Create a stream writer from the workbook
2. Set column widths and other column settings (must be done BEFORE writing any rows)
3. Write rows in ascending order
4. Apply the stream writer back to the workbook

**Rust:**

```rust
use sheetkit::cell::CellValue;

let mut sw = wb.new_stream_writer("LargeSheet")?;

// Set column widths BEFORE writing rows
sw.set_col_width(1, 20.0)?;
sw.set_col_width(2, 15.0)?;

// Write header
sw.write_row(1, &[
    CellValue::from("Name"),
    CellValue::from("Score"),
])?;

// Write data rows
for i in 2..=1000 {
    sw.write_row(i, &[
        CellValue::from(format!("Item {}", i - 1)),
        CellValue::from(i as f64 * 1.5),
    ])?;
}

// Apply to workbook
let sheet_index = wb.apply_stream_writer(sw)?;
wb.save("large_output.xlsx")?;
```

**TypeScript:**

```typescript
const sw = wb.newStreamWriter("LargeSheet");

// Set column widths BEFORE writing rows
sw.setColWidth(1, 20.0);
sw.setColWidth(2, 15.0);

// Write header
sw.writeRow(1, ["Name", "Score"]);

// Write data rows
for (let i = 2; i <= 1000; i++) {
    sw.writeRow(i, [`Item ${i - 1}`, i * 1.5]);
}

// Apply to workbook
const sheetIndex = wb.applyStreamWriter(sw);
await wb.save("large_output.xlsx");
```

### StreamWriter API

#### `set_col_width(col, width)` / `setColWidth(col, width)`

Set the width of a single column. Column numbers are 1-based. Must be called before any `write_row`. The width must be from 0 to 255, as for `Workbook::set_col_width`; otherwise `ColumnWidthExceeded` is returned. The same applies to `set_col_width_range`.

#### `set_col_width_range(min, max, width)` / `setColWidthRange(min, max, width)`

Set the width for a range of columns (inclusive). Must be called before any `write_row`.

#### `write_row(row, values)` / `writeRow(row, values)`

Write a row of values. Row numbers are 1-based and must be written in ascending order. In Node.js, `writeRow`, `writeRows`, and `writeRowWithStyle` accept `CellValueInput` (including `DateValueInput` with optional `iso?: string | null` and `FormulaValueInput`) and accept `iso: null` directly.

A `CellValue::Date` (or a formula's cached `CellValue::Date`) written through `StreamWriter` is emitted as `t="d"` (`YYYY-MM-DDTHH:MM:SS`, rounded to the nearest second) only when `floor(serial)` is in `1..=2958465` (years `1900..=9999`) and the rounded time is below `24:00:00`. Other finite date serials are written as numeric cells without a `t` attribute, retaining any style (`s`) and formula (`<f>`), so without a date number-format style (or under `DateInterpretation::CellType`) they read back as a number or numeric cached formula result. Non-finite date serials (including cached formula dates) are rejected before writing with `StreamNonFiniteValue`.

#### `add_merge_cell(reference)` / `addMergeCell(reference)`

Register a merge cell range (e.g., "A1:C1"). The range is stored in canonical form: `$` markers are dropped, letters are uppercased, and reversed endpoints are reordered. Adding an equivalent range again does nothing; a range that overlaps a different registered range returns `MergeCellOverlap`.

**Rust:**

```rust
sw.add_merge_cell("A1:C1")?;
```

**TypeScript:**

```typescript
sw.addMergeCell("A1:C1");
```

#### Additional StreamWriter Methods

##### `set_freeze_panes(cell)` / `setFreezePanes(cell)`

Set freeze panes for the streamed sheet. Must be called before writing any rows.

##### `set_col_style(col, style_id)` / `setColStyle(col, styleId)`

Set column style. Must be called before writing any rows.

##### `set_col_visible(col, visible)` / `setColVisible(col, visible)`

Set column visibility. Must be called before writing any rows.

##### `set_col_outline_level(col, level)` / `setColOutlineLevel(col, level)`

Set column outline level (0-7). Must be called before writing any rows.

##### `write_row_with_style(row, values, style_id)` / `writeRowWithStyle(row, values, styleId)`

Write a row with a specific style ID applied to all cells.

**Rust:**

```rust
use sheetkit::stream::StreamRowOptions;

sw.set_freeze_panes("A2")?; // freeze row 1
sw.set_col_visible(3, false)?; // hide column C
sw.set_col_style(1, style_id)?;

sw.write_row_with_style(1, &values, style_id)?;

// For more control, use write_row_with_options (Rust only):
sw.write_row_with_options(2, &values, &StreamRowOptions {
    height: Some(25.0),
    visible: Some(true),
    outline_level: Some(1),
    style_id: Some(style_id),
})?;
```

**TypeScript:**

```typescript
sw.setFreezePanes("A2"); // freeze row 1
sw.setColVisible(3, false); // hide column C
sw.setColStyle(1, styleId);
sw.writeRowWithStyle(1, ["Name", "Score"], styleId);
```

> Important: Column widths, visibility, styles, outline levels, and freeze panes must ALL be set before the first `write_row` call. Setting them after writing any rows returns an error.

##### `close()` / `[Symbol.dispose]()` (Node.js only)

Discard a writer that will not be applied and release its temporary file now instead of at garbage collection. Later calls do nothing, and other methods then throw `StreamWriter already consumed`. `using sw = wb.newStreamWriter("Draft")` calls it at the end of the block. In Rust, dropping the `StreamWriter` releases the file.

```typescript
const sw = wb.newStreamWriter("Draft");
try {
    sw.writeRow(1, ["value"]);
    wb.applyStreamWriter(sw);
} finally {
    sw.close(); // no-op after a successful apply
}
```

---

## Utility Functions

These utility functions are available in the Rust API only (`sheetkit_core::utils::cell_ref`).

### `cell_name_to_coordinates`

Convert an A1-style cell reference to 1-based (column, row) coordinates. Supports absolute references (e.g., "$B$3").

```rust
use sheetkit_core::utils::cell_ref::cell_name_to_coordinates;

let (col, row) = cell_name_to_coordinates("B3")?;
assert_eq!((col, row), (2, 3));

let (col, row) = cell_name_to_coordinates("$AA$100")?;
assert_eq!((col, row), (27, 100));
```

### `coordinates_to_cell_name`

Convert 1-based (column, row) coordinates to an A1-style cell reference.

```rust
use sheetkit_core::utils::cell_ref::coordinates_to_cell_name;

let name = coordinates_to_cell_name(2, 3)?;
assert_eq!(name, "B3");
```

### `column_name_to_number`

Convert a column letter name to a 1-based column number.

```rust
use sheetkit_core::utils::cell_ref::column_name_to_number;

assert_eq!(column_name_to_number("A")?, 1);
assert_eq!(column_name_to_number("Z")?, 26);
assert_eq!(column_name_to_number("AA")?, 27);
assert_eq!(column_name_to_number("XFD")?, 16384);
```

### `column_number_to_name`

Convert a 1-based column number to its letter name.

```rust
use sheetkit_core::utils::cell_ref::column_number_to_name;

assert_eq!(column_number_to_name(1)?, "A");
assert_eq!(column_number_to_name(26)?, "Z");
assert_eq!(column_number_to_name(27)?, "AA");
assert_eq!(column_number_to_name(16384)?, "XFD");
```

> These cell-reference utilities are Rust-only. Pass cell references such as `A1` directly in TypeScript.

### Date Conversion Functions (Rust only)

Available in `sheetkit_core::cell` (also re-exported from `sheetkit` and `sheetkit::cell`):

- `date_to_serial(jiff::civil::Date) -> f64` -- Convert a `jiff::civil::Date` (years `-9999` through `9999`) to an Excel serial number.
- `datetime_to_serial(jiff::civil::DateTime) -> f64` -- Convert a `jiff::civil::DateTime` (years `-9999` through `9999`) to an Excel serial number with a fractional time part (sub-second precision is ignored).
- `serial_to_date(f64) -> Option<jiff::civil::Date>` -- Convert an Excel serial number to a date by flooring to its whole serial day. Returns `None` for non-finite values, values below 1, and serials with `floor(serial) >= 2958466` (after 9999-12-31; `2958465.5` still maps to `9999-12-31`).
- `serial_to_datetime(f64) -> Option<jiff::civil::DateTime>` -- Convert an Excel serial number to a datetime with the fractional time rounded to the nearest second. Returns `None` wherever `serial_to_date` returns `None`, or when the rounded time reaches 24:00:00.

`CellValue` also implements `From<jiff::civil::Date>` and `From<jiff::civil::DateTime>`.

```rust
use sheetkit_core::cell::{date_to_serial, serial_to_date};

let date = jiff::civil::date(2025, 6, 15);
let serial = date_to_serial(date);
let roundtrip = serial_to_date(serial).unwrap();
assert_eq!(date, roundtrip);
```

> Note: Excel's 1900 date system treats 1900 as a leap year even though February 29, 1900 did not exist. These functions account for that offset (March 1, 1900 is serial 61), and `serial_to_date` and `serial_to_datetime` map serial 60 to February 28, 1900.

`jiff::civil::Date` and `jiff::civil::DateTime` are serde-serializable (`jiff`'s `serde` feature is enabled in `sheetkit-core`).

The `-9999..=9999` year range applies at the public Rust `jiff` conversion boundary: `date_to_serial`, `datetime_to_serial`, and `CellValue::from` accept only `jiff::civil::Date` / `jiff::civil::DateTime` values in years `-9999` through `9999` (1.0.1's `chrono` types allowed `-262143` through `262142`), and `serial_to_date` / `serial_to_datetime` return `None` after `9999-12-31` (1.0.1 converted through `262142-12-31`). Separately, for newly written values, `StreamWriter` date cells and cached formula date results set through the write APIs emit `t="d"` only for serials converting to `YYYY-MM-DDTHH:MM:SS` in years `1900..=9999` with rounded time below `24:00:00` (unchanged `t="d"` cells already in an opened workbook are not converted to numbers on save), and `DATE` returns `#NUM!` before serial `0`. See [DateValue (TypeScript)](./cell.md#datevalue-typescript) and [Migrating to 1.1](../guide/migration-v1-1.md).

### `is_date_num_fmt(num_fmt_id)` (Rust only)

Check whether a built-in number format ID represents a date or time format. Returns `true` for IDs 14-22 and 45-47.

```rust
use sheetkit::is_date_num_fmt;

assert!(is_date_num_fmt(14));   // m/d/yyyy
assert!(is_date_num_fmt(22));   // m/d/yyyy h:mm
assert!(!is_date_num_fmt(0));   // General
assert!(!is_date_num_fmt(49));  // @
```

### `is_date_format_code(code)` (Rust only)

Check whether a custom number format string represents a date or time format. Returns `true` if the format code contains date/time tokens (y, m, d, h, s) outside of quoted strings and escaped characters.

```rust
use sheetkit::is_date_format_code;

assert!(is_date_format_code("yyyy-mm-dd"));
assert!(is_date_format_code("h:mm:ss AM/PM"));
assert!(!is_date_format_code("#,##0.00"));
assert!(!is_date_format_code("0%"));
```

---

## Sparklines

Sparklines are mini-charts embedded in worksheet cells. SheetKit supports three sparkline types: Line, Column, and Win/Loss. Excel defines 36 style presets (indices 0-35).

Sparklines are stored as x14 worksheet extensions in the OOXML package and persist through save/open roundtrips.

### Types

#### `SparklineType` (Rust) / `sparklineType` (TypeScript)

| Value | Rust | TypeScript | OOXML |
| ------- | ------ | ------------ | ------- |
| Line | `SparklineType::Line` | `"line"` | (default, omitted) |
| Column | `SparklineType::Column` | `"column"` | `"column"` |
| Win/Loss | `SparklineType::WinLoss` | `"winloss"` or `"stacked"` | `"stacked"` |

#### `SparklineConfig` (Rust)

```rust
use sheetkit::SparklineConfig;

let config = SparklineConfig::new("Sheet1!A1:A10", "B1");
```

Fields:

| Field | Type | Default | Description |
| ------- | ------ | --------- | ------------- |
| `data_range` | `String` | (required) | Data source range (e.g., `"Sheet1!A1:A10"`) |
| `location` | `String` | (required) | Cell where sparkline is rendered (e.g., `"B1"`) |
| `sparkline_type` | `SparklineType` | `Line` | Sparkline chart type |
| `markers` | `bool` | `false` | Show data markers |
| `high_point` | `bool` | `false` | Highlight highest point |
| `low_point` | `bool` | `false` | Highlight lowest point |
| `first_point` | `bool` | `false` | Highlight first point |
| `last_point` | `bool` | `false` | Highlight last point |
| `negative_points` | `bool` | `false` | Highlight negative values |
| `show_axis` | `bool` | `false` | Show horizontal axis |
| `line_weight` | `Option<f64>` | `None` | Line weight in points |
| `style` | `Option<u32>` | `None` | Style preset index (0-35) |

#### `JsSparklineConfig` (TypeScript)

```typescript
const config = {
  dataRange: 'Sheet1!A1:A10',
  location: 'B1',
  sparklineType: 'line',    // "line" | "column" | "winloss" | "stacked"
  markers: true,
  highPoint: false,
  lowPoint: false,
  firstPoint: false,
  lastPoint: false,
  negativePoints: false,
  showAxis: false,
  lineWeight: 0.75,
  style: 1,
};
```

### Workbook.addSparkline / Workbook::add_sparkline

Add a sparkline to a worksheet.

**Rust:**

```rust
use sheetkit::{Workbook, SparklineConfig, SparklineType};

let mut wb = Workbook::new();

let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
config.sparkline_type = SparklineType::Column;
config.markers = true;
config.high_point = true;

wb.add_sparkline("Sheet1", &config).unwrap();
```

**TypeScript:**

```typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.addSparkline('Sheet1', {
  dataRange: 'Sheet1!A1:A10',
  location: 'B1',
  sparklineType: 'column',
  markers: true,
  highPoint: true,
});
```

### Workbook.getSparklines / Workbook::get_sparklines

Retrieve all sparklines for a worksheet.

**Rust:**

```rust
let sparklines = wb.get_sparklines("Sheet1").unwrap();
for s in &sparklines {
    println!("{} -> {}", s.data_range, s.location);
}
```

**TypeScript:**

```typescript
const sparklines = wb.getSparklines('Sheet1');
for (const s of sparklines) {
  console.log(`${s.dataRange} -> ${s.location}`);
}
```

### Workbook.removeSparkline / Workbook::remove_sparkline

Remove a sparkline by its location cell reference.

**Rust:**

```rust
wb.remove_sparkline("Sheet1", "B1").unwrap();
```

**TypeScript:**

```typescript
wb.removeSparkline('Sheet1', 'B1');
```

### Validation

The `validate_sparkline_config` function (Rust) checks that:

- `data_range` is not empty
- `location` is not empty
- `line_weight` (if set) is finite and positive
- `style` (if set) is in range 0-35

Validation is automatically applied when calling `add_sparkline`.

```rust
use sheetkit_core::sparkline::{SparklineConfig, validate_sparkline_config};

let config = SparklineConfig::new("Sheet1!A1:A10", "B1");
validate_sparkline_config(&config).unwrap(); // Ok
```

## Theme Colors

Resolve theme color slots (dk1, lt1, dk2, lt2, accent1-6, hlink, folHlink) with optional tint.

### Workbook.getThemeColor (Node.js) / Workbook::get_theme_color (Rust)

| Parameter | Type              | Description                                      |
| --------- | ----------------- | ------------------------------------------------ |
| index     | `u32` / `number`  | Theme color index (0-11)                         |
| tint      | `Option<f64>` / `number \| null` | Tint value: positive lightens, negative darkens |

**Returns:** ARGB hex string (e.g. `"FF4472C4"`) or `None`/`null` if out of range.

**Theme Color Indices:**

| Index | Slot Name | Default Color |
| ----- | --------- | ------------- |
| 0     | dk1       | FF000000      |
| 1     | lt1       | FFFFFFFF      |
| 2     | dk2       | FF44546A      |
| 3     | lt2       | FFE7E6E6      |
| 4     | accent1   | FF4472C4      |
| 5     | accent2   | FFED7D31      |
| 6     | accent3   | FFA5A5A5      |
| 7     | accent4   | FFFFC000      |
| 8     | accent5   | FF5B9BD5      |
| 9     | accent6   | FF70AD47      |
| 10    | hlink     | FF0563C1      |
| 11    | folHlink  | FF954F72      |

#### Node.js

```javascript
const wb = new Workbook();

// Get accent1 color (no tint)
const color = wb.getThemeColor(4, null); // "FF4472C4"

// Lighten black by 50%
const lightened = wb.getThemeColor(0, 0.5); // "FF7F7F7F"

// Darken white by 50%
const darkened = wb.getThemeColor(1, -0.5); // "FF7F7F7F"

// Out of range returns null
const invalid = wb.getThemeColor(99, null); // null
```

#### Rust

```rust
let wb = Workbook::new();

// Get accent1 color (no tint)
let color = wb.get_theme_color(4, None); // Some("FF4472C4")

// Apply tint
let tinted = wb.get_theme_color(0, Some(0.5)); // Some("FF7F7F7F")
```

### Gradient Fill

The `FillStyle` type supports gradient fills via the `gradient` field.

#### Types

```rust
pub struct GradientFillStyle {
    pub gradient_type: GradientType, // Linear or Path
    pub degree: Option<f64>,         // Rotation angle for linear gradients
    pub left: Option<f64>,           // Path gradient coordinates (0.0-1.0)
    pub right: Option<f64>,
    pub top: Option<f64>,
    pub bottom: Option<f64>,
    pub stops: Vec<GradientStop>,    // Color stops
}

pub struct GradientStop {
    pub position: f64,     // Position (0.0-1.0)
    pub color: StyleColor, // Color at this stop
}

pub enum GradientType {
    Linear,
    Path,
}
```

#### Rust Example

```rust
use sheetkit::*;

let mut wb = Workbook::new();
let style_id = wb.add_style(&Style {
    fill: Some(FillStyle {
        pattern: PatternType::None,
        fg_color: None,
        bg_color: None,
        gradient: Some(GradientFillStyle {
            gradient_type: GradientType::Linear,
            degree: Some(90.0),
            left: None,
            right: None,
            top: None,
            bottom: None,
            stops: vec![
                GradientStop {
                    position: 0.0,
                    color: StyleColor::Rgb("FFFFFFFF".to_string()),
                },
                GradientStop {
                    position: 1.0,
                    color: StyleColor::Rgb("FF4472C4".to_string()),
                },
            ],
        }),
    }),
    ..Style::default()
})?;
```

---

## Rich Text

Rich text allows a single cell to contain multiple text segments (runs), each with independent formatting such as font, size, bold, italic, and color.

### `RichTextRun` Type

Each run in a rich text cell is described by a `RichTextRun`.

**Rust:**

```rust
pub struct RichTextRun {
    pub text: String,
    pub font: Option<String>,
    pub size: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub color: Option<String>,
}
```

**TypeScript:**

```typescript
interface RichTextRun {
  text: string;
  font?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;  // RGB hex string, e.g. "#FF0000"
}
```

### `set_cell_rich_text` / `setCellRichText`

Set a cell value to rich text with multiple formatted runs.

**Rust:**

```rust
use sheetkit::{Workbook, RichTextRun};

let mut wb = Workbook::new();
let runs = vec![
    RichTextRun {
        text: "Bold text".to_string(),
        font: Some("Arial".to_string()),
        size: Some(14.0),
        bold: true,
        italic: false,
        color: Some("#FF0000".to_string()),
    },
    RichTextRun {
        text: " normal text".to_string(),
        font: None,
        size: None,
        bold: false,
        italic: false,
        color: None,
    },
];
wb.set_cell_rich_text("Sheet1", "A1", runs)?;
```

**TypeScript:**

```typescript
const wb = new Workbook();
wb.setCellRichText("Sheet1", "A1", [
  { text: "Bold text", font: "Arial", size: 14, bold: true, color: "#FF0000" },
  { text: " normal text" },
]);
```

### `get_cell_rich_text` / `getCellRichText`

Retrieve the rich text runs for a cell. Returns `None`/`null` for non-rich-text cells.

**Rust:**

```rust
let runs = wb.get_cell_rich_text("Sheet1", "A1")?;
if let Some(runs) = runs {
    for run in &runs {
        println!("Text: {:?}, Bold: {}", run.text, run.bold);
    }
}
```

**TypeScript:**

```typescript
const runs = wb.getCellRichText("Sheet1", "A1");
if (runs) {
  for (const run of runs) {
    console.log(`Text: ${run.text}, Bold: ${run.bold ?? false}`);
  }
}
```

### `CellValue::RichString` (Rust only)

Rich text cells use the `CellValue::RichString(Vec<RichTextRun>)` variant. When read through `get_cell_value`, the display value is the concatenation of all run texts.

```rust
match wb.get_cell_value("Sheet1", "A1")? {
    CellValue::RichString(runs) => {
        println!("Rich text with {} runs", runs.len());
    }
    _ => {}
}
```

### `rich_text_to_plain`

Utility function to extract the concatenated plain text from a slice of rich text runs.

**Rust:**

```rust
use sheetkit::rich_text_to_plain;

let plain = rich_text_to_plain(&runs);
```

---

## File Encryption

File-level encryption protects the entire .xlsx file with a password. Encrypted files use an OLE/CFB compound container instead of a plain ZIP archive. SheetKit supports:

- **Decryption**: Standard Encryption (Office 2007, AES-128/192/256-ECB + SHA-1, no integrity check) and Agile Encryption (Office 2010+, AES-CBC + SHA-1/SHA-2, HMAC-verified)
- **Encryption**: Agile Encryption (AES-256-CBC + SHA-512, 100,000 iterations)

> Requires the `encryption` feature in Rust: `sheetkit = { features = ["encryption"] }`. Node.js bindings always include encryption support.

### `open_with_password(path, password)` / `openWithPasswordSync(path, password)`

Open an encrypted .xlsx file with the given password. Returns an error if the password is incorrect or the file uses an unsupported encryption method.

**Rust:**

```rust
let wb = Workbook::open_with_password("encrypted.xlsx", "secret")?;
```

**TypeScript:**

```typescript
// Sync
const wb = Workbook.openWithPasswordSync("encrypted.xlsx", "secret");

// Async
const wb2 = await Workbook.openWithPassword("encrypted.xlsx", "secret");
```

### Encryption scheme and authenticated opens

Standard Encryption has no integrity check: a file modified in transit or storage can still decrypt and open, with altered content. Agile files are rejected before parsing when their HMAC does not match. Two APIs expose the difference:

- `Workbook::encryption_type()` / `wb.encryptionType` returns the scheme of the container the workbook was opened from: `Some(EncryptionType::Standard)` / `'standard'`, `Some(EncryptionType::Agile)` / `'agile'`, or `None` / `null` when it was not opened with a password. Encrypted saves always use Agile Encryption; the value does not change on save.
- `OpenOptions::require_authenticated_encryption` / `requireAuthenticatedEncryption` (default `false`) rejects Standard Encryption with `Error::UnsupportedEncryption` before any password derivation, whether or not the password is correct.

**Rust:**

```rust
let opts = OpenOptions::new().require_authenticated_encryption(true);
let wb = Workbook::open_with_password_with_options("encrypted.xlsx", "secret", &opts)?;
assert_eq!(wb.encryption_type(), Some(sheetkit::EncryptionType::Agile));
```

**TypeScript:**

```typescript
const wb = Workbook.openWithPasswordSync("encrypted.xlsx", "secret", {
  requireAuthenticatedEncryption: true,
});
wb.encryptionType; // 'agile'
```

### `save_with_password(path, password)` / `saveWithPassword(path, password)`

Save the workbook as an encrypted .xlsx file using Agile Encryption.

**Rust:**

```rust
wb.save_with_password("encrypted.xlsx", "secret")?;
```

**TypeScript:**

```typescript
// Sync
wb.saveWithPasswordSync("encrypted.xlsx", "secret");

// Async
await wb.saveWithPassword("encrypted.xlsx", "secret");
```

Like plain path saves, encrypted saves replace the destination atomically but do not flush it to storage by default. Use `save_with_password_with_options` with `SaveOptions { durable: true }` in Rust, or pass `{ durable: true }` as the fourth argument in Node.js, to flush the file and sync its directory. See [Opt-in save durability](../guide/migration-v1.md#durable-saves).

### Large encrypted workbooks

Encrypted saves and opens use the encryption limits of the workbook's [trust level](../guide/trust-levels.md). Untrusted workbooks process the package in memory, with a 128 MiB default and 2 GiB ceilings. Trusted workbooks have no default limits and stream the package, so files with an encrypted package above 4 GiB can be saved and opened again:

- A trusted save writes the unencrypted package to a temporary file (in memory up to 256 MiB), encrypts it in 4 KiB segments into the destination's temporary file, then checks the output limit and renames the file into place. It needs free temporary disk of about twice the package size. The temporary files are removed when the save fails.
- A trusted open, from a path or a buffer, decrypts into memory up to 256 MiB and into a temporary file above that, about the package size on disk. An Agile package is verified against its HMAC before any of it is parsed. A workbook opened from the temporary file reads its parts from that file, not from the source.
- Explicit encryption limits (`crypt_limits` / `cryptLimits`) and `require_authenticated_encryption` apply in both modes.

In Node.js, `openBufferWithPassword` is also bounded by the largest `Buffer` the runtime allows. On 2026-11-18, Microsoft Excel 16.115 for Mac opened a 4.94 GB workbook saved by SheetKit, once as a plain file and once with a password, and its first and last cell values matched what was written. Other applications have not been checked.

### Error Types

| Error | Rust | TypeScript | Description |
| --- | --- | --- | --- |
| File is encrypted | `Error::FileEncrypted` | Error message: `"file is encrypted, password required"` | Returned by `open()` when the file is encrypted |
| Wrong password | `Error::IncorrectPassword` | Error message: `"incorrect password"` | Returned by `open_with_password()` with wrong password |
| Unsupported method | `Error::UnsupportedEncryption(String)` | Error message: `"unsupported encryption method: ..."` | The encryption version is not supported |
| Unauthenticated scheme refused | `Error::UnsupportedEncryption(String)` | Error message: `"unsupported encryption method: Standard Encryption has no integrity check and authenticated encryption is required"` | Standard Encryption opened with `require_authenticated_encryption` set |
| Malformed password (Node.js) | n/a (Rust `&str` cannot hold it) | Error message: `"invalid argument: password contains an unpaired UTF-16 surrogate"` | A password string with an unpaired UTF-16 surrogate, on open or save |

### Detecting Encrypted Files

When `open()` encounters an encrypted file, it returns `Error::FileEncrypted` instead of attempting to parse it. Use `open_with_password()` to open these files.

**Rust:**

```rust
match Workbook::open("file.xlsx") {
    Ok(wb) => { /* unencrypted file */ }
    Err(sheetkit::Error::FileEncrypted) => {
        let wb = Workbook::open_with_password("file.xlsx", "password")?;
    }
    Err(e) => return Err(e),
}
```

**TypeScript:**

```typescript
try {
  const wb = Workbook.openSync("file.xlsx");
} catch (e) {
  if (e instanceof Error && e.message.includes("encrypted")) {
    const wb = Workbook.openWithPasswordSync("file.xlsx", "password");
  }
}
```

### Encryption Details

| Property | Value |
| --- | --- |
| Algorithm | AES-256-CBC |
| Hash | SHA-512 |
| Key derivation iterations | 100,000 |
| Segment size | 4,096 bytes |
| Data integrity | HMAC-SHA512 |
| Container format | OLE/CFB (Compound File Binary) |

---

## Bulk Data Transfer

SheetKit provides three approaches for reading sheet data in the Node.js bindings, each with different memory and performance characteristics. All three use the same underlying binary buffer protocol internally.

### `getRows(sheet)` (TypeScript only)

Returns cell data in the original `JsRowData[]` format. The binary buffer is decoded transparently, so the return type is backward compatible with earlier versions. Each row contains an array of cell objects with column name, type, and value.

```typescript
const rows = wb.getRows('Sheet1');
for (const row of rows) {
  for (const cell of row.cells) {
    console.log(`${cell.column}: ${cell.value ?? cell.numberValue ?? cell.boolValue}`);
  }
}
```

This is the simplest API and requires no changes to existing code. The buffer transfer eliminates the FFI overhead of the old per-cell napi object creation, but the decoder still creates JS objects for every cell.

### `getRowsBuffer(sheet)` (TypeScript only)

Returns the raw binary `Buffer` produced by Rust. This is the lowest-level API and is useful when you want to pass the data to a custom decoder, send it over the network, or use it with the `SheetData` class for deferred access.

```typescript
const buf: Buffer = wb.getRowsBuffer('Sheet1');
```

The buffer follows the SKRD binary format described in the [Architecture](../architecture.md#buffer-based-ffi-transfer) documentation.

### `SheetData` class (TypeScript only)

The `SheetData` class wraps a raw buffer and provides O(1) random-access methods for reading individual cells or rows without decoding the entire sheet. Import it from `@sheetkit/node/sheet-data`.

```typescript
import { SheetData } from '@sheetkit/node/sheet-data';

const buf = wb.getRowsBuffer('Sheet1');
const sheet = new SheetData(buf);
```

`new SheetData(null)` is an empty sheet. A zero-length or otherwise malformed buffer throws, as the Rust decoder does. v2 buffers of header version 2 and version 3 (with string references) are both read.

**Properties:**

| Property | Type | Description |
|----------|------|-------------|
| `rowCount` | `number` | Number of rows in the buffer |
| `colCount` | `number` | Number of columns (bounding rectangle width) |

**Methods:**

#### `getCell(row, col)`

Returns the decoded value for a single cell, or `null` if empty. Row and column are 1-based. The return type depends on the cell type: `number` for numeric cells, `DateValue` (`{ type: 'date', serial, iso }`) for date cells, `string` for string/error/formula cells, and `boolean` for boolean cells. `iso` matches native formatting (`YYYY-MM-DD` or `YYYY-MM-DDTHH:MM:SS`, with a leading `+` for years `10000` through `262142`, and `null` for non-finite values, serials below `1`, serials at `95051806` and above, or times rounding to `24:00:00`). See [DateValue (TypeScript)](./cell.md#datevalue-typescript).

```typescript
const value = sheet.getCell(1, 1);   // row 1, column 1 (A1)
const price = sheet.getCell(5, 3);   // row 5, column 3 (C5)
```

#### `getCellType(row, col)`

Returns the type name of a cell as a string: `'empty'`, `'number'`, `'string'`, `'boolean'`, `'date'`, `'error'`, `'formula'`, or `'string'` (for rich text).

```typescript
const type = sheet.getCellType(1, 1);  // 'string'
if (type === 'number') {
  const val = sheet.getCell(1, 1);
}
```

#### `getRow(rowNum)`

Returns an array of decoded values for a single row. The value of column `c` is at index `c - minCol`, and empty cells are `null`, so values stay under their headers. Dense buffers return every buffered column; sparse buffers (the default) end the array at the row's last occupied column. The row number is 1-based.

```typescript
const row = sheet.getRow(1);  // [value, value, null, value, ...]
```

#### `toArray()`

Decodes all rows and returns a 2D array. Each element has the shape that `getRow` returns, or `[]` for an empty row. Sparse buffers contain only occupied rows, so use `rows()` when you need row numbers.

For a sparse buffer, `toArray()` and `rows()` throw a `ResourceLimitError` (`dimension: 'cell_count'`) when the positional rows would hold more than 10,000,000 entries and more than four entries per occupied cell. A few distant cells cannot make them build a large grid. Use `occupiedRows()` for such sheets, or request a dense buffer with explicit limits.

Pass `{ maxPositionalCells }` as the second constructor argument (`SheetDataOptions`) to set another limit: a positive safe integer, or `Infinity` for none. Any other value throws a `TypeError`. `toJSON`, `toCSV`, and `toHTML` on a trusted workbook decode with `Infinity`. When the default limit is exceeded, the message ends with the [trust hint](../guide/trust-levels.md#the-error-hint).

```typescript
const sheet = new SheetData(wb.getRowsBuffer('Sheet1'), { maxPositionalCells: Infinity });
```

```typescript
const data = sheet.toArray();
for (const row of data) {
  console.log(row);
}
```

#### `rows()` (generator)

Yields `{ row: number, values: Array }` objects for each row in the buffer, with `values` shaped as `getRow` returns them. Useful for streaming-style iteration.

```typescript
for (const { row, values } of sheet.rows()) {
  console.log(`Row ${row}:`, values);
}
```

#### `columnName(colIndex)`

Converts a 0-based column index (relative to the buffer's bounding rectangle) to an Excel column name.

```typescript
sheet.columnName(0);   // 'A' (if data starts at column A)
sheet.columnName(25);  // 'Z'
```

### When to use each API

| API | Memory | Latency | Best for |
| ----- | -------- | --------- | ---------- |
| `getRows()` | Moderate (all cells decoded to objects) | All upfront | Backward compatibility, iterating all cells |
| `getRowsBuffer()` + `SheetData` | Low (buffer + on-demand decode) | Per-access | Large sheets, random access, reading a subset of cells |
| `getRowsBuffer()` (raw) | Minimal (buffer only) | None | Custom decoders, network transfer, caching |

### `set_sheet_data_buffer(sheet, buf, start_cell)` / `setSheetDataBuffer(sheet, buf, startCell?)`

Write the cells of a raw row buffer (the `getRowsBuffer` or `getRowsBufferV2` format) into `sheet`, with the buffer's first cell placed at `start_cell` (Node.js default `"A1"`). The buffer is decoded under the workbook's traversal and formula limits, so a trusted workbook accepts buffers beyond the untrusted defaults. On error the sheet is unchanged.

**Rust:**

```rust
wb.set_sheet_data_buffer("Sheet2", &buf, "A1")?;
```

**TypeScript:**

```typescript
wb.setSheetDataBuffer("Sheet2", wb.getRowsBuffer("Sheet1"), "A1");
```

---

## Sheet View Options

Sheet view options control how a worksheet is displayed in the Excel UI, including gridlines, formula display, zoom level, view mode, and the scroll position.

### `set_sheet_view_options(sheet, options)` / `setSheetViewOptions(sheet, options)`

Set display options for a sheet. Only non-`None`/non-`undefined` fields are applied; other settings are preserved.

**Rust:**

```rust
use sheetkit::sheet::{SheetViewOptions, ViewMode};

wb.set_sheet_view_options("Sheet1", &SheetViewOptions {
    show_gridlines: Some(false),
    show_formulas: Some(true),
    zoom_scale: Some(150),
    view_mode: Some(ViewMode::PageBreak),
    top_left_cell: Some("C10".to_string()),
    ..Default::default()
})?;
```

**TypeScript:**

```typescript
wb.setSheetViewOptions("Sheet1", {
    showGridlines: false,
    showFormulas: true,
    zoomScale: 150,
    viewMode: "pageBreak",
    topLeftCell: "C10",
});
```

### `get_sheet_view_options(sheet)` / `getSheetViewOptions(sheet)`

Get the current sheet view display options.

**Rust:**

```rust
let opts = wb.get_sheet_view_options("Sheet1")?;
println!("Zoom: {:?}", opts.zoom_scale);
```

**TypeScript:**

```typescript
const opts = wb.getSheetViewOptions("Sheet1");
console.log("Zoom:", opts.zoomScale);
```

### SheetViewOptions

| Field | Rust Type | TS Type | Description |
| --- | --- | --- | --- |
| `show_gridlines` / `showGridlines` | `Option<bool>` | `boolean?` | Show gridlines (default: true) |
| `show_formulas` / `showFormulas` | `Option<bool>` | `boolean?` | Show formulas instead of results (default: false) |
| `show_row_col_headers` / `showRowColHeaders` | `Option<bool>` | `boolean?` | Show row/column headers (default: true) |
| `zoom_scale` / `zoomScale` | `Option<u32>` | `number?` | Zoom percentage, 10-400 (default: 100) |
| `view_mode` / `viewMode` | `Option<ViewMode>` | `string?` | View mode |
| `top_left_cell` / `topLeftCell` | `Option<String>` | `string?` | Top-left visible cell (e.g. "A1") |

### ViewMode

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ViewMode::Normal` | `"normal"` | Normal editing view (default) |
| `ViewMode::PageBreak` | `"pageBreak"` | Page break preview |
| `ViewMode::PageLayout` | `"pageLayout"` | Page layout view |

> Note: Zoom values outside the 10-400 range return an error. Setting view options does not affect existing freeze pane settings.

---

## Sheet Visibility

Sheet visibility controls whether a sheet tab appears in the Excel UI. There are three visibility states: visible (default), hidden (user can unhide via the UI), and very hidden (can only be unhidden programmatically).

### `set_sheet_visibility(sheet, visibility)` / `setSheetVisibility(sheet, visibility)`

Set the visibility state of a sheet. At least one sheet must remain visible at all times. Returns an error if hiding this sheet would leave no visible sheets.

**Rust:**

```rust
use sheetkit::sheet::SheetVisibility;

wb.new_sheet("Hidden")?;
wb.set_sheet_visibility("Hidden", SheetVisibility::Hidden)?;

wb.new_sheet("Secret")?;
wb.set_sheet_visibility("Secret", SheetVisibility::VeryHidden)?;
```

**TypeScript:**

```typescript
wb.newSheet("Hidden");
wb.setSheetVisibility("Hidden", "hidden");

wb.newSheet("Secret");
wb.setSheetVisibility("Secret", "veryHidden");
```

### `get_sheet_visibility(sheet)` / `getSheetVisibility(sheet)`

Get the current visibility state of a sheet.

**Rust:**

```rust
let vis = wb.get_sheet_visibility("Hidden")?;
assert_eq!(vis, SheetVisibility::Hidden);
```

**TypeScript:**

```typescript
const vis = wb.getSheetVisibility("Hidden"); // "hidden"
```

### SheetVisibility

| Rust | TypeScript | Description |
| --- | --- | --- |
| `SheetVisibility::Visible` | `"visible"` | Sheet tab is visible (default) |
| `SheetVisibility::Hidden` | `"hidden"` | Hidden, user can unhide via UI |
| `SheetVisibility::VeryHidden` | `"veryHidden"` | Hidden, can only be unhidden via code |

> Note: The last visible sheet cannot be hidden. If you attempt to hide the only remaining visible sheet, an error is returned.

---

## VBA Project Extraction

Read-only access to VBA macros stored in `.xlsm` files.

### `get_vba_project()` / `getVbaProject()`

Returns the raw binary content of `xl/vbaProject.bin`, or `None`/`null` for workbooks without a VBA project.

**Rust:**

```rust
let raw: Option<&[u8]> = wb.get_vba_project();
```

**TypeScript:**

```typescript
const raw: Buffer | null = wb.getVbaProject();
```

### `get_vba_modules()` / `getVbaModules()`

Parses the VBA project binary, decompresses module source code, and returns an array of modules. Returns `None`/`null` if no VBA project is present. Raises an error if the VBA project is corrupt.

Source in codepages 1252 and 65001 (UTF-8) is decoded fully. CP932, CP949, and CP936 source is decoded lossily: ASCII, and half-width katakana for CP932, is kept, while other double-byte characters become U+FFFD and the project's `warnings` list reports the count for each affected module. Module names prefer the Unicode stream-name record when present.

**Rust:**

```rust
use sheetkit::vba::{VbaModule, VbaModuleType};

if let Some(modules) = wb.get_vba_modules()? {
    for m in &modules {
        println!("{}: {:?}", m.name, m.module_type);
        println!("{}", m.source_code);
    }
}
```

**TypeScript:**

```typescript
const modules = wb.getVbaModules();
if (modules) {
  for (const m of modules) {
    console.log(`${m.name}: ${m.moduleType}`);
    console.log(m.sourceCode);
  }
}
```

### VbaModule / JsVbaModule

| Field | Rust type | TypeScript type | Description |
| ------- | ----------- | ---------------- | ------------- |
| `name` | `String` | `string` | Module name |
| `source_code` / `sourceCode` | `String` | `string` | Decompressed VBA source |
| `module_type` / `moduleType` | `VbaModuleType` | `string` | One of: `standard`, `class`, `form`, `document`, `thisWorkbook` |

---

## Threaded Comments

Threaded comments (Excel 2019+) support conversation-style threads with replies, author tracking via a shared person list, and a resolved/done state. They are stored separately from legacy comments as `xl/threadedComments/threadedComment{N}.xml` parts.

### `add_threaded_comment` / `addThreadedComment`

Add a threaded comment to a cell. If the author does not exist in the person list, they are added automatically. Returns the generated comment ID.

**Rust:**

```rust
use sheetkit::ThreadedCommentInput;

let comment_id = wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Alice".into(),
        text: "Please review this value.".into(),
        parent_id: None,
    },
)?;

// Reply to an existing comment
wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Bob".into(),
        text: "Looks correct to me.".into(),
        parent_id: Some(comment_id.clone()),
    },
)?;
```

**TypeScript:**

```typescript
const commentId = wb.addThreadedComment("Sheet1", "A1", {
    author: "Alice",
    text: "Please review this value.",
});

// Reply to an existing comment
wb.addThreadedComment("Sheet1", "A1", {
    author: "Bob",
    text: "Looks correct to me.",
    parentId: commentId,
});
```

### `get_threaded_comments` / `getThreadedComments`

Get all threaded comments for a sheet.

Each returned comment copies the person display name it references. On untrusted workbooks, after the first use of a person entry in this call, each additional copy of that entry's display name counts against a 256 MiB per-call budget; a file whose comments would exceed it fails with `resource_limit_exceeded` (operation `data_traverse`, category `output`, dimension `output_bytes`) before anything is copied.

**Rust:**

```rust
let comments = wb.get_threaded_comments("Sheet1")?;
for c in &comments {
    println!("{}: {} (by {})", c.cell_ref, c.text, c.author);
}
```

**TypeScript:**

```typescript
const comments = wb.getThreadedComments("Sheet1");
```

### `get_threaded_comments_by_cell` / `getThreadedCommentsByCell`

Get threaded comments for a specific cell.

The same output budget applies to the comments of that cell.

**Rust:**

```rust
let comments = wb.get_threaded_comments_by_cell("Sheet1", "A1")?;
```

**TypeScript:**

```typescript
const comments = wb.getThreadedCommentsByCell("Sheet1", "A1");
```

### `delete_threaded_comment` / `deleteThreadedComment`

Delete a threaded comment by its ID. Returns an error if the comment is not found.

**Rust:**

```rust
wb.delete_threaded_comment("Sheet1", &comment_id)?;
```

**TypeScript:**

```typescript
wb.deleteThreadedComment("Sheet1", commentId);
```

### `resolve_threaded_comment` / `resolveThreadedComment`

Set the resolved (done) state of a threaded comment.

**Rust:**

```rust
wb.resolve_threaded_comment("Sheet1", &comment_id, true)?;
```

**TypeScript:**

```typescript
wb.resolveThreadedComment("Sheet1", commentId, true);
```

### `add_person` / `addPerson`

Add a person to the shared person list. If a person with the same display name already exists, returns their existing ID.

**Rust:**

```rust
use sheetkit::PersonInput;

let person_id = wb.add_person(&PersonInput {
    display_name: "Alice".into(),
    user_id: Some("alice@example.com".into()),
    provider_id: Some("ADAL".into()),
});
```

**TypeScript:**

```typescript
const personId = wb.addPerson({
    displayName: "Alice",
    userId: "alice@example.com",
    providerId: "ADAL",
});
```

### `get_persons` / `getPersons`

Get all persons in the person list.

**Rust:**

```rust
let persons = wb.get_persons();
```

**TypeScript:**

```typescript
const persons = wb.getPersons();
```

### ThreadedCommentInput / JsThreadedCommentInput

| Field | Rust type | TypeScript type | Description |
| ------- | ----------- | ---------------- | ------------- |
| `author` | `String` | `string` | Author display name (auto-added to person list) |
| `text` | `String` | `string` | Comment text |
| `parent_id` / `parentId` | `Option<String>` | `string?` | Parent comment ID for replies |

### ThreadedCommentData / JsThreadedCommentData

| Field | Rust type | TypeScript type | Description |
| ------- | ----------- | ---------------- | ------------- |
| `id` | `String` | `string` | Unique comment ID |
| `cell_ref` / `cellRef` | `String` | `string` | Cell reference (e.g., "A1") |
| `text` | `String` | `string` | Comment text |
| `author` | `String` | `string` | Author display name |
| `person_id` / `personId` | `String` | `string` | Person ID from person list |
| `date_time` / `dateTime` | `String` | `string` | ISO 8601 timestamp |
| `parent_id` / `parentId` | `Option<String>` | `string?` | Parent comment ID (for replies) |
| `done` | `bool` | `boolean` | Resolved/done state |

### PersonInput / JsPersonInput

| Field | Rust type | TypeScript type | Description |
| ------- | ----------- | ---------------- | ------------- |
| `display_name` / `displayName` | `String` | `string` | Person display name |
| `user_id` / `userId` | `Option<String>` | `string?` | User identifier (e.g., email) |
| `provider_id` / `providerId` | `Option<String>` | `string?` | Identity provider ID |

### PersonData / JsPersonData

| Field | Rust type | TypeScript type | Description |
| ------- | ----------- | ---------------- | ------------- |
| `id` | `String` | `string` | Unique person ID |
| `display_name` / `displayName` | `String` | `string` | Person display name |
| `user_id` / `userId` | `Option<String>` | `string?` | User identifier |
| `provider_id` / `providerId` | `Option<String>` | `string?` | Identity provider ID |

---

## Error Types

All operations that can fail return `Result<T, Error>` in Rust. In TypeScript, errors are thrown as JavaScript `Error` objects with the message from the Rust error.

### Error Enum Reference

#### Cell and Reference Errors

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `InvalidCellReference(String)` | `invalid cell reference: {0}` | Not a valid A1-style reference |
| `InvalidRowNumber(u32)` | `invalid row number: {0}` | Row outside 1..=1,048,576 |
| `InvalidColumnNumber(u32)` | `invalid column number: {0}` | Column outside 1..=16,384 |
| `InvalidReference { reference }` | `invalid reference: {reference}` | Invalid cell range (sqref) |
| `InvalidMergeCellReference(String)` | `invalid merge cell reference: {0}` | Malformed merge range |
| `CellValueTooLong { length, max }` | `cell value too long: {length} characters (max {max})` | Value exceeds 32,767 character limit |

#### Sheet Errors

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `SheetNotFound { name }` | `sheet '{name}' does not exist` | Named sheet not in workbook |
| `SheetAlreadyExists { name }` | `sheet '{name}' already exists` | Duplicate sheet name |
| `InvalidSheetName(String)` | `invalid sheet name: {0}` | Name violates Excel rules |

#### Style Errors

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `StyleNotFound { id }` | `style not found: {id}` | Style ID not in stylesheet |
| `CellStylesExceeded { max }` | `cell styles exceeded maximum ({max})` | Too many styles registered, or on an untrusted workbook a style table that `add_style` or `set_conditional_format` scans holds more than 130,860 entries |
| `ColumnWidthExceeded { width, max }` | `column width {width} exceeds maximum {max}` | The width is outside `0.0..=255.0`, including `NaN`, negative values, and infinities. |
| `RowHeightExceeded { height, max }` | `row height {height} exceeds maximum {max}` | Height > 409 |
| `OutlineLevelExceeded { level, max }` | `outline level {level} exceeds maximum {max}` | Outline level > 7 |

#### Merge Cell Errors

| Variant | Message | Description |
|---------|---------|-------------|
| `MergeCellOverlap { new, existing }` | `merge cell range '{new}' overlaps with existing range '{existing}'` | Overlapping merge ranges |
| `MergeCellNotFound(String)` | `merge cell range '{0}' not found` | Merge range does not exist |

#### Formula Errors

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `CircularReference { cell }` | `circular reference detected at {cell}` | Dependency cycle in formulas |
| `UnknownFunction { name }` | `unknown function: {name}` | Unrecognized function name |
| `WrongArgCount { name, expected, got }` | `function {name} expects {expected} arguments, got {got}` | Incorrect argument count |
| `FormulaError(String)` | `formula evaluation error: {0}` | General evaluation failure |

#### Named Range Errors

| Variant | Message | Description |
|---------|---------|-------------|
| `InvalidDefinedName(String)` | `invalid defined name: {0}` | Name contains forbidden characters |
| `DefinedNameNotFound { name }` | `defined name '{name}' not found` | Named range does not exist |

#### Feature-Specific Errors

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `PivotTableNotFound { name }` | `pivot table '{name}' not found` | Pivot table does not exist |
| `PivotTableAlreadyExists { name }` | `pivot table '{name}' already exists` | Duplicate pivot table name |
| `TableNotFound { name }` | `table '{name}' not found` | Table does not exist |
| `TableAlreadyExists { name }` | `table '{name}' already exists` | Duplicate table name |
| `TableColumnNotFound { table, column }` | `column '{column}' not found in table '{table}'` | Column not in table |
| `InvalidSourceRange(String)` | `invalid source range: {0}` | Pivot table source range invalid |
| `SlicerNotFound { name }` | `slicer '{name}' not found` | Slicer does not exist |
| `SlicerAlreadyExists { name }` | `slicer '{name}' already exists` | Duplicate slicer name |
| `ThreadedCommentNotFound { id }` | `threaded comment '{id}' not found` | Comment ID does not exist |
| `ChartNotFound { sheet, cell }` | `no chart found at cell '{cell}' on sheet '{sheet}'` | No chart at position |
| `PictureNotFound { sheet, cell }` | `no picture found at cell '{cell}' on sheet '{sheet}'` | No picture at position |
| `UnsupportedImageFormat { format }` | `unsupported image format: {format}` | Image format not supported |

#### Stream Writer Errors

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `StreamRowAlreadyWritten { row }` | `row {row} has already been written` | Rows must be in ascending order |
| `StreamAlreadyFinished` | `stream writer already finished` | Writer was already finalized |
| `StreamColumnsAfterRows` | `cannot set column width after rows have been written` | Column settings must precede rows |

#### File I/O and ZIP Errors

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `Io(std::io::Error)` | `I/O error: {0}` | Underlying OS I/O error |
| `Zip(String)` | `ZIP error: {0}` | ZIP archive read/write error |
| `XmlParse(String)` | `XML parse error: {0}` | Malformed XML |
| `XmlDeserialize(String)` | `XML deserialization error: {0}` | XML does not match expected schema |
| `UnsupportedFileExtension(String)` | `unsupported file extension: {0}` | Not .xlsx/.xlsm/.xltx/.xltm/.xlam |
| `ZipSizeExceeded { size, limit }` | `ZIP decompressed size {size} bytes exceeds limit of {limit} bytes` | Decompressed size safety limit |
| `ZipEntryCountExceeded { count, limit }` | `ZIP entry count {count} exceeds limit of {limit}` | Entry count safety limit |

#### Encryption Errors

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `FileEncrypted` | `file is encrypted, password required` | File needs password |
| `IncorrectPassword` | `incorrect password` | Wrong decryption password |
| `UnsupportedEncryption(String)` | `unsupported encryption method: {0}` | Unknown encryption algorithm |

#### Other

| Variant | Message | Description |
| --------- | --------- | ------------- |
| `InvalidArgument(String)` | `invalid argument: {0}` | General invalid parameter |
| `ResourceLimitExceeded(ResourceLimitError)` | `resource limit exceeded: operation=... category=... dimension=... limit=... observed=... stage=...` | A size, count, or work limit was exceeded. `stage=...` is omitted when the error has no stage. The message ends with the [trust hint](../guide/trust-levels.md#the-error-hint) when the limit is an untrusted default; `ResourceLimitError::suggests_trust()` then returns `true`. |
| `Internal(String)` | `internal error: {0}` | Unclassified internal error |

### TypeScript Error Handling

In TypeScript, all errors are thrown as standard `Error` objects. Match errors by their message string:

```typescript
try {
    wb.getCellValue("NonExistent", "A1");
} catch (e) {
    if (e instanceof Error && e.message.includes("does not exist")) {
        console.log("Sheet not found");
    }
}
```
