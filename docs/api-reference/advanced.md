Advanced features
=================

This page documents workbook metadata, pivot tables, sparklines, theme colors,
rich text, threaded comments, VBA project extraction, and Rust utility helpers.

Several topics previously documented on this page now have dedicated reference
pages:

 -  **[Formulas](./formula.md)**: Formula evaluation, whole-column/row
    references, blank cells, `FormulaLimits`, `CellDataProvider`, and all 164
    supported functions.
 -  **[Streaming and bulk transfer](./streaming-and-transfer.md)**:
    `StreamWriter`, `SheetStreamReader`, bulk row buffer transfers, and
    `SheetData`.
 -  **[Security and protection](./security-and-protection.md)**: Password-based
    file encryption and workbook or sheet protection.
 -  **[Layout and views](./layout-and-views.md)**: Freeze and split panes, page
    layout, sheet view options, and sheet visibility.
 -  **[Errors and limits](./errors.md)**: All 50 `Error` variants,
    `ResourceLimitError`, and TypeScript error handling.
 -  **[Styles](./style.md)**: Cell styling primitives and gradient fills
    (`GradientFillStyle`, `GradientStop`, `GradientType`).


Defined names
-------------

Defined names (named ranges) bind a symbolic name to a cell reference or
formula. Names can be workbook-scoped (visible from all sheets) or sheet-scoped
(visible only within one sheet).

### `set_defined_name(name, value, scope, comment)` / `setDefinedName(config)`

Add or update a defined name. When a name with the same name and scope already
exists, its value and comment are updated in place.

Defined names must obey these rules (violations return `InvalidDefinedName`):

 -  `name` must be 1 to 255 Unicode scalar characters and cannot start or end
    with whitespace.
 -  `name` must start with a letter, `_`, or `\`, and remaining characters must
    be letters, digits, `_`, `.`, or `\` (characters `/`, `?`, `*`, `[`, and
    `]` are rejected).
 -  `name` cannot be `R` or `C` (case-insensitive), an A1 cell reference, or an
    R1C1 reference (including short forms such as `RC`, `R1C`, and `RC2`).
 -  `name` cannot match any table name or display name in the workbook,
    ignoring case and scope.
 -  `value` cannot be empty or whitespace only. Opening an existing file whose
    `<definedName>` element has no text still succeeds and reads `value` as
    `""`.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();

// Workbook-scoped name
wb.set_defined_name("SalesTotal", "Sheet1!$B$10", None, None)?;

// Sheet-scoped name with comment
wb.set_defined_name(
    "LocalRange",
    "Sheet1!$A$1:$D$10",
    Some("Sheet1"),
    Some("Local data range"),
)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Workbook-scoped name
wb.setDefinedName({ name: "SalesTotal", value: "Sheet1!$B$10" });

// Sheet-scoped name with comment
wb.setDefinedName({
    name: "LocalRange",
    value: "Sheet1!$A$1:$D$10",
    scope: "Sheet1",
    comment: "Local data range",
});
~~~~

### `get_defined_name(name, scope)` / `getDefinedName(name, scope?)`

Retrieve a defined name by name and optional sheet scope. Returns `None` in
Rust or `null` in TypeScript if no match exists.

**Rust:**

~~~~ rust
// Workbook-scoped name
if let Some(info) = wb.get_defined_name("SalesTotal", None)? {
    println!("Refers to: {}", info.value);
}

// Sheet-scoped name
if let Some(info) = wb.get_defined_name("LocalRange", Some("Sheet1"))? {
    println!("Sheet-scoped: {}", info.value);
}
~~~~

**TypeScript:**

~~~~ typescript
// Workbook-scoped name
const info = wb.getDefinedName("SalesTotal");
if (info) {
    console.log(`Refers to: ${info.value}`);
}

// Sheet-scoped name
const local = wb.getDefinedName("LocalRange", "Sheet1");
~~~~

### `get_all_defined_names()` / `getDefinedNames()`

List every defined name in the workbook.

**Rust:**

~~~~ rust
let names = wb.get_all_defined_names();
for dn in &names {
    println!("{}: {} (scope: {:?})", dn.name, dn.value, dn.scope);
}
~~~~

**TypeScript:**

~~~~ typescript
const names = wb.getDefinedNames();
for (const dn of names) {
    console.log(`${dn.name}: ${dn.value} (scope: ${dn.scope ?? "workbook"})`);
}
~~~~

### `delete_defined_name(name, scope)` / `deleteDefinedName(name, scope?)`

Delete a defined name by name and optional sheet scope. Returns an error if the
name does not exist.

**Rust:**

~~~~ rust
wb.delete_defined_name("SalesTotal", None)?;
wb.delete_defined_name("LocalRange", Some("Sheet1"))?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteDefinedName("SalesTotal");
wb.deleteDefinedName("LocalRange", "Sheet1");
~~~~

### `DefinedNameInfo` / `JsDefinedNameInfo`

Each returned entry contains the following fields:

| Field (Rust / TS) | Rust Type          | TS Type   | Description                                                                                                      |
| ----------------- | ------------------ | --------- | ---------------------------------------------------------------------------------------------------------------- |
| `name`            | `String`           | `string`  | Defined name                                                                                                     |
| `value`           | `String`           | `string`  | Cell reference or formula                                                                                        |
| `scope`           | `DefinedNameScope` | `string?` | Sheet name if sheet-scoped; `DefinedNameScope::Workbook` in Rust or `undefined` in TypeScript if workbook-scoped |
| `comment`         | `Option<String>`   | `string?` | Optional comment                                                                                                 |


Document properties
-------------------

Document properties store core, application, and custom metadata in the
workbook package.

### Core properties

Core properties hold standard document metadata such as title, creator, and
timestamps (`docProps/core.xml`).

#### `set_doc_props(props)` / `setDocProps(props)`

Set core document properties. The call replaces all fields of `DocProperties`:
a field that you leave out is removed. Properties that have no field, such as
`lastPrinted`, `language`, and `version`, are kept.

**Rust:**

~~~~ rust
use sheetkit::doc_props::DocProperties;
use sheetkit::Workbook;

let mut wb = Workbook::new();
wb.set_doc_props(DocProperties {
    title: Some("Annual Report".to_string()),
    creator: Some("Finance Team".to_string()),
    subject: Some("Financial Summary".to_string()),
    ..Default::default()
});
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setDocProps({
    title: "Annual Report",
    creator: "Finance Team",
    subject: "Financial Summary",
});
~~~~

#### `get_doc_props()` / `getDocProps()`

Read core document properties from the workbook.

**Rust:**

~~~~ rust
let props = wb.get_doc_props();
println!("Title: {:?}", props.title);
~~~~

**TypeScript:**

~~~~ typescript
const props = wb.getDocProps();
console.log(props.title);
~~~~

#### `DocProperties` / `JsDocProperties`

Core properties accept and return these fields:

| Field (Rust / TS)                     | Rust Type        | TS Type   | Description                             |
| ------------------------------------- | ---------------- | --------- | --------------------------------------- |
| `title`                               | `Option<String>` | `string?` | Document title                          |
| `subject`                             | `Option<String>` | `string?` | Document subject                        |
| `creator`                             | `Option<String>` | `string?` | Author name                             |
| `keywords`                            | `Option<String>` | `string?` | Search keywords                         |
| `description`                         | `Option<String>` | `string?` | Summary or notes                        |
| `last_modified_by` / `lastModifiedBy` | `Option<String>` | `string?` | Last editor name                        |
| `revision`                            | `Option<String>` | `string?` | Revision number                         |
| `created`                             | `Option<String>` | `string?` | Creation timestamp (ISO 8601)           |
| `modified`                            | `Option<String>` | `string?` | Last modified timestamp (ISO 8601)      |
| `category`                            | `Option<String>` | `string?` | Document category                       |
| `content_status` / `contentStatus`    | `Option<String>` | `string?` | Content status (for example, `"Final"`) |

### Application properties

Application properties store generator and organization metadata
(`docProps/app.xml`).

#### `set_app_props(props)` / `setAppProps(props)`

Set application properties. The call replaces all fields of `AppProperties`: a
field that you leave out is removed. Properties that have no field, such as
`HyperlinkBase`, `ScaleCrop`, and the list of sheet titles, are kept.

**Rust:**

~~~~ rust
use sheetkit::doc_props::AppProperties;

wb.set_app_props(AppProperties {
    application: Some("SheetKit".to_string()),
    company: Some("Acme Corp".to_string()),
    ..Default::default()
});
~~~~

**TypeScript:**

~~~~ typescript
wb.setAppProps({
    application: "SheetKit",
    company: "Acme Corp",
});
~~~~

#### `get_app_props()` / `getAppProps()`

Read application properties from the workbook.

**Rust:**

~~~~ rust
let app_props = wb.get_app_props();
println!("Company: {:?}", app_props.company);
~~~~

**TypeScript:**

~~~~ typescript
const appProps = wb.getAppProps();
console.log(appProps.company);
~~~~

#### `AppProperties` / `JsAppProperties`

Application properties accept and return these fields:

| Field (Rust / TS)              | Rust Type        | TS Type   | Description                |
| ------------------------------ | ---------------- | --------- | -------------------------- |
| `application`                  | `Option<String>` | `string?` | Application name           |
| `doc_security` / `docSecurity` | `Option<u32>`    | `number?` | Document security flag     |
| `company`                      | `Option<String>` | `string?` | Company name               |
| `app_version` / `appVersion`   | `Option<String>` | `string?` | Application version string |
| `manager`                      | `Option<String>` | `string?` | Manager name               |
| `template`                     | `Option<String>` | `string?` | Template name              |

### Custom properties

Custom properties store arbitrary key-value metadata (`docProps/custom.xml`).

#### `set_custom_property(name, value)` / `setCustomProperty(name, value)`

Add or overwrite a custom property. In Rust, `CustomPropertyValue` supports
`String(String)`, `Int(i32)`, `Float(f64)`, `Bool(bool)`, and
`DateTime(String)`. In TypeScript, finite whole numbers within the 32-bit
signed integer (`i32`) range are stored as `Int`, and all other numbers are
stored as `Float`.

Setting a property keeps every other property of the file, including types that
`CustomPropertyValue` cannot represent. A property that was linked to a defined
name loses the link, because its value would otherwise follow the workbook
content.

A number must be finite. `setCustomProperty` throws for `NaN` and infinities. In
Rust, `try_set_custom_property` returns `InvalidArgument`, while
`set_custom_property` ignores the error; both leave the old value in place.

**Rust:**

~~~~ rust
use sheetkit::doc_props::CustomPropertyValue;

wb.try_set_custom_property(
    "Department",
    CustomPropertyValue::String("Engineering".to_string()),
)?;
wb.try_set_custom_property("Version", CustomPropertyValue::Int(3))?;
wb.try_set_custom_property("Approved", CustomPropertyValue::Bool(true))?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setCustomProperty("Department", "Engineering");
wb.setCustomProperty("Version", 3);
wb.setCustomProperty("Approved", true);
~~~~

#### `get_custom_property(name)` / `getCustomProperty(name)`

Retrieve a custom property by name. Returns `None` in Rust or `null` in
TypeScript when the property is absent or has a type that `CustomPropertyValue`
cannot represent.

**Rust:**

~~~~ rust
if let Some(value) = wb.get_custom_property("Department") {
    println!("Department: {:?}", value);
}
~~~~

**TypeScript:**

~~~~ typescript
const value = wb.getCustomProperty("Department");
// value: string | number | boolean | null
~~~~

#### `delete_custom_property(name)` / `deleteCustomProperty(name)`

Delete a custom property by name. Returns `true` if a property was removed.

**Rust:**

~~~~ rust
let existed: bool = wb.delete_custom_property("Department");
~~~~

**TypeScript:**

~~~~ typescript
const existed: boolean = wb.deleteCustomProperty("Department");
~~~~


Pivot tables
------------

Pivot tables summarize tabular cell ranges into a structured report on a target
sheet.

### `add_pivot_table(config)` / `addPivotTable(config, options?)`

Add a pivot table to the workbook. In Rust, use
`add_pivot_table_with_limits(config, limits)` to apply explicit
`TraversalLimits`; in TypeScript, pass an optional `TraversalOptions` object as
the second argument.

**Rust:**

~~~~ rust
use sheetkit::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};

let config = PivotTableConfig {
    name: "SalesPivot".to_string(),
    source_sheet: "Data".to_string(),
    source_range: "A1:D100".to_string(),
    target_sheet: "PivotSheet".to_string(),
    target_cell: "A1".to_string(),
    rows: vec![PivotField {
        name: "Region".to_string(),
    }],
    columns: vec![PivotField {
        name: "Quarter".to_string(),
    }],
    data: vec![PivotDataField {
        name: "Revenue".to_string(),
        function: AggregateFunction::Sum,
        display_name: Some("Total Revenue".to_string()),
    }],
};
wb.add_pivot_table(&config)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.addPivotTable({
    name: "SalesPivot",
    sourceSheet: "Data",
    sourceRange: "A1:D100",
    targetSheet: "PivotSheet",
    targetCell: "A1",
    rows: [{ name: "Region" }],
    columns: [{ name: "Quarter" }],
    data: [
        {
            name: "Revenue",
            function: "sum",
            displayName: "Total Revenue",
        },
    ],
});
~~~~

### `get_pivot_tables()` / `getPivotTables()`

List all pivot tables in the workbook.

**Rust:**

~~~~ rust
let tables = wb.get_pivot_tables();
for t in &tables {
    println!("{}: {}!{} -> {}!{}", t.name, t.source_sheet, t.source_range, t.target_sheet, t.location);
}
~~~~

**TypeScript:**

~~~~ typescript
const tables = wb.getPivotTables();
for (const t of tables) {
    console.log(`${t.name}: ${t.sourceSheet}!${t.sourceRange} -> ${t.targetSheet}!${t.location}`);
}
~~~~

### `delete_pivot_table(name)` / `deletePivotTable(name)`

Delete a pivot table by name. Charts of the pivot table stay as ordinary charts,
its conditional formats become ordinary rules, and slicers or timelines that
also filter another pivot table lose only their link to this one.

Returns an error if the pivot table does not exist. Returns `InvalidArgument`
and changes nothing while a slicer or timeline filters only this pivot table;
the message names it. Delete the slicer first with `delete_slicer` /
`deleteSlicer`. SheetKit cannot delete a timeline; remove it in Excel.

**Rust:**

~~~~ rust
wb.delete_pivot_table("SalesPivot")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deletePivotTable("SalesPivot");
~~~~

### `PivotTableConfig` / `JsPivotTableConfig`

`PivotTableConfig` defines the source data and layout of a pivot table. Each
entry in `rows` and `columns` is a `PivotField` (`JsPivotField`) with a single
`name` field (`String` / `string`).

| Field (Rust / TS)              | Rust Type             | TS Type              | Description                                  |
| ------------------------------ | --------------------- | -------------------- | -------------------------------------------- |
| `name`                         | `String`              | `string`             | Unique pivot table name                      |
| `source_sheet` / `sourceSheet` | `String`              | `string`             | Source data sheet name                       |
| `source_range` / `sourceRange` | `String`              | `string`             | Source cell range (for example, `"A1:D100"`) |
| `target_sheet` / `targetSheet` | `String`              | `string`             | Destination sheet name                       |
| `target_cell` / `targetCell`   | `String`              | `string`             | Top-left anchor cell of the pivot table      |
| `rows`                         | `Vec<PivotField>`     | `JsPivotField[]`     | Row-axis fields                              |
| `columns`                      | `Vec<PivotField>`     | `JsPivotField[]`     | Column-axis fields                           |
| `data`                         | `Vec<PivotDataField>` | `JsPivotDataField[]` | Value fields and their aggregations          |

### `PivotDataField` / `JsPivotDataField`

Each entry in `data` specifies a source column header and aggregation function:

| Field (Rust / TS)              | Rust Type           | TS Type   | Description                                    |
| ------------------------------ | ------------------- | --------- | ---------------------------------------------- |
| `name`                         | `String`            | `string`  | Column name from the source range header row   |
| `function`                     | `AggregateFunction` | `string`  | Aggregate function applied to values           |
| `display_name` / `displayName` | `Option<String>`    | `string?` | Optional custom label for the aggregated field |

### `PivotTableInfo` / `JsPivotTableInfo`

`get_pivot_tables` and `getPivotTables` return metadata for each pivot table:

| Field (Rust / TS)              | Rust Type | TS Type  | Description                          |
| ------------------------------ | --------- | -------- | ------------------------------------ |
| `name`                         | `String`  | `string` | Pivot table name                     |
| `source_sheet` / `sourceSheet` | `String`  | `string` | Source data sheet name               |
| `source_range` / `sourceRange` | `String`  | `string` | Source cell range                    |
| `target_sheet` / `targetSheet` | `String`  | `string` | Target sheet name                    |
| `location`                     | `String`  | `string` | Output cell range of the pivot table |

### `AggregateFunction`

SheetKit supports 11 aggregate functions. TypeScript matches function strings
case-insensitively and throws an error for unrecognized values.

| Rust Variant                   | TypeScript Value             | Description                   |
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


Sparklines
----------

Sparklines are mini-charts embedded in worksheet cells using `x14` worksheet
extensions. SheetKit supports three sparkline types and 36 built-in style
presets (`0`–`35`).

### `add_sparkline(sheet, config)` / `addSparkline(sheet, config)`

Add a sparkline to a worksheet.

**Rust:**

~~~~ rust
use sheetkit::{SparklineConfig, SparklineType, Workbook};

let mut wb = Workbook::new();

let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
config.sparkline_type = SparklineType::Column;
config.markers = true;
config.high_point = true;

wb.add_sparkline("Sheet1", &config)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.addSparkline("Sheet1", {
    dataRange: "Sheet1!A1:A10",
    location: "B1",
    sparklineType: "column",
    markers: true,
    highPoint: true,
});
~~~~

### `get_sparklines(sheet)` / `getSparklines(sheet)`

Retrieve all sparklines on a worksheet. `style` is set when the colors of a
sparkline group are exactly those of a preset. Other custom colors are not
reported. They stay in the file, also when you add or remove another sparkline.

**Rust:**

~~~~ rust
let sparklines = wb.get_sparklines("Sheet1")?;
for s in &sparklines {
    println!("{} -> {}", s.data_range, s.location);
}
~~~~

**TypeScript:**

~~~~ typescript
const sparklines = wb.getSparklines("Sheet1");
for (const s of sparklines) {
    console.log(`${s.dataRange} -> ${s.location}`);
}
~~~~

### `remove_sparkline(sheet, location)` / `removeSparkline(sheet, location)`

Remove a sparkline from a worksheet by its target cell reference.

**Rust:**

~~~~ rust
wb.remove_sparkline("Sheet1", "B1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeSparkline("Sheet1", "B1");
~~~~

### `SparklineConfig` / `JsSparklineConfig`

Configuration fields for creating and reading sparklines
(`SparklineConfig::new(data_range, location)` initializes optional booleans to
`false`, `sparkline_type` to `SparklineType::Line`, and optional numbers to
`None`):

| Field (Rust / TS)                    | Rust Type       | TS Type    | Description                                                                                                                              |
| ------------------------------------ | --------------- | ---------- | ---------------------------------------------------------------------------------------------------------------------------------------- |
| `data_range` / `dataRange`           | `String`        | `string`   | Source range, or whole rows or columns; a sheet name is written as in a formula (for example, `"Sheet1!A1:A10"` or `"'My Data'!A1:A10"`) |
| `location`                           | `String`        | `string`   | Target cell (for example, `"B1"`)                                                                                                        |
| `sparkline_type` / `sparklineType`   | `SparklineType` | `string?`  | Chart type (`Line` / `"line"` by default)                                                                                                |
| `markers`                            | `bool`          | `boolean?` | Show data markers (default `false`)                                                                                                      |
| `high_point` / `highPoint`           | `bool`          | `boolean?` | Highlight the highest point (default `false`)                                                                                            |
| `low_point` / `lowPoint`             | `bool`          | `boolean?` | Highlight the lowest point (default `false`)                                                                                             |
| `first_point` / `firstPoint`         | `bool`          | `boolean?` | Highlight the first point (default `false`)                                                                                              |
| `last_point` / `lastPoint`           | `bool`          | `boolean?` | Highlight the last point (default `false`)                                                                                               |
| `negative_points` / `negativePoints` | `bool`          | `boolean?` | Highlight negative values (default `false`)                                                                                              |
| `show_axis` / `showAxis`             | `bool`          | `boolean?` | Show horizontal axis (default `false`)                                                                                                   |
| `line_weight` / `lineWeight`         | `Option<f64>`   | `number?`  | Line thickness in points                                                                                                                 |
| `style`                              | `Option<u32>`   | `number?`  | Style preset (`0`–`35`), which sets the seven sparkline colors; without it no colors are written                                         |

### `SparklineType`

Supported sparkline variants and their OOXML representations:

| Value    | Rust Variant             | TypeScript Value           | OOXML Value          |
| -------- | ------------------------ | -------------------------- | -------------------- |
| Line     | `SparklineType::Line`    | `"line"`                   | `(default, omitted)` |
| Column   | `SparklineType::Column`  | `"column"`                 | `"column"`           |
| Win/Loss | `SparklineType::WinLoss` | `"winloss"` or `"stacked"` | `"stacked"`          |

### Validation

`add_sparkline` validates every `SparklineConfig` and returns `InvalidArgument`
unless all of these hold:

 -  `location` is a single cell.
 -  `data_range` is a cell, a range, or whole rows or columns, with an optional
    sheet name. Unions, defined names, other workbooks, and ranges over several
    sheets are rejected.
 -  `line_weight`, when set, is finite and positive.
 -  `style`, when set, is within `0..=35`.

Sparklines of an opened file are not validated.

**Rust:**

~~~~ rust
use sheetkit::{SparklineConfig, Workbook};

let mut wb = Workbook::new();
let mut config = SparklineConfig::new("'My Data'!A1:A10", "B1");
config.style = Some(5);
wb.add_sparkline("Sheet1", &config)?;

// Not a single cell: returns Error::InvalidArgument.
let invalid = SparklineConfig::new("Sheet1!A1:A10", "B1:B2");
assert!(wb.add_sparkline("Sheet1", &invalid).is_err());
~~~~


Theme colors
------------

Resolve SpreadsheetML theme color slots (`0`–`11`) to 8-character ARGB hex
strings with an optional tint adjustment. For gradient fills
(`GradientFillStyle`, `GradientStop`, `GradientType`), see [Styles](./style.md).

### `get_theme_color(index, tint)` / `getThemeColor(index, tint?)`

Resolve a theme color by its SpreadsheetML index (`0`–`11`) and optional tint
value. Positive tint values lighten the color toward white; negative tint
values darken it toward black. Returns `None` in Rust or `null` in TypeScript
when `index` is out of range.

| Parameter | Rust Type     | TS Type                       | Description                                |
| --------- | ------------- | ----------------------------- | ------------------------------------------ |
| `index`   | `u32`         | `number`                      | SpreadsheetML theme color index (`0`–`11`) |
| `tint`    | `Option<f64>` | `number \| null \| undefined` | Optional tint in `-1.0..=1.0`              |

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::new();

// Get accent1 color without tint
let accent = wb.get_theme_color(4, None); // Some("FF4472C4")

// Lighten dk1 (black) by 50%
let lightened = wb.get_theme_color(1, Some(0.5)); // Some("FF808080")

// Darken lt1 (white) by 50%
let darkened = wb.get_theme_color(0, Some(-0.5)); // Some("FF808080")

// Out-of-range index returns None
let invalid = wb.get_theme_color(99, None); // None
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();

// Get accent1 color without tint
const accent = wb.getThemeColor(4, null); // "FF4472C4"

// Lighten dk1 (black) by 50%
const lightened = wb.getThemeColor(1, 0.5); // "FF808080"

// Darken lt1 (white) by 50%
const darkened = wb.getThemeColor(0, -0.5); // "FF808080"

// Out-of-range index returns null
const invalid = wb.getThemeColor(99, null); // null
~~~~

#### Theme color indices

SpreadsheetML style indices map `lt1` (`0`), `dk1` (`1`), `lt2` (`2`), and
`dk2` (`3`) before `accent1`–`accent6`, `hlink`, and `folHlink`:

| Index | Slot Name  | Default ARGB Color |
| ----- | ---------- | ------------------ |
| `0`   | `lt1`      | `FFFFFFFF`         |
| `1`   | `dk1`      | `FF000000`         |
| `2`   | `lt2`      | `FFE7E6E6`         |
| `3`   | `dk2`      | `FF44546A`         |
| `4`   | `accent1`  | `FF4472C4`         |
| `5`   | `accent2`  | `FFED7D31`         |
| `6`   | `accent3`  | `FFA5A5A5`         |
| `7`   | `accent4`  | `FFFFC000`         |
| `8`   | `accent5`  | `FF5B9BD5`         |
| `9`   | `accent6`  | `FF70AD47`         |
| `10`  | `hlink`    | `FF0563C1`         |
| `11`  | `folHlink` | `FF954F72`         |


Rich text
---------

Rich text stores multiple independently formatted text runs inside a single
cell.

### `set_cell_rich_text(sheet, cell, runs)` / `setCellRichText(sheet, cell, runs)`

Write a sequence of formatted runs to a cell. Any `size` value must be finite
and greater than `0`, and any `color` must be a hex color, which is stored as
eight upper-case digits (`FFFF0000`). Other color text returns
`InvalidArgument` and changes nothing. This also applies to a run read from a
file with an invalid color: replace or clear its `color` before you write it
back.

**Rust:**

~~~~ rust
use sheetkit::{RichTextRun, Workbook};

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
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setCellRichText("Sheet1", "A1", [
    { text: "Bold text", font: "Arial", size: 14, bold: true, color: "#FF0000" },
    { text: " normal text" },
]);
~~~~

### `get_cell_rich_text(sheet, cell)` / `getCellRichText(sheet, cell)`

Retrieve rich text runs from a cell. Returns `None` in Rust or `null` in
TypeScript if the cell does not hold rich text.

**Rust:**

~~~~ rust
if let Some(runs) = wb.get_cell_rich_text("Sheet1", "A1")? {
    for run in &runs {
        println!("Text: {:?}, Bold: {}", run.text, run.bold);
    }
}
~~~~

**TypeScript:**

~~~~ typescript
const runs = wb.getCellRichText("Sheet1", "A1");
if (runs) {
    for (const run of runs) {
        console.log(`Text: ${run.text}, Bold: ${run.bold ?? false}`);
    }
}
~~~~

### `RichTextRun` / `JsRichTextRun`

Each run describes one text segment and its formatting:

| Field (Rust / TS) | Rust Type        | TS Type    | Description                                                                                                 |
| ----------------- | ---------------- | ---------- | ----------------------------------------------------------------------------------------------------------- |
| `text`            | `String`         | `string`   | Plain text content of this run                                                                              |
| `font`            | `Option<String>` | `string?`  | Font family name (for example, `"Arial"`)                                                                   |
| `size`            | `Option<f64>`    | `number?`  | Font size in points (must be finite and `> 0`)                                                              |
| `bold`            | `bool`           | `boolean?` | Bold text flag                                                                                              |
| `italic`          | `bool`           | `boolean?` | Italic text flag                                                                                            |
| `color`           | `Option<String>` | `string?`  | `RRGGBB` or `AARRGGBB` hex color, with or without `#` (for example, `"#FF0000"`); read back as `"FFFF0000"` |

### `CellValue::RichString` (Rust only)

Rich text cells use `CellValue::RichString(Vec<RichTextRun>)`. Calling
`Display` or formatting the value concatenates all run texts into plain text.

~~~~ rust
use sheetkit::CellValue;

if let CellValue::RichString(runs) = wb.get_cell_value("Sheet1", "A1")? {
    println!("Rich text with {} runs", runs.len());
}
~~~~

### `rich_text_to_plain(runs)` (Rust only)

Concatenate the plain text of every run in a slice:

~~~~ rust
use sheetkit::rich_text_to_plain;

let plain = rich_text_to_plain(&runs);
~~~~


Threaded comments
-----------------

Threaded comments (Excel 2019+) support conversation threads with replies,
shared author metadata (`Person`), and a resolved state. They are stored in
`xl/threadedComments/threadedComment{N}.xml` alongside a placeholder legacy
comment required by Excel. A single cell cannot hold both an ordinary legacy
comment and a threaded comment; adding a threaded comment on a cell that
already has a legacy comment returns an error.

Each cell holds one thread, that is, one root comment and its replies. Cell
arguments accept any A1 spelling, such as `"b2"` or `"$B$2"`.

> **Privacy:** The names and account identifiers of commenters are stored in the
> person list of the workbook. They stay in the file after the comments, or the
> sheet that holds them, are deleted.

### `add_threaded_comment(sheet, cell, input)` / `addThreadedComment(sheet, cell, input)`

Add a threaded comment or reply to a cell and return its generated comment ID.
If `author` is not yet in the person list, SheetKit adds a person entry
automatically.

Returns `InvalidArgument` for a second root comment on a cell and for a reply
whose parent is on another cell. A reply to a reply is attached to the root
comment of the thread.

**Rust:**

~~~~ rust
use sheetkit::{ThreadedCommentInput, Workbook};

let mut wb = Workbook::new();
let comment_id = wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Alice".into(),
        text: "Review this value.".into(),
        parent_id: None,
    },
)?;

// Reply to an existing comment
wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Bob".into(),
        text: "Looks correct.".into(),
        parent_id: Some(comment_id.clone()),
    },
)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const commentId = wb.addThreadedComment("Sheet1", "A1", {
    author: "Alice",
    text: "Review this value.",
});

// Reply to an existing comment
wb.addThreadedComment("Sheet1", "A1", {
    author: "Bob",
    text: "Looks correct.",
    parentId: commentId,
});
~~~~

### `get_threaded_comments(sheet)` / `getThreadedComments(sheet)`

Get all threaded comments on a sheet.

Each returned comment copies the referenced person's display name. On untrusted
workbooks, after the first use of a person entry within the call, every
additional copy counts against a 256 MiB per-call output budget; exceeding it
fails with `resource_limit_exceeded` (operation `data_traverse`, category
`output`, dimension `output_bytes`) before copying data.

**Rust:**

~~~~ rust
let comments = wb.get_threaded_comments("Sheet1")?;
for c in &comments {
    println!("{}: {} (by {})", c.cell_ref, c.text, c.author);
}
~~~~

**TypeScript:**

~~~~ typescript
const comments = wb.getThreadedComments("Sheet1");
for (const c of comments) {
    console.log(`${c.cellRef}: ${c.text} (by ${c.author})`);
}
~~~~

### `get_threaded_comments_by_cell(sheet, cell)` / `getThreadedCommentsByCell(sheet, cell)`

Get threaded comments for a single cell. The same 256 MiB per-call output
budget applies on untrusted workbooks.

**Rust:**

~~~~ rust
let comments = wb.get_threaded_comments_by_cell("Sheet1", "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
const comments = wb.getThreadedCommentsByCell("Sheet1", "A1");
~~~~

### `delete_threaded_comment(sheet, comment_id)` / `deleteThreadedComment(sheet, commentId)`

Delete a threaded comment by ID, together with all replies to it. Returns an
error if the ID does not exist.

**Rust:**

~~~~ rust
wb.delete_threaded_comment("Sheet1", &comment_id)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteThreadedComment("Sheet1", commentId);
~~~~

### `resolve_threaded_comment(sheet, comment_id, done)` / `resolveThreadedComment(sheet, commentId, done)`

Set the resolved (`done`) state of a threaded comment. Returns an error if the
ID does not exist.

**Rust:**

~~~~ rust
wb.resolve_threaded_comment("Sheet1", &comment_id, true)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.resolveThreadedComment("Sheet1", commentId, true);
~~~~

### `try_add_person(input)` / `addPerson(input)`

Add a person to the shared person list and return their ID. If a person with
the same `display_name` / `displayName` already exists, also in the opened
file, their existing ID is returned. The list is saved even when the workbook
has no thread.

Fails when the person list of the opened file cannot be read. In Rust,
`add_person` does the same without returning that error; the save then keeps the
stored list, and the added person is not written.

**Rust:**

~~~~ rust
use sheetkit::PersonInput;

let person_id = wb.try_add_person(&PersonInput {
    display_name: "Alice".into(),
    user_id: Some("alice@example.com".into()),
    provider_id: Some("ADAL".into()),
})?;
~~~~

**TypeScript:**

~~~~ typescript
const personId = wb.addPerson({
    displayName: "Alice",
    userId: "alice@example.com",
    providerId: "ADAL",
});
~~~~

### `get_persons()` / `getPersons()`

Return all entries in the workbook's shared person list.

**Rust:**

~~~~ rust
let persons = wb.get_persons();
~~~~

**TypeScript:**

~~~~ typescript
const persons = wb.getPersons();
~~~~

### `ThreadedCommentInput` / `JsThreadedCommentInput`

Input payload for adding a threaded comment or reply:

| Field (Rust / TS)        | Rust Type        | TS Type   | Description                                                    |
| ------------------------ | ---------------- | --------- | -------------------------------------------------------------- |
| `author`                 | `String`         | `string`  | Author display name (auto-added to the person list if missing) |
| `text`                   | `String`         | `string`  | Comment body text                                              |
| `parent_id` / `parentId` | `Option<String>` | `string?` | Parent comment ID when adding a reply                          |

### `ThreadedCommentData` / `JsThreadedCommentData`

Output structure returned for each threaded comment:

| Field (Rust / TS)        | Rust Type        | TS Type   | Description                          |
| ------------------------ | ---------------- | --------- | ------------------------------------ |
| `id`                     | `String`         | `string`  | Unique comment ID                    |
| `cell_ref` / `cellRef`   | `String`         | `string`  | Cell reference (for example, `"A1"`) |
| `text`                   | `String`         | `string`  | Comment body text                    |
| `author`                 | `String`         | `string`  | Author display name                  |
| `person_id` / `personId` | `String`         | `string`  | Referenced person ID                 |
| `date_time` / `dateTime` | `String`         | `string`  | ISO 8601 UTC timestamp               |
| `parent_id` / `parentId` | `Option<String>` | `string?` | Parent comment ID for replies        |
| `done`                   | `bool`           | `boolean` | Resolved state                       |

### `PersonInput` / `JsPersonInput`

Input payload for registering a person:

| Field (Rust / TS)              | Rust Type        | TS Type   | Description                                |
| ------------------------------ | ---------------- | --------- | ------------------------------------------ |
| `display_name` / `displayName` | `String`         | `string`  | Person display name                        |
| `user_id` / `userId`           | `Option<String>` | `string?` | User identifier (such as an email address) |
| `provider_id` / `providerId`   | `Option<String>` | `string?` | Identity provider ID                       |

### `PersonData` / `JsPersonData`

Output structure returned for each person entry:

| Field (Rust / TS)              | Rust Type        | TS Type   | Description          |
| ------------------------------ | ---------------- | --------- | -------------------- |
| `id`                           | `String`         | `string`  | Unique person ID     |
| `display_name` / `displayName` | `String`         | `string`  | Person display name  |
| `user_id` / `userId`           | `Option<String>` | `string?` | User identifier      |
| `provider_id` / `providerId`   | `Option<String>` | `string?` | Identity provider ID |


VBA project extraction
----------------------

SheetKit provides read-only access to VBA macros stored inside `.xlsm`
workbooks (`xl/vbaProject.bin`).

### `get_vba_project()` / `getVbaProject()`

Return the raw binary contents of `xl/vbaProject.bin`, or `None` in Rust and
`null` in TypeScript when the workbook has no VBA project. In TypeScript, the
return type is `Buffer | null` in Node.js and `Uint8Array | null` in browsers.

**Rust:**

~~~~ rust
let raw: Option<&[u8]> = wb.get_vba_project();
~~~~

**TypeScript:**

~~~~ typescript
const raw = wb.getVbaProject();
~~~~

### `get_vba_modules()` / `getVbaModules(limits?)`

Parse the OLE/CFB container in `xl/vbaProject.bin`, decompress each module's
source code, and return a `VbaProject` (`JsVbaProject`) containing the
extracted modules and any non-fatal warnings. Returns `None`/`null` if no VBA
project is present, or an error if the container is corrupt or exceeds limits.
In Rust, use `get_vba_modules_with_limits(limits)` to supply explicit
`VbaLimits`.

Codepages 1252 (Windows-1252) and 65001 (UTF-8) are decoded without data loss.
Codepages 932 (Shift-JIS), 949 (Korean), and 936 (GBK) are decoded with lossy
fallback: ASCII characters (and half-width katakana in CP932) are kept, while
other double-byte characters become `U+FFFD` and `warnings` records the
replacement count per affected module. Unrecognized codepages fall back to
lossy UTF-8 decoding with a warning. Module names prefer the Unicode
stream-name record when present. Module types come from the project's module
list, not from the module names, so they are right for localized files.

**Rust:**

~~~~ rust
if let Some(project) = wb.get_vba_modules()? {
    for m in &project.modules {
        println!("{}: {:?}", m.name, m.module_type);
        println!("{}", m.source_code);
    }
    for warning in &project.warnings {
        eprintln!("VBA warning: {warning}");
    }
}
~~~~

**TypeScript:**

~~~~ typescript
const project = wb.getVbaModules();
if (project) {
    for (const m of project.modules) {
        console.log(`${m.name}: ${m.moduleType}`);
        console.log(m.sourceCode);
    }
    for (const warning of project.warnings) {
        console.warn(`VBA warning: ${warning}`);
    }
}
~~~~

### `VbaProject` / `JsVbaProject`

`get_vba_modules` and `getVbaModules` return this container object:

| Field (Rust / TS) | Rust Type        | TS Type         | Description                                   |
| ----------------- | ---------------- | --------------- | --------------------------------------------- |
| `modules`         | `Vec<VbaModule>` | `JsVbaModule[]` | Extracted VBA modules                         |
| `warnings`        | `Vec<String>`    | `string[]`      | Non-fatal warnings recorded during extraction |

### `VbaModule` / `JsVbaModule`

Each extracted module contains these fields:

| Field (Rust / TS)            | Rust Type       | TS Type  | Description                                                                                                                     |
| ---------------------------- | --------------- | -------- | ------------------------------------------------------------------------------------------------------------------------------- |
| `name`                       | `String`        | `string` | Module name (for example, `"Module1"`)                                                                                          |
| `source_code` / `sourceCode` | `String`        | `string` | Decompressed VBA source code                                                                                                    |
| `module_type` / `moduleType` | `VbaModuleType` | `string` | One of `Standard`/`"standard"`, `Class`/`"class"`, `Form`/`"form"`, `Document`/`"document"`, or `ThisWorkbook`/`"thisWorkbook"` |


Utility functions
-----------------

These helper functions are available in the Rust crate only
(`sheetkit::utils::cell_ref` and `sheetkit::cell`).

### Cell reference helpers (Rust only)

#### `cell_name_to_coordinates(cell)`

Convert an A1-style cell reference to 1-based `(col, row)` coordinates.
Absolute-reference markers (`$`) are stripped during parsing.

~~~~ rust
use sheetkit::utils::cell_ref::cell_name_to_coordinates;

let (col, row) = cell_name_to_coordinates("B3")?;
assert_eq!((col, row), (2, 3));

// Absolute references are supported
let (col, row) = cell_name_to_coordinates("$AA$100")?;
assert_eq!((col, row), (27, 100));
~~~~

#### `coordinates_to_cell_name(col, row)`

Convert 1-based `(col, row)` coordinates to an A1-style cell reference.

~~~~ rust
use sheetkit::utils::cell_ref::coordinates_to_cell_name;

let name = coordinates_to_cell_name(2, 3)?;
assert_eq!(name, "B3");
~~~~

#### `column_name_to_number(name)`

Convert column letters (`"A"`–`"XFD"`) to a 1-based column number
(`1..=16_384`).

~~~~ rust
use sheetkit::utils::cell_ref::column_name_to_number;

assert_eq!(column_name_to_number("A")?, 1);
assert_eq!(column_name_to_number("Z")?, 26);
assert_eq!(column_name_to_number("AA")?, 27);
assert_eq!(column_name_to_number("XFD")?, 16_384);
~~~~

#### `column_number_to_name(num)`

Convert a 1-based column number (`1..=16_384`) to column letters.

~~~~ rust
use sheetkit::utils::cell_ref::column_number_to_name;

assert_eq!(column_number_to_name(1)?, "A");
assert_eq!(column_number_to_name(26)?, "Z");
assert_eq!(column_number_to_name(27)?, "AA");
assert_eq!(column_number_to_name(16_384)?, "XFD");
~~~~

### Date conversion functions (Rust only)

Available in `sheetkit::cell` (and re-exported at the `sheetkit` crate root):

 -  `date_to_serial(jiff::civil::Date) -> f64`: Convert a `jiff::civil::Date`
    to an Excel serial number.
 -  `datetime_to_serial(jiff::civil::DateTime) -> f64`: Convert a
    `jiff::civil::DateTime` to an Excel serial number with a fractional time
    part (sub-second precision is ignored).
 -  `serial_to_date(f64) -> Option<jiff::civil::Date>`: Floor a serial number
    to its whole day and return a `jiff::civil::Date`. Covers `1..=2,958,465`
    (`1900-01-01` through `9999-12-31`).
 -  `serial_to_datetime(f64) -> Option<jiff::civil::DateTime>`: Convert a
    serial number in `1..=2,958,465` (`1900-01-01` through `9999-12-31`) to a
    `jiff::civil::DateTime`, rounding the fractional time to the nearest second.

`CellValue` implements `From<jiff::civil::Date>` and
`From<jiff::civil::DateTime>`, and `jiff::civil::Date` and
`jiff::civil::DateTime` are serde-serializable.

~~~~ rust
use sheetkit::cell::{date_to_serial, serial_to_date};

let date = jiff::civil::date(2025, 6, 15);
let serial = date_to_serial(date);
assert_eq!(serial_to_date(serial), Some(date));
~~~~

Excel's 1900 date system treats 1900 as a leap year even though February 29,
1900 did not exist. These helpers account for that offset (March 1, 1900 is
serial `61`), and `serial_to_date` and `serial_to_datetime` map serial `60` to
`1900-02-28`. They always use the 1900 system. A `CellValue::Date` is a 1900
serial in every workbook, also when the file uses the 1904 system; see
[1904 date system](./cell.md#_1904-date-system).

Boundary rules for date conversions:

 -  `date_to_serial`, `datetime_to_serial`, and `CellValue::from` accept
    `jiff::civil::Date` and `jiff::civil::DateTime` values in years
    `-9999..=9999`.
 -  `serial_to_date` and `serial_to_datetime` return `None` for non-finite
    values, serials below `1`, and serials whose floor is `2,958,466` or higher
    (`2,958,465.5` still maps to `9999-12-31`). `serial_to_datetime` also
    returns `None` when the rounded time reaches `24:00:00`.
 -  For newly written values, `StreamWriter` date cells and cached formula date
    results emit `t="d"` only when the serial converts to `YYYY-MM-DDTHH:MM:SS`
    in years `1900..=9999` with rounded time below `24:00:00`. Unchanged
    `t="d"` cells loaded from an existing workbook are preserved on save.
 -  The `DATE` formula function returns `#NUM!` for dates before serial `0`.
    See [DateValue (TypeScript)](./cell.md#datevalue-typescript) for TypeScript
    date ranges.

### Date format detection functions (Rust only)

#### `is_date_num_fmt(num_fmt_id)`

Return `true` if a built-in number format ID represents a date or time format
(`14..=22` and `45..=47`).

~~~~ rust
use sheetkit::is_date_num_fmt;

assert!(is_date_num_fmt(14));   // m/d/yyyy
assert!(is_date_num_fmt(22));   // m/d/yyyy h:mm
assert!(!is_date_num_fmt(0));   // General
assert!(!is_date_num_fmt(49));  // @
~~~~

#### `is_date_format_code(code)`

Return `true` if one of the first two sections of a custom number format string
contains date or time tokens (`y`, `m`, `d`, `h`, `s`). Quoted literals,
escaped and padding characters, and bracketed parts other than elapsed time
(`[h]`, `[m]`, `[s]`) are ignored. A code longer than 4,096 bytes is never a
date.

~~~~ rust
use sheetkit::is_date_format_code;

assert!(is_date_format_code("yyyy-mm-dd"));
assert!(is_date_format_code("h:mm:ss AM/PM"));
assert!(!is_date_format_code("#,##0.00"));
assert!(!is_date_format_code("\"year\" 0"));
~~~~
