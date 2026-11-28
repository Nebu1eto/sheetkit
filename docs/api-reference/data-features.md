## Merge Cells

Merge cells combines a rectangular range of cells into a single visual cell.

### `merge_cells(sheet, top_left, bottom_right)` / `mergeCells(sheet, topLeft, bottomRight)`

Merge a range of cells defined by its top-left and bottom-right corners.

**Rust:**

```rust
wb.merge_cells("Sheet1", "A1", "C3")?;
```

**TypeScript:**

```typescript
wb.mergeCells("Sheet1", "A1", "C3");
```

### `unmerge_cell(sheet, reference)` / `unmergeCell(sheet, reference)`

Remove a merged cell range. The `reference` must match the exact range that was merged (e.g., "A1:C3").

**Rust:**

```rust
wb.unmerge_cell("Sheet1", "A1:C3")?;
```

**TypeScript:**

```typescript
wb.unmergeCell("Sheet1", "A1:C3");
```

### `get_merge_cells(sheet)` / `getMergeCells(sheet)`

Get all merged cell ranges on a sheet. Returns a list of range strings.

**Rust:**

```rust
let ranges: Vec<String> = wb.get_merge_cells("Sheet1")?;
// e.g., ["A1:C3", "E5:F6"]
```

**TypeScript:**

```typescript
const ranges: string[] = wb.getMergeCells("Sheet1");
```

---

## Hyperlinks

Hyperlinks can link cells to external URLs, internal sheet references, or email addresses.

### `set_cell_hyperlink` / `setCellHyperlink`

Set a hyperlink on a cell.

**Rust:**

```rust
use sheetkit::hyperlink::HyperlinkType;

// External URL
wb.set_cell_hyperlink("Sheet1", "A1", HyperlinkType::External("https://example.com".into()), Some("Example"), Some("Click to visit"))?;

// Internal sheet reference
wb.set_cell_hyperlink("Sheet1", "B1", HyperlinkType::Internal("Sheet2!A1".into()), None, None)?;

// Email
wb.set_cell_hyperlink("Sheet1", "C1", HyperlinkType::Email("mailto:user@example.com".into()), None, None)?;
```

**TypeScript:**

```typescript
// External URL
wb.setCellHyperlink("Sheet1", "A1", {
    linkType: "external",
    target: "https://example.com",
    display: "Example",
    tooltip: "Click to visit",
});

// Internal sheet reference
wb.setCellHyperlink("Sheet1", "B1", {
    linkType: "internal",
    target: "Sheet2!A1",
});

// Email
wb.setCellHyperlink("Sheet1", "C1", {
    linkType: "email",
    target: "mailto:user@example.com",
});
```

The cell is a cell or range reference in any A1 spelling, such as `"b2"`, `"$B$2"`, or `"$b2:c$3"`. It is stored in canonical form (`"B2"`, `"B2:C3"`) and replaces any link already on the same cell or range, whatever spelling that link was stored under. A range must run from its top-left to its bottom-right cell. Targets and internal locations must be non-empty and at most 2,084 UTF-16 code units, display text at most 2,084, and tooltips at most 255 (the limits Office enforces). Email targets must start with `mailto:`, and external or email targets must not contain control characters, including TAB. Other input fails with an invalid cell reference or invalid argument error.

> **Security:** any URI scheme is written by default, because SheetKit cannot know the caller's intent. A `file:` URL or UNC path such as `\\host\share\x.xlsx` can send the user's Windows credentials to that host when the link is clicked, and custom schemes (`ms-excel:`, `search-ms:`) start local programs. When targets come from untrusted input, apply a scheme allowlist. It rejects targets without an allowed scheme and internal locations that name another workbook.

```rust
use sheetkit::hyperlink::{HyperlinkPolicy, HyperlinkType};

let link = HyperlinkType::External(user_url);
HyperlinkPolicy::web().check(&link)?; // http, https, mailto
wb.set_cell_hyperlink("Sheet1", "A1", link, None, None)?;
```

```typescript
wb.setCellHyperlink(
    "Sheet1",
    "A1",
    { linkType: "external", target: userUrl },
    { allowedSchemes: ["http", "https", "mailto"] },
);
```

### `get_cell_hyperlink` / `getCellHyperlink`

Get hyperlink information for a cell, or `None`/`null` if no hyperlink exists. The cell may be written in any A1 spelling, so `"b2"` and `"$B$2"` find a link stored as `"B2"`.

**Rust:**

```rust
if let Some(info) = wb.get_cell_hyperlink("Sheet1", "A1")? {
    // info.link_type, info.display, info.tooltip
}
```

**TypeScript:**

```typescript
const info = wb.getCellHyperlink("Sheet1", "A1");
if (info) {
    // info.linkType, info.target, info.display, info.tooltip
}
```

### `delete_cell_hyperlink` / `deleteCellHyperlink`

Remove a hyperlink from a cell. The cell may be written in any A1 spelling; every link stored for the same cell or range is removed.

**Rust:**

```rust
wb.delete_cell_hyperlink("Sheet1", "A1")?;
```

**TypeScript:**

```typescript
wb.deleteCellHyperlink("Sheet1", "A1");
```

### HyperlinkOptions (TypeScript)

```typescript
interface JsHyperlinkOptions {
    linkType: string;    // "external" | "internal" | "email"
    target: string;      // URL, sheet reference, or mailto address
    display?: string;    // optional display text
    tooltip?: string;    // optional tooltip text
}

interface JsHyperlinkPolicy {
    allowedSchemes: string[]; // schemes without ":", case-insensitive
}
```

> Note: External and email hyperlinks are stored in the worksheet `.rels` file with `TargetMode="External"`. Internal hyperlinks use only a `location` attribute.

---

## Charts

Charts render data from cell ranges and are anchored between two cells (top-left and bottom-right corners of the chart area).

### `add_chart` / `addChart`

Add a chart to a sheet.

**Rust:**

```rust
use sheetkit::{ChartConfig, ChartSeries, ChartType};

let config = ChartConfig {
    chart_type: ChartType::Col,
    title: Some("Quarterly Sales".to_string()),
    series: vec![ChartSeries {
        name: "Revenue".to_string(),
        categories: "Sheet1!$A$2:$A$5".to_string(),
        values: "Sheet1!$B$2:$B$5".to_string(),
        x_values: None,
        bubble_sizes: None,
    }],
    show_legend: true,
    view_3d: None,
};
wb.add_chart("Sheet1", "D1", "K15", &config)?;
```

**TypeScript:**

```typescript
wb.addChart("Sheet1", "D1", "K15", {
    chartType: "col",
    title: "Quarterly Sales",
    series: [{
        name: "Revenue",
        categories: "Sheet1!$A$2:$A$5",
        values: "Sheet1!$B$2:$B$5",
    }],
    showLegend: true,
});
```

### ChartConfig

| Field | Rust Type | TS Type | Description |
| --- | --- | --- | --- |
| `chart_type` | `ChartType` | `string` | Chart type (see table below) |
| `title` | `Option<String>` | `string?` | Chart title |
| `series` | `Vec<ChartSeries>` | `JsChartSeries[]` | Data series |
| `show_legend` | `bool` | `boolean?` | Show legend (default: true) |
| `view_3d` | `Option<View3DConfig>` | `JsView3DConfig?` | 3D rotation settings |

### ChartSeries

| Field | Rust Type | TS Type | Description |
| --- | --- | --- | --- |
| `name` | `String` | `string` | Series name |
| `categories` | `String` | `string` | Category axis range (e.g., "Sheet1!$A$2:$A$5") |
| `values` | `String` | `string` | Value axis range (e.g., "Sheet1!$B$2:$B$5") |
| `x_values` | `Option<String>` | `string?` | X-axis values (scatter/bubble charts only) |
| `bubble_sizes` | `Option<String>` | `string?` | Bubble sizes (bubble charts only) |

### Supported Chart Types (43 types)

**Column charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Col` | `"col"` | Clustered column |
| `ChartType::ColStacked` | `"colStacked"` | Stacked column |
| `ChartType::ColPercentStacked` | `"colPercentStacked"` | 100% stacked column |
| `ChartType::Col3D` | `"col3D"` | 3D clustered column |
| `ChartType::Col3DStacked` | `"col3DStacked"` | 3D stacked column |
| `ChartType::Col3DPercentStacked` | `"col3DPercentStacked"` | 3D 100% stacked column |

**Bar charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Bar` | `"bar"` | Clustered bar |
| `ChartType::BarStacked` | `"barStacked"` | Stacked bar |
| `ChartType::BarPercentStacked` | `"barPercentStacked"` | 100% stacked bar |
| `ChartType::Bar3D` | `"bar3D"` | 3D clustered bar |
| `ChartType::Bar3DStacked` | `"bar3DStacked"` | 3D stacked bar |
| `ChartType::Bar3DPercentStacked` | `"bar3DPercentStacked"` | 3D 100% stacked bar |

**Line charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Line` | `"line"` | Line |
| `ChartType::LineStacked` | `"lineStacked"` | Stacked line |
| `ChartType::LinePercentStacked` | `"linePercentStacked"` | 100% stacked line |
| `ChartType::Line3D` | `"line3D"` | 3D line |

**Pie charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Pie` | `"pie"` | Pie |
| `ChartType::Pie3D` | `"pie3D"` | 3D pie |

**Area charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Area` | `"area"` | Area |
| `ChartType::AreaStacked` | `"areaStacked"` | Stacked area |
| `ChartType::AreaPercentStacked` | `"areaPercentStacked"` | 100% stacked area |
| `ChartType::Area3D` | `"area3D"` | 3D area |
| `ChartType::Area3DStacked` | `"area3DStacked"` | 3D stacked area |
| `ChartType::Area3DPercentStacked` | `"area3DPercentStacked"` | 3D 100% stacked area |

**Scatter charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Scatter` | `"scatter"` | Scatter (markers only) |
| `ChartType::ScatterSmooth` | `"scatterSmooth"` | Scatter with smooth lines |
| `ChartType::ScatterLine` | `"scatterLine"` | Scatter with straight lines |

**Radar charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Radar` | `"radar"` | Radar |
| `ChartType::RadarFilled` | `"radarFilled"` | Filled radar |
| `ChartType::RadarMarker` | `"radarMarker"` | Radar with markers |

**Stock charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::StockHLC` | `"stockHLC"` | High-Low-Close |
| `ChartType::StockOHLC` | `"stockOHLC"` | Open-High-Low-Close |
| `ChartType::StockVHLC` | `"stockVHLC"` | Volume-High-Low-Close |
| `ChartType::StockVOHLC` | `"stockVOHLC"` | Volume-Open-High-Low-Close |

**Surface charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Surface` | `"surface"` | 3D surface |
| `ChartType::Surface3D` | `"surface3D"` | 3D surface (top view) |
| `ChartType::SurfaceWireframe` | `"surfaceWireframe"` | Wireframe surface |
| `ChartType::SurfaceWireframe3D` | `"surfaceWireframe3D"` | Wireframe surface (top view) |

**Other charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::Doughnut` | `"doughnut"` | Doughnut |
| `ChartType::Bubble` | `"bubble"` | Bubble |

**Combo charts:**

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ChartType::ColLine` | `"colLine"` | Column + line combo |
| `ChartType::ColLineStacked` | `"colLineStacked"` | Stacked column + line |
| `ChartType::ColLinePercentStacked` | `"colLinePercentStacked"` | 100% stacked column + line |

### View3DConfig

| Field | Rust Type | TS Type | Description |
| --- | --- | --- | --- |
| `rot_x` | `Option<i32>` | `number?` | X-axis rotation angle |
| `rot_y` | `Option<i32>` | `number?` | Y-axis rotation angle |
| `depth_percent` | `Option<u32>` | `number?` | Depth as percentage of chart width |
| `right_angle_axes` | `Option<bool>` | `boolean?` | Use right-angle axes |
| `perspective` | `Option<u32>` | `number?` | Perspective field of view |

---

## Images

Embed images into worksheets. Supports 11 formats: PNG, JPEG, GIF, BMP, ICO, TIFF, SVG, EMF, EMZ, WMF, WMZ.

### `add_image` / `addImage`

Add an image to a sheet at the specified cell position.

**Rust:**

```rust
use sheetkit::image::{ImageConfig, ImageFormat};

let image_data = std::fs::read("logo.png")?;
let config = ImageConfig {
    data: image_data,
    format: ImageFormat::Png,
    from_cell: "B2".to_string(),
    width_px: 200,
    height_px: 100,
};
wb.add_image("Sheet1", &config)?;
```

**TypeScript:**

```typescript
import { readFileSync } from "fs";

const imageData = readFileSync("logo.png");
wb.addImage("Sheet1", {
    data: imageData,
    format: "png",   // "png" | "jpeg" | "jpg" | "gif" | "bmp" | "ico" | "tiff" | "tif" | "svg" | "emf" | "emz" | "wmf" | "wmz"
    fromCell: "B2",
    widthPx: 200,
    heightPx: 100,
});
```

### ImageConfig

| Field | Rust Type | TS Type | Description |
| --- | --- | --- | --- |
| `data` | `Vec<u8>` | `Buffer` | Raw image bytes |
| `format` | `ImageFormat` | `string` | 11 formats supported (see [Images](./image.md#supported-formats)) |
| `from_cell` | `String` | `string` | Anchor cell (top-left corner) |
| `width_px` | `u32` | `number` | Image width in pixels |
| `height_px` | `u32` | `number` | Image height in pixels |

---

## Data Validation

Data validation restricts what values users can enter in cells.

### `add_data_validation` / `addDataValidation`

Add a validation rule to a cell range.

**Rust:**

```rust
use sheetkit::validation::*;

// Dropdown list
let config = DataValidationConfig {
    sqref: "B2:B100".to_string(),
    validation_type: ValidationType::List,
    operator: None,
    formula1: Some("\"Red,Green,Blue\"".to_string()),
    formula2: None,
    allow_blank: true,
    error_style: Some(ErrorStyle::Stop),
    error_title: Some("Invalid color".to_string()),
    error_message: Some("Please select from the list.".to_string()),
    prompt_title: Some("Color".to_string()),
    prompt_message: Some("Choose a color.".to_string()),
    show_input_message: true,
    show_error_message: true,
};
wb.add_data_validation("Sheet1", &config)?;
```

**TypeScript:**

```typescript
wb.addDataValidation("Sheet1", {
    sqref: "B2:B100",
    validationType: "list",
    formula1: '"Red,Green,Blue"',
    allowBlank: true,
    errorStyle: "stop",
    errorTitle: "Invalid color",
    errorMessage: "Please select from the list.",
    promptTitle: "Color",
    promptMessage: "Choose a color.",
    showInputMessage: true,
    showErrorMessage: true,
});
```

> Note (Node.js): `validationType` must be a supported value (`none`, `list`, `whole`, `decimal`, `date`, `time`, `textLength`, `custom`). Unknown values return an error. The `sqref` must be a valid cell range (e.g. `"A1:B10"`). For types other than `none`, `formula1` is required. For `between`/`notBetween` operators, `formula2` is also required.

### `get_data_validations` / `getDataValidations`

Get all data validation rules on a sheet.

**Rust:**

```rust
let validations = wb.get_data_validations("Sheet1")?;
```

**TypeScript:**

```typescript
const validations = wb.getDataValidations("Sheet1");
```

### `remove_data_validation` / `removeDataValidation`

Remove a data validation rule by its cell range (sqref).

**Rust:**

```rust
wb.remove_data_validation("Sheet1", "B2:B100")?;
```

**TypeScript:**

```typescript
wb.removeDataValidation("Sheet1", "B2:B100");
```

### Validation Types

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ValidationType::None` | `"none"` | No constraint (prompt/message only) |
| `ValidationType::Whole` | `"whole"` | Whole number |
| `ValidationType::Decimal` | `"decimal"` | Decimal number |
| `ValidationType::List` | `"list"` | Dropdown list |
| `ValidationType::Date` | `"date"` | Date value |
| `ValidationType::Time` | `"time"` | Time value |
| `ValidationType::TextLength` | `"textLength"` | Text length constraint |
| `ValidationType::Custom` | `"custom"` | Custom formula |

### Validation Operators

Used with `Whole`, `Decimal`, `Date`, `Time`, and `TextLength` types. TypeScript input is case-insensitive; output uses camelCase matching the OOXML spec:

| Rust | TypeScript |
| --- | --- |
| `ValidationOperator::Between` | `"between"` |
| `ValidationOperator::NotBetween` | `"notBetween"` |
| `ValidationOperator::Equal` | `"equal"` |
| `ValidationOperator::NotEqual` | `"notEqual"` |
| `ValidationOperator::LessThan` | `"lessThan"` |
| `ValidationOperator::LessThanOrEqual` | `"lessThanOrEqual"` |
| `ValidationOperator::GreaterThan` | `"greaterThan"` |
| `ValidationOperator::GreaterThanOrEqual` | `"greaterThanOrEqual"` |

### Error Styles

| Rust | TypeScript | Description |
| --- | --- | --- |
| `ErrorStyle::Stop` | `"stop"` | Reject invalid input |
| `ErrorStyle::Warning` | `"warning"` | Warn but allow |
| `ErrorStyle::Information` | `"information"` | Inform only |

---

## Comments

Comments (also known as notes) attach text annotations to individual cells.

When a comment is added, SheetKit automatically generates a VML (Vector Markup Language) drawing part (`xl/drawings/vmlDrawingN.vml`) and a `<legacyDrawing>` reference in the worksheet XML. This ensures that comments render correctly in the Excel UI, which requires VML legacy drawing support for note pop-up boxes.

When opening an existing workbook that already contains VML comment drawings, SheetKit preserves the VML parts through the save/open cycle. When all comments on a sheet are removed, the associated VML part and relationships are cleaned up automatically.

### `add_comment` / `addComment`

Add a comment to a cell.

**Rust:**

```rust
use sheetkit::comment::CommentConfig;

wb.add_comment("Sheet1", &CommentConfig {
    cell: "A1".to_string(),
    author: "Alice".to_string(),
    text: "Please verify this value.".to_string(),
})?;
```

**TypeScript:**

```typescript
wb.addComment("Sheet1", {
    cell: "A1",
    author: "Alice",
    text: "Please verify this value.",
});
```

### `get_comments` / `getComments`

Get all comments on a sheet.

Each returned comment copies the author name it references. On untrusted workbooks, after the first use of an author entry in this call, each additional copy of that entry's author name counts against a 256 MiB per-call budget; a file whose comments would exceed it fails with `resource_limit_exceeded` (operation `data_traverse`, category `output`, dimension `output_bytes`) before anything is copied.

**Rust:**

```rust
let comments = wb.get_comments("Sheet1")?;
for c in &comments {
    println!("{}: {} (by {})", c.cell, c.text, c.author);
}
```

**TypeScript:**

```typescript
const comments = wb.getComments("Sheet1");
```

### `remove_comment` / `removeComment`

Remove a comment from a specific cell.

**Rust:**

```rust
wb.remove_comment("Sheet1", "A1")?;
```

**TypeScript:**

```typescript
wb.removeComment("Sheet1", "A1");
```

### VML Compatibility

Excel uses VML (Vector Markup Language) for rendering comment note boxes. SheetKit handles the following automatically:

- Generating minimal VML drawing parts when new comments are created.
- Preserving existing VML parts from workbooks opened from disk.
- Wiring `<legacyDrawing>` relationship references in worksheet XML.
- Adding the appropriate content type entries for VML parts.
- Cleaning up VML parts and relationships when all comments on a sheet are removed.

No additional API calls are needed. The VML handling is transparent to the user.

---

## Auto-Filter

Auto-filter adds dropdown filter controls to a header row.

### `set_auto_filter` / `setAutoFilter`

Set an auto-filter on a cell range. The first row of the range becomes the filter header.

**Rust:**

```rust
wb.set_auto_filter("Sheet1", "A1:D100")?;
```

**TypeScript:**

```typescript
wb.setAutoFilter("Sheet1", "A1:D100");
```

### `remove_auto_filter` / `removeAutoFilter`

Remove the auto-filter from a sheet.

**Rust:**

```rust
wb.remove_auto_filter("Sheet1")?;
```

**TypeScript:**

```typescript
wb.removeAutoFilter("Sheet1");
```

---

## Conditional Formatting

Conditional formatting changes the appearance of cells based on rules applied to their values.

### `set_conditional_format` / `setConditionalFormat`

Apply one or more conditional formatting rules to a cell range. The range (`sqref`) is one or more space-separated parts, such as `"A1:B10 D1"`. Each part is a cell (`D1`), a cell range (`A1:B10`), a whole-column range (`A:C`), or a whole-row range (`2:5`), with or without `$` markers. Whole-column and whole-row ranges are stored the way Excel stores them, as a cell range in ascending order without `$` markers: `A:A` becomes `A1:A1048576`, and `5:2` becomes `A2:XFD5`. Cells and cell ranges are stored as given, and parts are joined with single spaces. Anything else, such as a sheet-qualified reference (`Sheet1!A1`), a lone column or row (`A`, `1`), a range that mixes a column and a row (`A:1`), or a row or column outside the sheet (`0:0`, `XFE:XFE`), returns `InvalidReference`.

On untrusted workbooks, a rule with a custom number format fails with `CellStylesExceeded`, without changing the workbook, when the stylesheet already holds more than 130,860 number formats, cell style formats, or differential formats.

**Rust:**

```rust
use sheetkit::{
    CfOperator, ConditionalFormatRule, ConditionalFormatType, ConditionalStyle, FillStyle,
    FontStyle, PatternType, StyleColor,
};

// Highlight cells greater than 100 in red
let rules = vec![ConditionalFormatRule {
    rule_type: ConditionalFormatType::CellIs {
        operator: CfOperator::GreaterThan,
        formula: "100".to_string(),
        formula2: None,
    },
    format: Some(ConditionalStyle {
        font: Some(FontStyle {
            color: Some(StyleColor::Rgb("#FF0000".to_string())),
            ..Default::default()
        }),
        fill: Some(FillStyle {
            pattern: PatternType::Solid,
            fg_color: Some(StyleColor::Rgb("#FFCCCC".to_string())),
            bg_color: None,
            gradient: None,
        }),
        border: None,
        num_fmt: None,
    }),
    priority: Some(1),
    stop_if_true: false,
}];
wb.set_conditional_format("Sheet1", "A1:A100", &rules)?;
```

**TypeScript:**

```typescript
wb.setConditionalFormat("Sheet1", "A1:A100", [{
    ruleType: "cellIs",
    operator: "greaterThan",
    formula: "100",
    format: {
        font: { color: "#FF0000" },
        fill: { pattern: "solid", fgColor: "#FFCCCC" },
    },
    priority: 1,
}]);
```

### `get_conditional_formats` / `getConditionalFormats`

Get all conditional formatting rules for a sheet.

Each `sqref` is returned in its stored form, so rules set on `"A:A"` read back with `"A1:A1048576"`.

Each returned rule copies the differential format it references. On untrusted workbooks, copies of one differential format after the first count against a 256 MiB per-call budget; a file whose rules would exceed it fails with `resource_limit_exceeded` (operation `data_traverse`, category `output`, dimension `output_bytes`) before anything is copied.

**Rust:**

```rust
let formats = wb.get_conditional_formats("Sheet1")?;
// Vec<(sqref: String, rules: Vec<ConditionalFormatRule>)>
```

**TypeScript:**

```typescript
const formats = wb.getConditionalFormats("Sheet1");
// JsConditionalFormatEntry[]
// { sqref: string, rules: JsConditionalFormatRule[] }[]
```

### `delete_conditional_format` / `deleteConditionalFormat`

Remove conditional formatting for a specific cell range. A block is removed when its stored range equals `sqref` exactly, or when both normalize to the same form, so `"A:A"` removes a block stored as `A1:A1048576`. Removing nothing is not an error.

**Rust:**

```rust
wb.delete_conditional_format("Sheet1", "A1:A100")?;
```

**TypeScript:**

```typescript
wb.deleteConditionalFormat("Sheet1", "A1:A100");
```

### Rule Types (17 types)

| Rule Type | Description | Key Fields |
| --- | --- | --- |
| `cellIs` | Compare cell value against formula(s) | `operator`, `formula`, `formula2` |
| `expression` | Custom formula evaluates to true/false | `formula` |
| `colorScale` | Gradient color scale (2 or 3 colors) | `min/mid/max_type`, `min/mid/max_value`, `min/mid/max_color` |
| `dataBar` | Data bar proportional to value | `min/max_type`, `min/max_value`, `bar_color`, `show_value` |
| `duplicateValues` | Highlight duplicate values | (no extra fields) |
| `uniqueValues` | Highlight unique values | (no extra fields) |
| `top10` | Top N values | `rank`, `percent` |
| `bottom10` | Bottom N values | `rank`, `percent` |
| `aboveAverage` | Above/below average values | `above`, `equal_average` |
| `containsBlanks` | Cells that are blank | (no extra fields) |
| `notContainsBlanks` | Cells that are not blank | (no extra fields) |
| `containsErrors` | Cells containing errors | (no extra fields) |
| `notContainsErrors` | Cells without errors | (no extra fields) |
| `containsText` | Cells containing specific text | `text` |
| `notContainsText` | Cells not containing text | `text` |
| `beginsWith` | Cells beginning with text | `text` |
| `endsWith` | Cells ending with text | `text` |

### CfOperator Values

Used with `cellIs` rules: `lessThan`, `lessThanOrEqual`, `equal`, `notEqual`, `greaterThanOrEqual`, `greaterThan`, `between`, `notBetween`.

### CfValueType Values

Used with `colorScale` and `dataBar` for min/mid/max: `num`, `percent`, `min`, `max`, `percentile`, `formula`.

### Examples

**Color scale (green to red):**

```typescript
wb.setConditionalFormat("Sheet1", "B2:B50", [{
    ruleType: "colorScale",
    minType: "min",
    minColor: "#63BE7B",
    maxType: "max",
    maxColor: "#F8696B",
}]);
```

**Data bar:**

```typescript
wb.setConditionalFormat("Sheet1", "C2:C50", [{
    ruleType: "dataBar",
    barColor: "#638EC6",
    showValue: true,
}]);
```

**Contains text:**

```typescript
wb.setConditionalFormat("Sheet1", "A1:A100", [{
    ruleType: "containsText",
    text: "urgent",
    format: {
        font: { bold: true, color: "#FF0000" },
    },
}]);
```

---

## Tables

Tables are structured data ranges with headers, styling, and optional auto-filter. Tables are stored as separate OOXML parts (`xl/tables/tableN.xml`) with full relationship and content-type wiring.

### `add_table(sheet, config)` / `addTable(sheet, config)`

Create a table on a sheet. The table name must be unique across the entire workbook. Returns an error if the name is already taken, the configuration is invalid, or the sheet does not exist.

Table names and display names follow Excel rules: 1 to 255 characters, starting with a letter, underscore, or backslash and continuing with letters, digits, periods, or underscores. Names that read as A1 or R1C1 cell references (such as `A1` or `R1C1`) are rejected. An empty display name falls back to the table name. Uniqueness is case-insensitive and covers table names, display names, and defined names. A clash with another table returns `TableAlreadyExists`; an invalid name or a clash with a defined name returns `InvalidArgument`.

When any column sets `totals_row_function` or `totals_row_label`, the table gets a totals row. The `range` must then include the totals row as its last row, after the header and at least one data row. The auto-filter covers the range without the totals row, and `add_table` writes each label, or a `SUBTOTAL` formula for each function, into the totals row cells. Supported functions are `sum`, `min`, `max`, `average`, `count`, `countNums`, `stdDev`, `var`, and `none`; any other value returns `InvalidArgument`.

Calculated column formulas (`calculatedColumnFormula`) and custom totals row formulas (`totalsRowFormula`) in existing files are preserved on round trip, but they cannot yet be set through `TableConfig`.

**Rust:**

```rust
use sheetkit::table::{TableConfig, TableColumn};

let config = TableConfig {
    name: "Sales".to_string(),
    display_name: "Sales".to_string(),
    range: "A1:C10".to_string(),
    columns: vec![
        TableColumn { name: "Product".to_string(), totals_row_function: None, totals_row_label: None },
        TableColumn { name: "Quantity".to_string(), totals_row_function: None, totals_row_label: None },
        TableColumn { name: "Price".to_string(), totals_row_function: None, totals_row_label: None },
    ],
    show_header_row: true,
    style_name: Some("TableStyleMedium2".to_string()),
    auto_filter: true,
    ..TableConfig::default()
};
wb.add_table("Sheet1", &config)?;
```

**TypeScript:**

```typescript
wb.addTable("Sheet1", {
    name: "Sales",
    displayName: "Sales",
    range: "A1:C10",
    columns: [
        { name: "Product" },
        { name: "Quantity" },
        { name: "Price" },
    ],
    showHeaderRow: true,
    styleName: "TableStyleMedium2",
    autoFilter: true,
});
```

### `get_tables(sheet)` / `getTables(sheet)`

List all tables on a sheet. Returns metadata for each table.

**Rust:**

```rust
let tables = wb.get_tables("Sheet1")?;
for t in &tables {
    println!("{}: {} ({})", t.name, t.range, t.columns.join(", "));
}
```

**TypeScript:**

```typescript
const tables = wb.getTables("Sheet1");
for (const t of tables) {
    console.log(`${t.name}: ${t.range}`);
}
```

### `delete_table(sheet, name)` / `deleteTable(sheet, name)`

Remove a table from a sheet by name. Returns an error if the table is not found on the specified sheet.

**Rust:**

```rust
wb.delete_table("Sheet1", "Sales")?;
```

**TypeScript:**

```typescript
wb.deleteTable("Sheet1", "Sales");
```

### TableConfig

| Field | Rust Type | TS Type | Description |
| --- | --- | --- | --- |
| `name` | `String` | `string` | Internal table name (must be unique in workbook) |
| `display_name` | `String` | `string` | Display name shown in the UI |
| `range` | `String` | `string` | Cell range (e.g. "A1:D10") |
| `columns` | `Vec<TableColumn>` | `TableColumn[]` | Column definitions |
| `show_header_row` | `bool` | `boolean?` | Show header row (default: true) |
| `style_name` | `Option<String>` | `string?` | Table style (e.g. "TableStyleMedium2") |
| `auto_filter` | `bool` | `boolean?` | Enable auto-filter (default: true) |
| `show_first_column` | `bool` | `boolean?` | Highlight first column (default: false) |
| `show_last_column` | `bool` | `boolean?` | Highlight last column (default: false) |
| `show_row_stripes` | `bool` | `boolean?` | Show row stripes (default: true) |
| `show_column_stripes` | `bool` | `boolean?` | Show column stripes (default: false) |

### TableColumn

| Field | Rust Type | TS Type | Description |
| --- | --- | --- | --- |
| `name` | `String` | `string` | Column header name |
| `totals_row_function` | `Option<String>` | `string?` | Totals row function (e.g. "sum", "count", "average") |
| `totals_row_label` | `Option<String>` | `string?` | Totals row label (for the first column) |

### TableInfo (returned by `get_tables`)

| Field | Rust Type | TS Type | Description |
| --- | --- | --- | --- |
| `name` | `String` | `string` | Table name |
| `display_name` | `String` | `string` | Display name |
| `range` | `String` | `string` | Cell range |
| `show_header_row` | `bool` | `boolean` | Whether header row is shown |
| `auto_filter` | `bool` | `boolean` | Whether auto-filter is enabled |
| `columns` | `Vec<String>` | `string[]` | Column header names |
| `style_name` | `Option<String>` | `string \| null` | Table style name |

> Note: Table names must be unique across the entire workbook, not just within a single sheet. When a sheet is deleted, all tables on that sheet are removed automatically.

---

## Data Conversion Utilities (Node.js only)

These convenience methods convert between sheet data and common formats. They are available only in the TypeScript/Node.js bindings.

### `toJSON(sheet, options?)`

Convert a sheet to an array of objects. Each object maps column headers (from the first row) to cell values.

```typescript
const wb = await Workbook.open("data.xlsx");
const records = wb.toJSON("Sheet1");
// [{ Name: "Alice", Age: 30, City: "Seoul" }, ...]

// With options
const records2 = wb.toJSON("Sheet1", { header: ["name", "age", "city"] });
```

### `toCSV(sheet, options?)`

Convert a sheet to a CSV string. Values are quoted as needed and separated by commas.

Every record spans columns 1 through the last used column, with an empty field for each column that has no value, so every value stays under its header. The output matches the Rust `serialize_csv` and the CLI byte for byte.

On an untrusted workbook the CSV is limited to 64 MiB (`MAX_CSV_OUTPUT_BYTES`), and a larger `limits.maxOutputBytes` is capped at that value. A trusted workbook has no default CSV limit and honors any `maxOutputBytes` you pass. In Rust, `serialize_csv` and `serialize_csv_with_policy` keep the 64 MiB limit, and `serialize_csv_with_limit(rows, policy, limit)` takes the limit as an argument; pass `u64::MAX` for trusted data.

```typescript
const csv = wb.toCSV("Sheet1");
// "Name,Age,City\nAlice,30,Seoul\n..."

// With a custom delimiter
const tsv = wb.toCSV("Sheet1", { delimiter: "\t" });
```

### `toHTML(sheet, options?)`

Convert a sheet to an HTML `<table>` string. All text content is XSS-safe (HTML-escaped).

Each row keeps its values in their columns. In the default sparse mode, one empty `<td>` (with `colspan` when it covers more than one column) fills each gap, so the size of the output tracks the occupied cells. `limits.maxOutputBytes` is checked before each cell is added.

Without `limits.maxOutputBytes`, the HTML is limited to 512 MiB on an untrusted workbook and is unlimited on a trusted one.

```typescript
const html = wb.toHTML("Sheet1");
// "<table><tr><td>Name</td>..."

// With CSS class
const html2 = wb.toHTML("Sheet1", { className: "data-table" });
```

### `fromJSON(sheet, data, options?)`

Write an array of objects to a sheet. By default, object keys supply the header row and property values fill the data rows. Property values accept `CellValueInput` (including `DateValueInput` with optional `iso?: string | null` and `FormulaValueInput`); see [DateValue (TypeScript)](./cell.md#datevalue-typescript).

```typescript
const wb = new Workbook();
wb.fromJSON("Sheet1", [
    { Name: "Alice", Age: 30, City: "Seoul" },
    { Name: "Bob", Age: 25, City: "Busan" },
]);
await wb.save("output.xlsx");

// With options
wb.fromJSON("Sheet1", data, { startCell: "B2", header: false });
```

> **Security:** a `{ type: "formula", formula }` object in the data becomes a live formula, and `JSON.parse` output can contain such objects. A sender can plant DDE, `WEBSERVICE`, or `HYPERLINK` formulas with a harmless-looking cached result. For JSON from untrusted sources pass `formulas: "reject"` (throw a `TypeError` before anything is written) or `formulas: "text"` (store the formula source as a plain string). Plain strings such as `"=1+1"` are always stored as text. `setCellValue`, `setCellValues`, `setRowValues`, and `setSheetData` also write formula objects as formulas, so validate untrusted values before passing them.

### Conversion Options

`ToJSONOptions`, `ToCSVOptions`, and `ToHTMLOptions` also accept the traversal options `mode` and `limits`.

**ToJSONOptions:**

| Field | Type | Default | Description |
| --- | --- | --- | --- |
| `header` | `boolean \| string[]` | `true` | `true` uses the first row as keys; `false` uses column letters and treats every row as data; an array supplies the keys and treats every row as data |

**ToCSVOptions:**

| Field | Type | Default | Description |
| --- | --- | --- | --- |
| `delimiter` | `string` | `","` | Field delimiter |
| `quote` | `string` | `"\""` | Quote character |
| `lineEnding` | `string` | `"\n"` | Line ending |
| `formulaPolicy` | `'spreadsheet-safe' \| 'raw-exchange'` | `'spreadsheet-safe'` | Neutralize formula-capable text by default and quote fields containing `,`, `;`, or TAB whatever the delimiter, so a spreadsheet that splits on another list separator still sees one field; raw exchange requires an explicit opt-in |
| `limits` | `TraversalLimits?` | the workbook's defaults | Bounds traversal and returned UTF-8 output bytes. Fields you omit follow the workbook's [trust level](../guide/trust-levels.md). |

**ToHTMLOptions:**

| Field | Type | Default | Description |
| --- | --- | --- | --- |
| `className` | `string?` | `undefined` | CSS class for the `<table>` element |

**FromJSONOptions:**

| Field | Type | Default | Description |
| --- | --- | --- | --- |
| `startCell` | `string` | `"A1"` | Top-left cell to start writing |
| `header` | `boolean \| string[]` | `true` | `true` writes the object keys as the header row; `false` writes data rows only; an array sets the header names and column order, and a row key not in it throws a `TypeError` |
| `limits` | `FromJsonLimits?` | finite secure defaults | Bounds rows, columns, cells, and retained bytes for one import |
| `formulas` | `'allow' \| 'reject' \| 'text'` | `'allow'` | Treatment of formula objects: write live formulas, throw, or store the formula source as text |

---
