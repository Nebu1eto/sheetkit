Data features
=============

Work with visual elements, cell rules, tables, annotations, and format
conversions on worksheets.


Charts
------

Add charts to worksheets to visualize cell ranges. Each chart anchors between a
top-left cell and a bottom-right cell.

SheetKit supports 57 chart types. In TypeScript, `chartType` strings are
matched case-insensitively. Use the canonical strings `"scatterLine"`,
`"surface3D"`, and `"surfaceWireframe3D"` (the aliases `"scatterStraight"`,
`"surfaceTop"`, and `"surfaceTopWireframe"` are also accepted).

See [Charts](../api-reference/chart.md) for the full list of 57 chart types
along with `ChartConfig`, `ChartSeries`, and `View3DConfig` fields.

### Rust

~~~~ rust
use sheetkit::{CellValue, ChartConfig, ChartSeries, ChartType, Workbook};

let mut wb = Workbook::new();

// Populate category and revenue data
let quarters = [("Q1", 1500.0), ("Q2", 2100.0), ("Q3", 1850.0), ("Q4", 2400.0)];
for (idx, (quarter, revenue)) in quarters.iter().enumerate() {
    let row = idx + 1;
    wb.set_cell_value("Sheet1", &format!("A{row}"), CellValue::String((*quarter).into()))?;
    wb.set_cell_value("Sheet1", &format!("B{row}"), CellValue::Number(*revenue))?;
}

// Anchor a column chart from D1 to K15
wb.add_chart(
    "Sheet1",
    "D1",
    "K15",
    &ChartConfig {
        chart_type: ChartType::Col,
        title: Some("Quarterly Revenue".into()),
        series: vec![ChartSeries {
            name: "Revenue".into(),
            categories: "Sheet1!$A$1:$A$4".into(),
            values: "Sheet1!$B$1:$B$4".into(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: true,
        view_3d: None,
    },
)?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

const quarters: Array<[string, number]> = [
    ['Q1', 1500],
    ['Q2', 2100],
    ['Q3', 1850],
    ['Q4', 2400],
];
for (const [idx, [quarter, revenue]] of quarters.entries()) {
    const row = idx + 1;
    wb.setCellValue('Sheet1', `A${row}`, quarter);
    wb.setCellValue('Sheet1', `B${row}`, revenue);
}

wb.addChart('Sheet1', 'D1', 'K15', {
    chartType: 'col',
    title: 'Quarterly Revenue',
    series: [
        {
            name: 'Revenue',
            categories: 'Sheet1!$A$1:$A$4',
            values: 'Sheet1!$B$1:$B$4',
        },
    ],
    showLegend: true,
});
~~~~


Images
------

Embed images into worksheets at a target cell with explicit pixel dimensions.
SheetKit supports 11 formats: PNG, JPEG, GIF, BMP, ICO, TIFF, SVG, EMF, EMZ,
WMF, and WMZ. In TypeScript, format strings are case-insensitive and also
accept `"jpg"` and `"tif"`.

See [Images](../api-reference/image.md) for `ImageConfig`, `PictureInfo`, and
untrusted-workbook copy limits.

### Rust

~~~~ rust
use sheetkit::{ImageConfig, ImageFormat, Workbook};

let mut wb = Workbook::new();

let image_bytes = std::fs::read("logo.png")?;

wb.add_image(
    "Sheet1",
    &ImageConfig {
        data: image_bytes,
        format: ImageFormat::Png,
        from_cell: "B2".into(),
        width_px: 200,
        height_px: 100,
    },
)?;

let pictures = wb.get_pictures("Sheet1", "B2")?;
wb.delete_picture("Sheet1", "B2")?;
~~~~

### TypeScript

~~~~ typescript
import { readFileSync } from 'node:fs';
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
const imageData = readFileSync('logo.png');

wb.addImage('Sheet1', {
    data: imageData,
    format: 'png',
    fromCell: 'B2',
    widthPx: 200,
    heightPx: 100,
});

const pictures = wb.getPictures('Sheet1', 'B2');
wb.deletePicture('Sheet1', 'B2');
~~~~


Shapes, slicers, form controls, and sparklines
----------------------------------------------

Add drawing shapes, table slicers, interactive form controls, and in-cell
sparklines to worksheets.

### Shapes

Insert preset geometry shapes anchored between a top-left cell and a
bottom-right cell. Shapes accept optional display text, hex
fill and line colors (`"4472C4"` or `"#4472C4"`), and line width in points.

See [Shapes](../api-reference/shape.md) for all supported preset shape types
and `ShapeConfig` options.

#### Rust

~~~~ rust
use sheetkit::{ShapeConfig, ShapeType, Workbook};

let mut wb = Workbook::new();

wb.add_shape(
    "Sheet1",
    &ShapeConfig {
        shape_type: ShapeType::RoundRect,
        from_cell: "B2".into(),
        to_cell: "F10".into(),
        text: Some("Status: On Track".into()),
        fill_color: Some("4472C4".into()),
        line_color: Some("2F528F".into()),
        line_width: Some(1.5),
    },
)?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.addShape('Sheet1', {
    shapeType: 'roundRect',
    fromCell: 'B2',
    toCell: 'F10',
    text: 'Status: On Track',
    fillColor: '4472C4',
    lineColor: '2F528F',
    lineWidth: 1.5,
});
~~~~

### Slicers

Add interactive filter controls targeting a table column (Excel 2010 and
later). Each slicer connects to an existing table by name and filters values in
the specified column. Delete the slicer before you delete its table.

See [Slicers](../api-reference/slicer.md) for `SlicerConfig`, `SlicerInfo`, and
built-in slicer style names.

#### Rust

~~~~ rust
use sheetkit::{SlicerConfig, Workbook};

let mut wb = Workbook::new();
// Assumes table "Table1" with a "Status" column exists on "Sheet1"

wb.add_slicer(
    "Sheet1",
    &SlicerConfig {
        name: "StatusFilter".into(),
        cell: "F1".into(),
        table_name: "Table1".into(),
        column_name: "Status".into(),
        caption: Some("Status".into()),
        style: Some("SlicerStyleLight1".into()),
        width: Some(200),
        height: Some(200),
        show_caption: Some(true),
        column_count: None,
    },
)?;

let slicers = wb.get_slicers("Sheet1")?;
wb.delete_slicer("Sheet1", "StatusFilter")?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
// Assumes table "Table1" with a "Status" column exists on "Sheet1"

wb.addSlicer('Sheet1', {
    name: 'StatusFilter',
    cell: 'F1',
    tableName: 'Table1',
    columnName: 'Status',
    caption: 'Status',
    style: 'SlicerStyleLight1',
    width: 200,
    height: 200,
    showCaption: true,
});

const slicers = wb.getSlicers('Sheet1');
wb.deleteSlicer('Sheet1', 'StatusFilter');
~~~~

### Form controls

Insert classic Excel form controls (`button`, `checkbox`, `optionButton`,
`spinButton`, `scrollBar`, `groupBox`, and `label`) backed by worksheet control
metadata and a VML fallback. Check boxes, option buttons, spin buttons, and
scroll bars can bind their state or numeric value to a worksheet cell with
`cell_link` / `cellLink`.

See [Form Controls](../api-reference/form-control.md) for all control types,
aliases, `FormControlConfig`, and `FormControlInfo`.

#### Rust

~~~~ rust
use sheetkit::{FormControlConfig, Workbook};

let mut wb = Workbook::new();

let mut checkbox = FormControlConfig::checkbox("B4", "Enable Feature");
checkbox.cell_link = Some("$D$4".into());
checkbox.checked = Some(true);
wb.add_form_control("Sheet1", checkbox)?;

let controls = wb.get_form_controls("Sheet1")?;
wb.delete_form_control("Sheet1", 0)?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.addFormControl('Sheet1', {
    controlType: 'checkbox',
    cell: 'B4',
    text: 'Enable Feature',
    cellLink: '$D$4',
    checked: true,
});

const controls = wb.getFormControls('Sheet1');
wb.deleteFormControl('Sheet1', 0);
~~~~

### Sparklines

Render mini-charts inside individual cells. SheetKit supports three sparkline
types (`"line"`, `"column"`, and `"stacked"` for win/loss) along with Excel
style presets `0` through `35`.

#### Rust

~~~~ rust
use sheetkit::{CellValue, SparklineConfig, SparklineType, Workbook};

let mut wb = Workbook::new();

for i in 1..=10 {
    wb.set_cell_value("Sheet1", &format!("A{i}"), CellValue::from(i as f64 * 1.5))?;
}

let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
config.sparkline_type = SparklineType::Column;
config.high_point = true;
config.low_point = true;
config.style = Some(5);

wb.add_sparkline("Sheet1", &config)?;

let sparklines = wb.get_sparklines("Sheet1")?;
wb.remove_sparkline("Sheet1", "B1")?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

for (let i = 1; i <= 10; i++) {
    wb.setCellValue('Sheet1', `A${i}`, i * 1.5);
}

wb.addSparkline('Sheet1', {
    dataRange: 'Sheet1!A1:A10',
    location: 'B1',
    sparklineType: 'column',
    highPoint: true,
    lowPoint: true,
    style: 5,
});

const sparklines = wb.getSparklines('Sheet1');
wb.removeSparkline('Sheet1', 'B1');
~~~~

The `SparklineConfig` options map between Rust and TypeScript as shown below.

| Field (Rust / TS)                    | Rust Type       | TS Type    | Description                                                                |
| ------------------------------------ | --------------- | ---------- | -------------------------------------------------------------------------- |
| `data_range` / `dataRange`           | `String`        | `string`   | Source data range (for example, `"Sheet1!A1:A10"` or `"'My Data'!A1:A10"`) |
| `location`                           | `String`        | `string`   | Single target cell where the sparkline renders                             |
| `sparkline_type` / `sparklineType`   | `SparklineType` | `string?`  | `"line"`, `"column"`, or `"stacked"` (win/loss)                            |
| `markers`                            | `bool`          | `boolean?` | Show data markers on line sparklines                                       |
| `high_point` / `highPoint`           | `bool`          | `boolean?` | Highlight the highest value                                                |
| `low_point` / `lowPoint`             | `bool`          | `boolean?` | Highlight the lowest value                                                 |
| `first_point` / `firstPoint`         | `bool`          | `boolean?` | Highlight the first point                                                  |
| `last_point` / `lastPoint`           | `bool`          | `boolean?` | Highlight the last point                                                   |
| `negative_points` / `negativePoints` | `bool`          | `boolean?` | Highlight negative values                                                  |
| `show_axis` / `showAxis`             | `bool`          | `boolean?` | Show the horizontal axis                                                   |
| `line_weight` / `lineWeight`         | `Option<f64>`   | `number?`  | Line weight in points                                                      |
| `style`                              | `Option<u32>`   | `number?`  | Built-in style preset (`0` to `35`), which sets the colors                 |

See [Sparklines](../api-reference/advanced.md#sparklines) in the API reference
for validation rules and additional examples.


Data validation
---------------

Add data validation rules to restrict or guide what values users can enter in a
cell range.

### Validation types

The table below lists all eight validation types supported by SheetKit.

| Rust Variant                 | TS String      | Description                       |
| ---------------------------- | -------------- | --------------------------------- |
| `ValidationType::None`       | `"none"`       | No constraint (input prompt only) |
| `ValidationType::Whole`      | `"whole"`      | Whole number constraint           |
| `ValidationType::Decimal`    | `"decimal"`    | Decimal number constraint         |
| `ValidationType::List`       | `"list"`       | Dropdown list                     |
| `ValidationType::Date`       | `"date"`       | Date constraint                   |
| `ValidationType::Time`       | `"time"`       | Time constraint                   |
| `ValidationType::TextLength` | `"textLength"` | Text length constraint            |
| `ValidationType::Custom`     | `"custom"`     | Custom formula constraint         |

### Operators and error styles

Set `sqref` to the target cell range reference (such as `"C2:C100"` or the whole
column `"C:C"`). Rules
with any validation type other than `none` require `formula1`. Rules that use
the `between` or `notBetween` operator also require `formula2`.

 -  **Comparison operators**: `Between`, `NotBetween`, `Equal`, `NotEqual`,
    `LessThan`, `LessThanOrEqual`, `GreaterThan`, and `GreaterThanOrEqual`.
    TypeScript accepts case-insensitive strings on input and returns camelCase
    strings (`"between"`, `"notBetween"`, `"lessThan"`, and so on) on output.
 -  **Error styles**: `Stop`, `Warning`, and `Information` (`"stop"`,
    `"warning"`, and `"information"` in TypeScript) control the severity of the
    alert dialog shown on invalid input.

### Rust

~~~~ rust
use sheetkit::{DataValidationConfig, ErrorStyle, ValidationType, Workbook};

let mut wb = Workbook::new();

// Dropdown list validation
wb.add_data_validation(
    "Sheet1",
    &DataValidationConfig {
        sqref: "C2:C100".into(),
        validation_type: ValidationType::List,
        operator: None,
        formula1: Some("\"Achieved,Not Achieved,In Progress\"".into()),
        formula2: None,
        allow_blank: true,
        show_input_message: true,
        prompt_title: Some("Select Status".into()),
        prompt_message: Some("Choose from the dropdown".into()),
        show_error_message: true,
        error_style: Some(ErrorStyle::Stop),
        error_title: Some("Invalid".into()),
        error_message: Some("Select a value from the list".into()),
    },
)?;

let validations = wb.get_data_validations("Sheet1")?;
wb.remove_data_validation("Sheet1", "C2:C100")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Dropdown list validation
wb.addDataValidation('Sheet1', {
    sqref: 'C2:C100',
    validationType: 'list',
    formula1: '"Achieved,Not Achieved,In Progress"',
    allowBlank: true,
    showInputMessage: true,
    promptTitle: 'Select Status',
    promptMessage: 'Choose from the dropdown',
    showErrorMessage: true,
    errorStyle: 'stop',
    errorTitle: 'Invalid',
    errorMessage: 'Select a value from the list',
});

const validations = wb.getDataValidations('Sheet1');
wb.removeDataValidation('Sheet1', 'C2:C100');
~~~~

See [Data Validation](../api-reference/data-features.md#data-validation) for
full operator and configuration details.


Conditional formatting
----------------------

Change cell appearance dynamically based on cell values or formulas. SheetKit
supports 17 rule types, including value comparisons, color scales, data bars,
top/bottom N, averages, duplicates, blanks, errors, and text matching.

The target range string can list several cells and ranges separated by spaces,
and can include whole columns (`A:C`) and whole rows (`2:5`). SheetKit expands
whole-column and whole-row references the way Excel stores them, so `A:A` reads
back from `get_conditional_formats` / `getConditionalFormats` as `A1:A1048576`.

### Rust

~~~~ rust
use sheetkit::{
    CfOperator, CfValueType, ConditionalFormatRule, ConditionalFormatType,
    ConditionalStyle, FillStyle, FontStyle, PatternType, StyleColor, Workbook,
};

let mut wb = Workbook::new();

// Highlight cells greater than 100
let cell_is_rules = vec![ConditionalFormatRule {
    rule_type: ConditionalFormatType::CellIs {
        operator: CfOperator::GreaterThan,
        formula: "100".into(),
        formula2: None,
    },
    format: Some(ConditionalStyle {
        font: Some(FontStyle {
            color: Some(StyleColor::Rgb("#FF0000".into())),
            ..Default::default()
        }),
        fill: Some(FillStyle {
            pattern: PatternType::Solid,
            fg_color: Some(StyleColor::Rgb("#FFCCCC".into())),
            bg_color: None,
            gradient: None,
        }),
        border: None,
        num_fmt: None,
    }),
    priority: Some(1),
    stop_if_true: false,
}];
wb.set_conditional_format("Sheet1", "A1:A100", &cell_is_rules)?;

// Data bar
let data_bar_rules = vec![ConditionalFormatRule {
    rule_type: ConditionalFormatType::DataBar {
        min_type: CfValueType::Min,
        min_value: None,
        max_type: CfValueType::Max,
        max_value: None,
        color: "#638EC6".into(),
        show_value: true,
    },
    format: None,
    priority: None,
    stop_if_true: false,
}];
wb.set_conditional_format("Sheet1", "C2:C50", &data_bar_rules)?;

let formats = wb.get_conditional_formats("Sheet1")?;
wb.delete_conditional_format("Sheet1", "A1:A100")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Highlight cells greater than 100
wb.setConditionalFormat('Sheet1', 'A1:A100', [
    {
        ruleType: 'cellIs',
        operator: 'greaterThan',
        formula: '100',
        format: {
            font: { color: '#FF0000' },
            fill: { pattern: 'solid', fgColor: '#FFCCCC' },
        },
        priority: 1,
    },
]);

// Color scale (green to red)
wb.setConditionalFormat('Sheet1', 'B2:B50', [
    {
        ruleType: 'colorScale',
        minType: 'min',
        minColor: '#63BE7B',
        maxType: 'max',
        maxColor: '#F8696B',
    },
]);

// Data bar
wb.setConditionalFormat('Sheet1', 'C2:C50', [
    {
        ruleType: 'dataBar',
        barColor: '#638EC6',
        showValue: true,
    },
]);

const formats = wb.getConditionalFormats('Sheet1');
wb.deleteConditionalFormat('Sheet1', 'A1:A100');
~~~~

See
[Conditional Formatting](../api-reference/data-features.md#conditional-formatting)
for all 17 rule types and options.


Merge cells
-----------

Merge a rectangular range of cells into a single visual cell. Excel displays
the value of the top-left cell across the merged area.

### Rust

~~~~ rust
use sheetkit::{CellValue, Workbook};

let mut wb = Workbook::new();

wb.set_cell_value("Sheet1", "A1", CellValue::from("Report Header"))?;
wb.merge_cells("Sheet1", "A1", "C1")?;

let merged = wb.get_merge_cells("Sheet1")?;
wb.unmerge_cell("Sheet1", "A1:C1")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.setCellValue('Sheet1', 'A1', 'Report Header');
wb.mergeCells('Sheet1', 'A1', 'C1');

const merged: string[] = wb.getMergeCells('Sheet1');
wb.unmergeCell('Sheet1', 'A1:C1');
~~~~

See [Merge Cells](../api-reference/data-features.md#merge-cells) for full
details.


Hyperlinks
----------

Attach hyperlinks to cells using external URLs, internal sheet references, or
email addresses.

Cell references accept any A1 spelling, such as `b2` or `$B$2`. SheetKit stores
them in canonical form (`B2`), so setting a link on `b2` replaces an existing
link on `B2`. See [Hyperlinks](../api-reference/data-features.md#hyperlinks)
for target and text length limits and URI scheme allowlists.

### Rust

~~~~ rust
use sheetkit::{HyperlinkType, Workbook};

let mut wb = Workbook::new();

// External URL
wb.set_cell_hyperlink(
    "Sheet1",
    "A1",
    HyperlinkType::External("https://example.com".into()),
    Some("Example"),
    Some("Visit example.com"),
)?;

// Internal sheet reference
wb.set_cell_hyperlink(
    "Sheet1",
    "A2",
    HyperlinkType::Internal("Sheet2!A1".into()),
    None,
    None,
)?;

// Email address
wb.set_cell_hyperlink(
    "Sheet1",
    "A3",
    HyperlinkType::Email("mailto:user@example.com".into()),
    None,
    None,
)?;

let info = wb.get_cell_hyperlink("Sheet1", "A1")?;
wb.delete_cell_hyperlink("Sheet1", "A1")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// External URL
wb.setCellHyperlink('Sheet1', 'A1', {
    linkType: 'external',
    target: 'https://example.com',
    display: 'Example',
    tooltip: 'Visit example.com',
});

// Internal sheet reference
wb.setCellHyperlink('Sheet1', 'A2', {
    linkType: 'internal',
    target: 'Sheet2!A1',
});

// Email address
wb.setCellHyperlink('Sheet1', 'A3', {
    linkType: 'email',
    target: 'mailto:user@example.com',
});

const info = wb.getCellHyperlink('Sheet1', 'A1');
wb.deleteCellHyperlink('Sheet1', 'A1');
~~~~


Tables
------

Define structured data ranges with column headers, table styles, optional
totals rows, and optional auto-filter. Tables are stored as separate OOXML
parts and round-trip across save and open. Table names must be unique across
the entire workbook.

### Rust

~~~~ rust
use sheetkit::table::{TableColumn, TableConfig};
use sheetkit::Workbook;

let mut wb = Workbook::new();

let config = TableConfig {
    name: "EmployeeList".to_string(),
    display_name: "EmployeeList".to_string(),
    range: "A1:C5".to_string(),
    columns: vec![
        TableColumn { name: "Name".to_string(), totals_row_function: None, totals_row_label: None },
        TableColumn { name: "Department".to_string(), totals_row_function: None, totals_row_label: None },
        TableColumn { name: "Salary".to_string(), totals_row_function: None, totals_row_label: None },
    ],
    style_name: Some("TableStyleMedium2".to_string()),
    ..TableConfig::default()
};
wb.add_table("Sheet1", &config)?;

let tables = wb.get_tables("Sheet1")?;
wb.delete_table("Sheet1", "EmployeeList")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.addTable('Sheet1', {
    name: 'EmployeeList',
    displayName: 'EmployeeList',
    range: 'A1:C5',
    columns: [
        { name: 'Name' },
        { name: 'Department' },
        { name: 'Salary' },
    ],
    styleName: 'TableStyleMedium2',
});

const tables = wb.getTables('Sheet1');
wb.deleteTable('Sheet1', 'EmployeeList');
~~~~

See [Tables](../api-reference/data-features.md#tables) for all `TableConfig`,
`TableColumn`, and `TableInfo` fields.


Auto-filter
-----------

Add or remove auto-filter dropdown controls on a cell range. The first row in
the range becomes the filter header.

### Rust

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();

wb.set_auto_filter("Sheet1", "A1:D100")?;
wb.remove_auto_filter("Sheet1")?;
~~~~

### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.setAutoFilter('Sheet1', 'A1:D100');
wb.removeAutoFilter('Sheet1');
~~~~

See [Auto-Filter](../api-reference/data-features.md#auto-filter) for API
details.


Comments and threaded comments
------------------------------

SheetKit supports both legacy cell comments (notes) and Excel 2019+ threaded
comments. The two formats are stored in separate OOXML parts and can coexist on
a sheet.

### Legacy comments

Attach plain-text notes to individual cells. SheetKit creates and cleans up the
required VML legacy drawing parts automatically so comments render as pop-up
notes in Excel.

#### Rust

~~~~ rust
use sheetkit::{CommentConfig, Workbook};

let mut wb = Workbook::new();

wb.add_comment(
    "Sheet1",
    &CommentConfig {
        cell: "A1".into(),
        author: "Admin".into(),
        text: "This cell contains the project name.".into(),
    },
)?;

let comments: Vec<CommentConfig> = wb.get_comments("Sheet1")?;
wb.remove_comment("Sheet1", "A1")?;
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.addComment('Sheet1', {
    cell: 'A1',
    author: 'Admin',
    text: 'This cell contains the project name.',
});

const comments = wb.getComments('Sheet1');
wb.removeComment('Sheet1', 'A1');
~~~~

See [Comments](../api-reference/data-features.md#comments) for VML details and
untrusted-workbook limits.

### Threaded comments

Threaded comments (Excel 2019+) support conversation threads, replies, author
tracking through a shared `Person` list, and resolved state. Persons stay in the
file after their comments are deleted; see
[Known Limitations](./known-limitations.md#persons-stay-in-the-file-after-their-comments-are-deleted).
Each `ThreadedCommentData` entry includes `id`, `cellRef` (`cell_ref` in Rust),
`text`, `author`, `personId` (`person_id`), `dateTime` (`date_time`),
`parentId` (`parent_id`), and `done`. Threaded comments round-trip across save
and open.

#### Rust

~~~~ rust
use sheetkit::{PersonInput, ThreadedCommentInput, Workbook};

let mut wb = Workbook::new();

// Adding a comment registers the author in the person list automatically
let comment_id = wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Alice".into(),
        text: "Verify this total.".into(),
        parent_id: None,
    },
)?;

// Reply to the thread
wb.add_threaded_comment(
    "Sheet1",
    "A1",
    &ThreadedCommentInput {
        author: "Bob".into(),
        text: "Confirmed against the ledger.".into(),
        parent_id: Some(comment_id.clone()),
    },
)?;

// Mark the thread as resolved
wb.resolve_threaded_comment("Sheet1", &comment_id, true)?;

let comments = wb.get_threaded_comments("Sheet1")?;
let cell_comments = wb.get_threaded_comments_by_cell("Sheet1", "A1")?;
wb.delete_threaded_comment("Sheet1", &comment_id)?;

// Manage persons directly
let person_id = wb.add_person(&PersonInput {
    display_name: "Alice".into(),
    user_id: Some("alice@example.com".into()),
    provider_id: Some("ADAL".into()),
});
let persons = wb.get_persons();
~~~~

#### TypeScript

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Adding a comment registers the author in the person list automatically
const commentId = wb.addThreadedComment('Sheet1', 'A1', {
    author: 'Alice',
    text: 'Verify this total.',
});

// Reply to the thread
wb.addThreadedComment('Sheet1', 'A1', {
    author: 'Bob',
    text: 'Confirmed against the ledger.',
    parentId: commentId,
});

// Mark the thread as resolved
wb.resolveThreadedComment('Sheet1', commentId, true);

const comments = wb.getThreadedComments('Sheet1');
const cellComments = wb.getThreadedCommentsByCell('Sheet1', 'A1');
wb.deleteThreadedComment('Sheet1', commentId);

// Manage persons directly
const personId = wb.addPerson({
    displayName: 'Alice',
    userId: 'alice@example.com',
    providerId: 'ADAL',
});
const persons = wb.getPersons();
~~~~

See [Threaded Comments](../api-reference/advanced.md#threaded-comments) for
complete type definitions.


Data conversion utilities (Node.js only)
----------------------------------------

Convert between worksheet data and JSON, CSV, or HTML formats in the
TypeScript/Node.js bindings.

### JSON conversion

Read a sheet into an array of row objects with `toJSON`, or populate a sheet
from objects with `fromJSON`. A blank header cell gives its column letter as
key, and repeated headers get the suffix `_2`, `_3`, and so on.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

// Read sheet rows as objects keyed by the header row
const wb = await Workbook.open('data.xlsx');
const records = wb.toJSON('Sheet1');

// Write objects to a sheet
const wb2 = new Workbook();
wb2.fromJSON('Sheet1', [
    { Name: 'Alice', Age: 30, City: 'Seoul' },
    { Name: 'Bob', Age: 25, City: 'Busan' },
]);
await wb2.save('output.xlsx');
~~~~

### CSV export

Export a sheet to CSV with default comma delimiters or pass a custom delimiter
such as `"\t"` for TSV.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('data.xlsx');
const csv = wb.toCSV('Sheet1');
const tsv = wb.toCSV('Sheet1', { delimiter: '\t' });
~~~~

### HTML export

Export a sheet to an HTML `<table>` string with HTML-escaped cell content and
an optional CSS class.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('data.xlsx');
const html = wb.toHTML('Sheet1');
const styledHtml = wb.toHTML('Sheet1', { className: 'data-table' });
~~~~

See
[Data Conversion Utilities](../api-reference/data-features.md#data-conversion-utilities)
for all options, output size limits, CSV formula policies, and `fromJSON`
security controls.
