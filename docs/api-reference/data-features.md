Data features
=============

This reference covers cell merging, hyperlinks, data validation, legacy
comments, auto-filters, conditional formatting, Excel tables, and data
conversion utilities across Rust and TypeScript.

For visual and interactive worksheet elements, see the dedicated references:

 -  [Charts](./chart.md)
 -  [Images](./image.md)
 -  [Shapes](./shape.md)
 -  [Slicers](./slicer.md)
 -  [Form controls](./form-control.md)


Merge cells
-----------

Merge cells combines a rectangular range of cells into a single visual cell.

### `merge_cells(sheet, top_left, bottom_right)` / `mergeCells(sheet, topLeft, bottomRight)`

Merge a range of cells defined by its top-left and bottom-right corners.
Returns an error if the range overlaps an existing merged region.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::open("report.xlsx")?;
wb.merge_cells("Sheet1", "A1", "C3")?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx");
wb.mergeCells("Sheet1", "A1", "C3");
~~~~

### `unmerge_cell(sheet, reference)` / `unmergeCell(sheet, reference)`

Remove a merged cell range. The `reference` argument must match the exact
merged range string (for example, `"A1:C3"`).

**Rust:**

~~~~ rust
wb.unmerge_cell("Sheet1", "A1:C3")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.unmergeCell("Sheet1", "A1:C3");
~~~~

### `get_merge_cells(sheet)` / `getMergeCells(sheet)`

Get all merged cell ranges on a sheet as a list of range strings.

**Rust:**

~~~~ rust
let ranges: Vec<String> = wb.get_merge_cells("Sheet1")?;
// e.g., ["A1:C3", "E5:F6"]
~~~~

**TypeScript:**

~~~~ typescript
const ranges: string[] = wb.getMergeCells("Sheet1");
~~~~


Hyperlinks
----------

Hyperlinks link cells to external URLs, internal sheet references, or email
addresses.

### `set_cell_hyperlink(sheet, cell, link, display, tooltip)` / `setCellHyperlink(sheet, cell, opts, policy?)`

Set a hyperlink on a cell or range.

**Rust:**

~~~~ rust
use sheetkit::hyperlink::HyperlinkType;

// External URL
wb.set_cell_hyperlink(
    "Sheet1",
    "A1",
    HyperlinkType::External("https://example.com".into()),
    Some("Example"),
    Some("Click to visit"),
)?;

// Internal sheet reference
wb.set_cell_hyperlink(
    "Sheet1",
    "B1",
    HyperlinkType::Internal("Sheet2!A1".into()),
    None,
    None,
)?;

// Email
wb.set_cell_hyperlink(
    "Sheet1",
    "C1",
    HyperlinkType::Email("mailto:user@example.com".into()),
    None,
    None,
)?;
~~~~

**TypeScript:**

~~~~ typescript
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
~~~~

Hyperlink inputs follow these rules:

 -  **Cell reference:** `cell` accepts a single cell or a top-left to
    bottom-right range in any A1 spelling, such as `"b2"`, `"$B$2"`, or
    `"$b2:c$3"`. SheetKit stores it in canonical form (`"B2"`, `"B2:C3"`) and
    replaces any existing link on that target, regardless of its prior
    spelling. Reversed corners or invalid syntax return `InvalidCellReference`.
 -  **Length and character limits:** Targets and internal locations must be
    non-empty and at most 2,084 UTF-16 code units, display text at most 2,084,
    and tooltips at most 255 (the limits Office enforces). Email targets must
    start with `mailto:`, and external or email targets must not contain
    control characters (including `TAB`). Other invalid values return
    `InvalidArgument`.
 -  **XML storage:** External and email links are stored in the worksheet
    `.rels` file with `TargetMode="External"`, while internal sheet links use
    only the `location` attribute.

> **Security:** SheetKit writes any URI scheme by default because it cannot
> know your intent. A `file:` URL or UNC path such as `\\host\share\x.xlsx` can
> leak Windows credentials when clicked, and custom schemes (`ms-excel:`,
> `search-ms:`) launch local programs. For untrusted input, enforce a scheme
> allowlist with `HyperlinkPolicy` (Rust) or the `policy` argument (TypeScript)
> to reject unlisted schemes and internal locations pointing to another
> workbook.

Apply an allowlist before or while writing untrusted targets:

**Rust:**

~~~~ rust
use sheetkit::hyperlink::{HyperlinkPolicy, HyperlinkType};

let user_url = "https://example.com/".to_string();
let link = HyperlinkType::External(user_url);
HyperlinkPolicy::web().check(&link)?; // http, https, mailto
wb.set_cell_hyperlink("Sheet1", "A1", link, None, None)?;
~~~~

**TypeScript:**

~~~~ typescript
const userUrl = "https://example.com/";
wb.setCellHyperlink(
    "Sheet1",
    "A1",
    { linkType: "external", target: userUrl },
    { allowedSchemes: ["http", "https", "mailto"] },
);
~~~~

### `set_cell_hyperlinks(sheet, links)` / `setCellHyperlinks(sheet, links, policy?)`

Set several hyperlinks in one call. The result is the same as calling
`set_cell_hyperlink` for each entry in order, but one call costs less when it
replaces many existing links. All entries are validated first; an invalid entry
returns its error and leaves the sheet unchanged.

In Rust, each entry is a tuple of cell, `HyperlinkType`, optional display text,
and optional tooltip. In TypeScript, each entry is a `JsCellHyperlink` object
with `cell` and the fields of
[`JsHyperlinkOptions`](#jshyperlinkoptions-typescript), and `policy` applies to
every entry.

**Rust:**

~~~~ rust
use sheetkit::{HyperlinkType, Workbook};

let mut wb = Workbook::new();
wb.set_cell_hyperlinks(
    "Sheet1",
    &[
        ("A1", HyperlinkType::External("https://example.com".into()), Some("Example"), None),
        ("A2", HyperlinkType::Internal("Sheet1!C5".into()), None, Some("Go to C5")),
    ],
)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setCellHyperlinks("Sheet1", [
  { cell: "A1", linkType: "external", target: "https://example.com", display: "Example" },
  { cell: "A2", linkType: "internal", target: "Sheet1!C5", tooltip: "Go to C5" },
]);
~~~~

### `get_cell_hyperlink(sheet, cell)` / `getCellHyperlink(sheet, cell)`

Get hyperlink information for a cell, or `None` / `null` if no hyperlink
exists. `cell` accepts any A1 spelling, so `"b2"` and `"$B$2"` match a link
stored as `"B2"`. An external link that has a separate location in the file is
returned as `target#location`. The location belongs to the other file, so
renaming sheets and editing rows or columns do not change it. A `mailto:`
prefix in any letter case marks an email link.

**Rust:**

~~~~ rust
if let Some(info) = wb.get_cell_hyperlink("Sheet1", "A1")? {
    // info.link_type, info.display, info.tooltip
}
~~~~

**TypeScript:**

~~~~ typescript
const info = wb.getCellHyperlink("Sheet1", "A1");
if (info) {
    // info.linkType, info.target, info.display, info.tooltip
}
~~~~

### `delete_cell_hyperlink(sheet, cell)` / `deleteCellHyperlink(sheet, cell)`

Remove a hyperlink from a cell. `cell` accepts any A1 spelling, and every link
stored for that cell or range is removed.

**Rust:**

~~~~ rust
wb.delete_cell_hyperlink("Sheet1", "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteCellHyperlink("Sheet1", "A1");
~~~~

### `JsHyperlinkOptions` (TypeScript)

In Rust, pass `HyperlinkType` (`External(String)`, `Internal(String)`, or
`Email(String)`) along with separate `display` and `tooltip` arguments. In
TypeScript, pass a `JsHyperlinkOptions` object with these fields:

| Field (Rust / TS)            | Rust Type                  | TS Type   | Description                                         |
| ---------------------------- | -------------------------- | --------- | --------------------------------------------------- |
| `HyperlinkType` / `linkType` | `HyperlinkType`            | `string`  | Link kind: `"external"`, `"internal"`, or `"email"` |
| — / `target`                 | — (inside `HyperlinkType`) | `string`  | URL, internal sheet reference, or `mailto:` address |
| `display` / `display`        | `Option<&str>`             | `string?` | Optional display text                               |
| `tooltip` / `tooltip`        | `Option<&str>`             | `string?` | Optional tooltip text                               |

### `HyperlinkPolicy` / `JsHyperlinkPolicy`

Use a hyperlink policy to restrict URI schemes on untrusted external or email
links and block cross-workbook internal links:

| Field (Rust / TS)                    | Rust Type     | TS Type    | Description                                                                 |
| ------------------------------------ | ------------- | ---------- | --------------------------------------------------------------------------- |
| `allowed_schemes` / `allowedSchemes` | `Vec<String>` | `string[]` | Allowed URI schemes without trailing `:`, compared ASCII case-insensitively |

### `HyperlinkInfo` / `JsHyperlinkInfo`

Returned by `get_cell_hyperlink` / `getCellHyperlink` when a hyperlink exists
on the cell:

| Field (Rust / TS)        | Rust Type              | TS Type   | Description                                                                                             |
| ------------------------ | ---------------------- | --------- | ------------------------------------------------------------------------------------------------------- |
| `link_type` / `linkType` | `HyperlinkType`        | `string`  | In TS: `"external"`, `"internal"`, or `"email"`; in Rust: `HyperlinkType` variant containing the target |
| — / `target`             | — (inside `link_type`) | `string`  | Target URL, sheet reference, or email address (TS only)                                                 |
| `display` / `display`    | `Option<String>`       | `string?` | Optional display text                                                                                   |
| `tooltip` / `tooltip`    | `Option<String>`       | `string?` | Optional tooltip text                                                                                   |


Data validation
---------------

Data validation restricts the values users can enter into worksheet cells.

### `add_data_validation(sheet, config)` / `addDataValidation(sheet, config)`

Add a validation rule to a cell range.

**Rust:**

~~~~ rust
use sheetkit::validation::*;

// Dropdown list
let list_config = DataValidationConfig {
    sqref: "B2:B100".to_string(),
    validation_type: ValidationType::List,
    operator: None,
    formula1: Some("\"Red,Green,Blue\"".to_string()),
    formula2: None,
    allow_blank: true,
    error_style: Some(ErrorStyle::Stop),
    error_title: Some("Invalid color".to_string()),
    error_message: Some("Select a value from the list.".to_string()),
    prompt_title: Some("Color".to_string()),
    prompt_message: Some("Choose a color.".to_string()),
    show_input_message: true,
    show_error_message: true,
};
wb.add_data_validation("Sheet1", &list_config)?;

// Whole number range
let range_config = DataValidationConfig {
    sqref: "C2:C100".to_string(),
    validation_type: ValidationType::Whole,
    operator: Some(ValidationOperator::Between),
    formula1: Some("1".to_string()),
    formula2: Some("100".to_string()),
    allow_blank: true,
    error_style: Some(ErrorStyle::Stop),
    error_title: None,
    error_message: Some("Enter a number between 1 and 100.".to_string()),
    prompt_title: None,
    prompt_message: None,
    show_input_message: false,
    show_error_message: true,
};
wb.add_data_validation("Sheet1", &range_config)?;
~~~~

**TypeScript:**

~~~~ typescript
// Dropdown list
wb.addDataValidation("Sheet1", {
    sqref: "B2:B100",
    validationType: "list",
    formula1: '"Red,Green,Blue"',
    allowBlank: true,
    errorStyle: "stop",
    errorTitle: "Invalid color",
    errorMessage: "Select a value from the list.",
    promptTitle: "Color",
    promptMessage: "Choose a color.",
    showInputMessage: true,
    showErrorMessage: true,
});

// Whole number range
wb.addDataValidation("Sheet1", {
    sqref: "C2:C100",
    validationType: "whole",
    operator: "between",
    formula1: "1",
    formula2: "100",
    errorMessage: "Enter a number between 1 and 100.",
    showErrorMessage: true,
});
~~~~

Validation rules follow these requirements:

 -  In TypeScript, `validationType` must be one of `none`, `list`, `whole`,
    `decimal`, `date`, `time`, `textLength`, or `custom`. Unknown values of
    `validationType`, `operator`, and `errorStyle` throw.
 -  `sqref` follows the rules of
    [conditional format ranges](#set-conditional-format-sheet-sqref-rules-setconditionalformat-sheet-sqref-rules):
    one or more cells or ranges, including whole columns and rows, which are
    stored as `A1:A1048576` or `A2:XFD5`. Other text returns `InvalidReference`.
 -  For types other than `none`, `formula1` is required.
 -  For `between` and `notBetween` operators, `formula2` is also required.

### `get_data_validations(sheet)` / `getDataValidations(sheet)`

Get all data validation rules configured on a sheet. A comparing rule that names
no operator in the file is returned as `between`.

**Rust:**

~~~~ rust
let validations = wb.get_data_validations("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const validations = wb.getDataValidations("Sheet1");
~~~~

### `remove_data_validation(sheet, sqref)` / `removeDataValidation(sheet, sqref)`

Remove a data validation rule by its `sqref` range, in the form you set or in
the stored form.

**Rust:**

~~~~ rust
wb.remove_data_validation("Sheet1", "B2:B100")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeDataValidation("Sheet1", "B2:B100");
~~~~

### `DataValidationConfig` / `JsDataValidationConfig`

Configure validation constraints, input prompts, and error alerts using these
fields:

| Field (Rust / TS)                         | Rust Type                    | TS Type    | Description                                                 |
| ----------------------------------------- | ---------------------------- | ---------- | ----------------------------------------------------------- |
| `sqref` / `sqref`                         | `String`                     | `string`   | Target cell range (for example, `"B2:B100"`)                |
| `validation_type` / `validationType`      | `ValidationType`             | `string`   | Validation rule type                                        |
| `operator` / `operator`                   | `Option<ValidationOperator>` | `string?`  | Comparison operator (not used for `list`)                   |
| `formula1` / `formula1`                   | `Option<String>`             | `string?`  | Primary formula or constraint value                         |
| `formula2` / `formula2`                   | `Option<String>`             | `string?`  | Secondary formula or value (`between` / `notBetween`)       |
| `allow_blank` / `allowBlank`              | `bool`                       | `boolean?` | Allow empty cells (TS default: `false`)                     |
| `error_style` / `errorStyle`              | `Option<ErrorStyle>`         | `string?`  | Alert dialog style (`"stop"`, `"warning"`, `"information"`) |
| `error_title` / `errorTitle`              | `Option<String>`             | `string?`  | Error dialog title                                          |
| `error_message` / `errorMessage`          | `Option<String>`             | `string?`  | Error dialog message                                        |
| `prompt_title` / `promptTitle`            | `Option<String>`             | `string?`  | Input prompt title                                          |
| `prompt_message` / `promptMessage`        | `Option<String>`             | `string?`  | Input prompt message                                        |
| `show_input_message` / `showInputMessage` | `bool`                       | `boolean?` | Show prompt when cell is selected (TS default: `false`)     |
| `show_error_message` / `showErrorMessage` | `bool`                       | `boolean?` | Show alert on invalid input (TS default: `false`)           |

### Validation types

SheetKit supports eight validation types:

| Rust                         | TypeScript     | Description                         |
| ---------------------------- | -------------- | ----------------------------------- |
| `ValidationType::None`       | `"none"`       | No constraint (prompt/message only) |
| `ValidationType::Whole`      | `"whole"`      | Whole number                        |
| `ValidationType::Decimal`    | `"decimal"`    | Decimal number                      |
| `ValidationType::List`       | `"list"`       | Dropdown list                       |
| `ValidationType::Date`       | `"date"`       | Date value                          |
| `ValidationType::Time`       | `"time"`       | Time value                          |
| `ValidationType::TextLength` | `"textLength"` | Text length constraint              |
| `ValidationType::Custom`     | `"custom"`     | Custom formula                      |

### Validation operators

Use these operators with `Whole`, `Decimal`, `Date`, `Time`, and `TextLength`
rules. TypeScript accepts case-insensitive input and returns OOXML camelCase
strings:

| Rust                                     | TypeScript             | Description                         |
| ---------------------------------------- | ---------------------- | ----------------------------------- |
| `ValidationOperator::Between`            | `"between"`            | Between `formula1` and `formula2`   |
| `ValidationOperator::NotBetween`         | `"notBetween"`         | Outside `formula1` and `formula2`   |
| `ValidationOperator::Equal`              | `"equal"`              | Equal to `formula1`                 |
| `ValidationOperator::NotEqual`           | `"notEqual"`           | Not equal to `formula1`             |
| `ValidationOperator::LessThan`           | `"lessThan"`           | Less than `formula1`                |
| `ValidationOperator::LessThanOrEqual`    | `"lessThanOrEqual"`    | Less than or equal to `formula1`    |
| `ValidationOperator::GreaterThan`        | `"greaterThan"`        | Greater than `formula1`             |
| `ValidationOperator::GreaterThanOrEqual` | `"greaterThanOrEqual"` | Greater than or equal to `formula1` |

### Error styles

Choose how Excel responds when an entered value violates the rule:

| Rust                      | TypeScript      | Description             |
| ------------------------- | --------------- | ----------------------- |
| `ErrorStyle::Stop`        | `"stop"`        | Reject invalid input    |
| `ErrorStyle::Warning`     | `"warning"`     | Warn but allow entry    |
| `ErrorStyle::Information` | `"information"` | Inform without blocking |


Comments
--------

Legacy comments (notes) attach plain-text annotations to individual cells. For
Excel 2019+ reply threads and author tracking, see
[Threaded comments](./advanced.md#threaded-comments).

When you add a comment, SheetKit generates a VML drawing part
(`xl/drawings/vmlDrawingN.vml`) and a `<legacyDrawing>` reference in the
worksheet XML so Excel renders note pop-up boxes correctly. Existing VML parts
are preserved across save and reopen. Adding or removing a comment leaves the
size, position, and look of the other note boxes unchanged. The note drawing is
removed with the last comment and form control of a sheet.

### `add_comment(sheet, config)` / `addComment(sheet, config)`

Add a legacy comment to a cell. `cell` accepts any A1 spelling, such as `"b2"`
or `"$B$2"`, and is stored as `"B2"`. Text that is not a single cell returns
`InvalidCellReference`.

**Rust:**

~~~~ rust
use sheetkit::comment::CommentConfig;

wb.add_comment("Sheet1", &CommentConfig {
    cell: "A1".to_string(),
    author: "Alice".to_string(),
    text: "Verify this value.".to_string(),
})?;
~~~~

**TypeScript:**

~~~~ typescript
wb.addComment("Sheet1", {
    cell: "A1",
    author: "Alice",
    text: "Verify this value.",
});
~~~~

### `get_comments(sheet)` / `getComments(sheet)`

Get all legacy comments on a sheet.

Each returned comment copies the author name it references. On `untrusted`
workbooks, repeated copies of the same author entry after its first use count
against a 256 MiB per-call budget; exceeding that budget fails with
`resource_limit_exceeded` (operation `data_traverse`, category `output`,
dimension `output_bytes`) before copying anything.

**Rust:**

~~~~ rust
let comments = wb.get_comments("Sheet1")?;
for c in &comments {
    println!("{}: {} - {}", c.cell, c.author, c.text);
}
~~~~

**TypeScript:**

~~~~ typescript
const comments = wb.getComments("Sheet1");
for (const c of comments) {
    console.log(`${c.cell}: ${c.author} - ${c.text}`);
}
~~~~

### `remove_comment(sheet, cell)` / `removeComment(sheet, cell)`

Remove a comment from a cell.

**Rust:**

~~~~ rust
wb.remove_comment("Sheet1", "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeComment("Sheet1", "A1");
~~~~

### `CommentConfig` / `JsCommentConfig`

Both adding and reading comments use the same structure:

| Field (Rust / TS)   | Rust Type | TS Type  | Description                          |
| ------------------- | --------- | -------- | ------------------------------------ |
| `cell` / `cell`     | `String`  | `string` | Cell reference (for example, `"A1"`) |
| `author` / `author` | `String`  | `string` | Comment author name                  |
| `text` / `text`     | `String`  | `string` | Plain-text comment body              |

### VML compatibility

Excel requires VML (Vector Markup Language) to display legacy comment boxes.
SheetKit manages VML automatically without extra API calls:

 -  Generates minimal VML drawing parts when you create new comments.
 -  Preserves existing VML parts from workbooks opened from disk.
 -  Wires `<legacyDrawing>` relationship references in worksheet XML.
 -  Adds the content-type entries required for VML parts.
 -  Removes VML parts and relationships when all comments on a sheet are
    deleted.


Auto-filter
-----------

Auto-filter adds dropdown filter controls to the first row of a cell range.

### `set_auto_filter(sheet, range)` / `setAutoFilter(sheet, range)`

Set an auto-filter on a cell range. The top row of the range becomes the filter
header.

**Rust:**

~~~~ rust
wb.set_auto_filter("Sheet1", "A1:D100")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setAutoFilter("Sheet1", "A1:D100");
~~~~

### `remove_auto_filter(sheet)` / `removeAutoFilter(sheet)`

Remove the auto-filter from a sheet.

**Rust:**

~~~~ rust
wb.remove_auto_filter("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removeAutoFilter("Sheet1");
~~~~


Conditional formatting
----------------------

Conditional formatting changes cell appearance dynamically using 17 rule types
evaluated against cell values or formulas.

### `set_conditional_format(sheet, sqref, rules)` / `setConditionalFormat(sheet, sqref, rules)`

Apply one or more conditional formatting rules to a target range (`sqref`). An
invalid color, or a color scale or data bar without its colors, returns
`InvalidArgument`. A sheet attached with `apply_stream_writer` returns
`StreamedSheetMutation`.

`sqref` normalization follows these rules:

 -  **Accepted parts:** One or more space-separated parts, each a cell (`D1`),
    cell range (`A1:B10`), whole-column range (`A:C`), or whole-row range
    (`2:5`), with or without `$` markers.
 -  **Stored form:** Cells and two-cell ranges are stored as written.
    Whole-column and whole-row ranges are normalized to ascending cell ranges
    without `$` markers, and multiple parts are joined by single spaces.
 -  **Rejected forms:** Sheet-qualified references (`Sheet1!A1`), lone columns
    or rows (`A`, `1`), mixed column-row bounds (`A:1`), out-of-bounds indices
    (`0:0`, `1048577:1048577`, `XFE:XFE`), `A1;B2`, `=A1`, and empty strings
    return `InvalidReference`.

These examples show how `sqref` inputs normalize when stored:

| Input       | Stored form   |
| ----------- | ------------- |
| `A:A`       | `A1:A1048576` |
| `$C:A`      | `A1:C1048576` |
| `1:1`       | `A1:XFD1`     |
| `5:2`       | `A2:XFD5`     |
| `A1:B10 D1` | `A1:B10 D1`   |

On `untrusted` workbooks, a rule with a custom number format fails with
`CellStylesExceeded` without modifying the workbook when the stylesheet already
holds more than 130,860 number formats, cell style formats, or differential
formats.

**Rust:**

~~~~ rust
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
~~~~

**TypeScript:**

~~~~ typescript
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
~~~~

### `get_conditional_formats(sheet)` / `getConditionalFormats(sheet)`

Get all conditional formatting rules on a sheet. Each `sqref` is returned in
its stored form, so rules set on `"A:A"` return `"A1:A1048576"`. Colors are
returned as eight upper-case hex digits.

Each returned rule copies the differential format (`dxf`) it references. On
`untrusted` workbooks, repeated copies of the same differential format after
the first use count against a 256 MiB per-call budget; exceeding it fails with
`resource_limit_exceeded` (operation `data_traverse`, category `output`,
dimension `output_bytes`) before copying anything.

**Rust:**

~~~~ rust
let formats = wb.get_conditional_formats("Sheet1")?;
// Vec<(String, Vec<ConditionalFormatRule>)>
~~~~

**TypeScript:**

~~~~ typescript
const formats = wb.getConditionalFormats("Sheet1");
// JsConditionalFormatEntry[]: { sqref: string, rules: JsConditionalFormatRule[] }[]
for (const entry of formats) {
    console.log(`Range: ${entry.sqref}, Rules: ${entry.rules.length}`);
}
~~~~

### `delete_conditional_format(sheet, sqref)` / `deleteConditionalFormat(sheet, sqref)`

Remove conditional formatting for a range. A block is removed when its stored
`sqref` equals the argument exactly or when both normalize to the same form, so
`"A:A"` removes `A1:A1048576` and vice versa. Removing nothing is not an error.

**Rust:**

~~~~ rust
wb.delete_conditional_format("Sheet1", "A1:A100")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteConditionalFormat("Sheet1", "A1:A100");
~~~~

### `ConditionalFormatRule` and `ConditionalStyle`

Every conditional formatting rule accepts these common fields on
`ConditionalFormatRule` (Rust) and `JsConditionalFormatRule` (TypeScript):

| Field (Rust / TS)             | Rust Type                  | TS Type               | Description                                                         |
| ----------------------------- | -------------------------- | --------------------- | ------------------------------------------------------------------- |
| `rule_type` / `ruleType`      | `ConditionalFormatType`    | `string`              | Rule type variant or string (see table below)                       |
| `format` / `format`           | `Option<ConditionalStyle>` | `JsConditionalStyle?` | Differential style applied when the rule matches                    |
| `priority` / `priority`       | `Option<u32>`              | `number?`             | Evaluation priority (lower number means higher precedence)          |
| `stop_if_true` / `stopIfTrue` | `bool`                     | `boolean?`            | Stop evaluating lower-priority rules on match (TS default: `false`) |

`ConditionalStyle` / `JsConditionalStyle` defines the differential format
(`dxf`) applied on match:

| Field (Rust / TS)          | Rust Type             | TS Type          | Description                                                                                                 |
| -------------------------- | --------------------- | ---------------- | ----------------------------------------------------------------------------------------------------------- |
| `font` / `font`            | `Option<FontStyle>`   | `JsFontStyle?`   | Font overrides                                                                                              |
| `fill` / `fill`            | `Option<FillStyle>`   | `JsFillStyle?`   | Fill overrides. A solid fill with only `fg_color` / `fgColor` also reads back with that color as background |
| `border` / `border`        | `Option<BorderStyle>` | `JsBorderStyle?` | Border overrides                                                                                            |
| `num_fmt` / `customNumFmt` | `Option<NumFmtStyle>` | `string?`        | Custom number format override                                                                               |

### Rule types (17 types)

In Rust, `ConditionalFormatType` holds rule-specific fields inside each enum
variant. In TypeScript, those fields sit directly on `JsConditionalFormatRule`:

| Rust Variant        | TS `ruleType`         | Fields (Rust / TS)                                                                                                                                                                                                                 | Description                                |
| ------------------- | --------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------ |
| `CellIs`            | `"cellIs"`            | `operator`, `formula`, `formula2`                                                                                                                                                                                                  | Compare cell value against formula(s)      |
| `Expression`        | `"expression"`        | `formula`                                                                                                                                                                                                                          | Custom formula evaluating to true or false |
| `ColorScale`        | `"colorScale"`        | `min_type` / `minType`, `min_value` / `minValue`, `min_color` / `minColor`, `mid_type` / `midType`, `mid_value` / `midValue`, `mid_color` / `midColor`, `max_type` / `maxType`, `max_value` / `maxValue`, `max_color` / `maxColor` | Gradient color scale (2 or 3 colors)       |
| `DataBar`           | `"dataBar"`           | `min_type` / `minType`, `min_value` / `minValue`, `max_type` / `maxType`, `max_value` / `maxValue`, `color` / `barColor`, `show_value` / `showValue`                                                                               | Data bar proportional to cell value        |
| `DuplicateValues`   | `"duplicateValues"`   | —                                                                                                                                                                                                                                  | Highlight duplicate values                 |
| `UniqueValues`      | `"uniqueValues"`      | —                                                                                                                                                                                                                                  | Highlight unique values                    |
| `Top10`             | `"top10"`             | `rank`, `percent`                                                                                                                                                                                                                  | Top N values or percentage                 |
| `Bottom10`          | `"bottom10"`          | `rank`, `percent`                                                                                                                                                                                                                  | Bottom N values or percentage              |
| `AboveAverage`      | `"aboveAverage"`      | `above`, `equal_average` / `equalAverage`                                                                                                                                                                                          | Above or below average values              |
| `ContainsBlanks`    | `"containsBlanks"`    | —                                                                                                                                                                                                                                  | Cells that are blank                       |
| `NotContainsBlanks` | `"notContainsBlanks"` | —                                                                                                                                                                                                                                  | Cells that are not blank                   |
| `ContainsErrors`    | `"containsErrors"`    | —                                                                                                                                                                                                                                  | Cells containing errors                    |
| `NotContainsErrors` | `"notContainsErrors"` | —                                                                                                                                                                                                                                  | Cells without errors                       |
| `ContainsText`      | `"containsText"`      | `text`                                                                                                                                                                                                                             | Cells containing specific text             |
| `NotContainsText`   | `"notContainsText"`   | `text`                                                                                                                                                                                                                             | Cells not containing specific text         |
| `BeginsWith`        | `"beginsWith"`        | `text`                                                                                                                                                                                                                             | Cells beginning with specific text         |
| `EndsWith`          | `"endsWith"`          | `text`                                                                                                                                                                                                                             | Cells ending with specific text            |

### `CfOperator` values

Used with `cellIs` rules to compare cell values:

| Rust                             | TypeScript             | Description                        |
| -------------------------------- | ---------------------- | ---------------------------------- |
| `CfOperator::LessThan`           | `"lessThan"`           | Less than `formula`                |
| `CfOperator::LessThanOrEqual`    | `"lessThanOrEqual"`    | Less than or equal to `formula`    |
| `CfOperator::Equal`              | `"equal"`              | Equal to `formula`                 |
| `CfOperator::NotEqual`           | `"notEqual"`           | Not equal to `formula`             |
| `CfOperator::GreaterThanOrEqual` | `"greaterThanOrEqual"` | Greater than or equal to `formula` |
| `CfOperator::GreaterThan`        | `"greaterThan"`        | Greater than `formula`             |
| `CfOperator::Between`            | `"between"`            | Between `formula` and `formula2`   |
| `CfOperator::NotBetween`         | `"notBetween"`         | Outside `formula` and `formula2`   |

### `CfValueType` values

Used with `colorScale` and `dataBar` thresholds (`min`, `mid`, and `max`):

| Rust                      | TypeScript     | Description            |
| ------------------------- | -------------- | ---------------------- |
| `CfValueType::Num`        | `"num"`        | Numeric constant       |
| `CfValueType::Percent`    | `"percent"`    | Percentage of range    |
| `CfValueType::Min`        | `"min"`        | Minimum value in range |
| `CfValueType::Max`        | `"max"`        | Maximum value in range |
| `CfValueType::Percentile` | `"percentile"` | Percentile of range    |
| `CfValueType::Formula`    | `"formula"`    | Formula expression     |

### Examples

The TypeScript examples below demonstrate color scales, data bars, and text
rules.

**Color scale (red to yellow to green):**

~~~~ typescript
wb.setConditionalFormat("Sheet1", "B2:B50", [{
    ruleType: "colorScale",
    minType: "min",
    minColor: "FFF8696B",
    midType: "percentile",
    midValue: "50",
    midColor: "FFFFEB84",
    maxType: "max",
    maxColor: "FF63BE7B",
}]);
~~~~

**Data bar:**

~~~~ typescript
wb.setConditionalFormat("Sheet1", "C2:C50", [{
    ruleType: "dataBar",
    barColor: "FF638EC6",
    showValue: true,
}]);
~~~~

**Contains text:**

~~~~ typescript
wb.setConditionalFormat("Sheet1", "D2:D100", [{
    ruleType: "containsText",
    text: "urgent",
    format: {
        font: { bold: true, color: "#FF0000" },
    },
}]);
~~~~


Tables
------

Tables are structured data ranges with headers, styling, and optional
auto-filters. Each table is stored as a separate OOXML part
(`xl/tables/tableN.xml`) with relationship and content-type wiring.

### `add_table(sheet, config)` / `addTable(sheet, config)`

Create a table on a sheet.

Table creation enforces these rules:

 -  **Naming syntax:** Table names and display names must be 1 to 255
    characters, start with a letter, `_`, or `\`, and continue with letters,
    digits, `.`, or `_`. Names that read as A1 or R1C1 cell references (such as
    `A1` or `R1C1`) are rejected. An empty `display_name` / `displayName` falls
    back to `name`.
 -  **Workbook-wide uniqueness:** Uniqueness is checked case-insensitively
    across all table names, display names, and defined names in the workbook. A
    clash with another table returns `TableAlreadyExists`; an invalid name or a
    clash with a defined name returns `InvalidArgument`.
 -  **Totals row:** Setting `totals_row_function` / `totalsRowFunction` or
    `totals_row_label` / `totalsRowLabel` on any column adds a totals row.
    `range` must then include the totals row as its last row after the header
    and at least one data row. Auto-filter covers the range without the totals
    row, and `add_table` writes each label or `SUBTOTAL` formula into the
    totals row cells. Supported functions are `sum`, `min`, `max`, `average`,
    `count`, `countNums`, `stdDev`, `var`, and `none` (other values return
    `InvalidArgument`).
 -  **Columns:** Column names must not be empty or repeat without regard to
    letter case. The range must not overlap another table on the sheet. Both
    return `InvalidArgument`.
 -  **Preserved formulas:** Existing `calculatedColumnFormula` and
    `totalsRowFormula` entries are preserved when saving and reopening files,
    though `TableConfig` cannot set them yet.

**Rust:**

~~~~ rust
use sheetkit::table::{TableColumn, TableConfig};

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
~~~~

**TypeScript:**

~~~~ typescript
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
~~~~

### `get_tables(sheet)` / `getTables(sheet)`

List all tables on a sheet.

**Rust:**

~~~~ rust
let tables = wb.get_tables("Sheet1")?;
for t in &tables {
    println!("{}: {} ({})", t.name, t.range, t.columns.join(", "));
}
~~~~

**TypeScript:**

~~~~ typescript
const tables = wb.getTables("Sheet1");
for (const t of tables) {
    console.log(`${t.name}: ${t.range}`);
}
~~~~

### `delete_table(sheet, name)` / `deleteTable(sheet, name)`

Remove a table from a sheet by name. Returns an error if the table is not found
on that sheet, or if a slicer still uses it. Delete the slicer first.

**Rust:**

~~~~ rust
wb.delete_table("Sheet1", "Sales")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.deleteTable("Sheet1", "Sales");
~~~~

### `TableConfig` / `JsTableConfig`

Configure table names, range, columns, and style options:

| Field (Rust / TS)                           | Rust Type          | TS Type           | Description                                           |
| ------------------------------------------- | ------------------ | ----------------- | ----------------------------------------------------- |
| `name` / `name`                             | `String`           | `string`          | Internal table name (unique in workbook)              |
| `display_name` / `displayName`              | `String`           | `string`          | Display name shown in the UI                          |
| `range` / `range`                           | `String`           | `string`          | Cell range (for example, `"A1:C10"`)                  |
| `columns` / `columns`                       | `Vec<TableColumn>` | `JsTableColumn[]` | Column definitions                                    |
| `show_header_row` / `showHeaderRow`         | `bool`             | `boolean?`        | Show header row (default: `true`)                     |
| `style_name` / `styleName`                  | `Option<String>`   | `string?`         | Table style name (for example, `"TableStyleMedium2"`) |
| `auto_filter` / `autoFilter`                | `bool`             | `boolean?`        | Enable auto-filter (default: `true`)                  |
| `show_first_column` / `showFirstColumn`     | `bool`             | `boolean?`        | Highlight first column (default: `false`)             |
| `show_last_column` / `showLastColumn`       | `bool`             | `boolean?`        | Highlight last column (default: `false`)              |
| `show_row_stripes` / `showRowStripes`       | `bool`             | `boolean?`        | Show alternating row stripes (default: `true`)        |
| `show_column_stripes` / `showColumnStripes` | `bool`             | `boolean?`        | Show alternating column stripes (default: `false`)    |

### `TableColumn` / `JsTableColumn`

Define each column header and optional totals row behavior:

| Field (Rust / TS)                           | Rust Type        | TS Type   | Description                                                        |
| ------------------------------------------- | ---------------- | --------- | ------------------------------------------------------------------ |
| `name` / `name`                             | `String`         | `string`  | Column header name                                                 |
| `totals_row_function` / `totalsRowFunction` | `Option<String>` | `string?` | Totals row function (for example, `"sum"`, `"count"`, `"average"`) |
| `totals_row_label` / `totalsRowLabel`       | `Option<String>` | `string?` | Totals row label (takes precedence over `totals_row_function`)     |

### `TableInfo` / `JsTableInfo`

Returned by `get_tables` / `getTables`:

| Field (Rust / TS)                   | Rust Type        | TS Type    | Description                    |
| ----------------------------------- | ---------------- | ---------- | ------------------------------ |
| `name` / `name`                     | `String`         | `string`   | Table name                     |
| `display_name` / `displayName`      | `String`         | `string`   | Display name                   |
| `range` / `range`                   | `String`         | `string`   | Cell range                     |
| `show_header_row` / `showHeaderRow` | `bool`           | `boolean`  | Whether header row is shown    |
| `auto_filter` / `autoFilter`        | `bool`           | `boolean`  | Whether auto-filter is enabled |
| `columns` / `columns`               | `Vec<String>`    | `string[]` | Column header names            |
| `style_name` / `styleName`          | `Option<String>` | `string?`  | Table style name               |

> **Note:** Table names must be unique across the entire workbook, not just
> within a single sheet. Deleting a sheet automatically removes all tables on
> that sheet.


Data conversion utilities
-------------------------

The TypeScript bindings provide `toJSON`, `toCSV`, `toHTML`, and `fromJSON` to
convert between worksheets and common formats. For standalone Rust CSV
serialization, see [Rust CSV serialization](#rust-csv-serialization).

### `toJSON(sheet, options?)`

Convert a sheet to an array of objects mapping column headers (from the first
row by default) to cell values.

With the first row as header, a blank header cell gives its column letter as the
key, and a header that an earlier column already uses gets the suffix `_2`,
`_3`, and so on, skipping names in use. The headers `x`, `x`, and an empty cell
in column C give the keys `x`, `x_2`, and `C`. Both traversal modes follow this
rule.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("data.xlsx");
const records = wb.toJSON("Sheet1");
// [{ Name: "Alice", Age: 30, City: "Seoul" }, ...]

// With custom keys
const records2 = wb.toJSON("Sheet1", { header: ["name", "age", "city"] });
~~~~

### `toCSV(sheet, options?)`

Convert a sheet to a CSV string. Values are quoted as needed and separated by
commas.

Every record spans column 1 through the last used column, inserting an empty
field for missing columns so values stay aligned under their headers. Output
matches Rust `serialize_csv` and the CLI byte for byte.

On an `untrusted` workbook, CSV output is limited to `64 MiB`
(`MAX_CSV_OUTPUT_BYTES`), and any larger `limits.maxOutputBytes` is capped at
`64 MiB`. A `trusted` workbook has no default CSV output cap and honors any
`maxOutputBytes` you pass.

~~~~ typescript
const csv = wb.toCSV("Sheet1");
// "Name,Age,City\nAlice,30,Seoul\n..."

// With a custom delimiter
const tsv = wb.toCSV("Sheet1", { delimiter: "\t" });
~~~~

### `toHTML(sheet, options?)`

Convert a sheet to an HTML `<table>` string. All text content is HTML-escaped
and XSS-safe.

Each row keeps its values in their columns. In the default `sparse` mode, one
empty `<td>` (with `colspan` when covering multiple columns) fills each gap,
keeping output size proportional to occupied cells. `limits.maxOutputBytes` is
checked before adding rows or cells.

Without `limits.maxOutputBytes`, HTML output is limited to `512 MiB` on an
`untrusted` workbook and unlimited on a `trusted` workbook.

~~~~ typescript
const html = wb.toHTML("Sheet1");
// "<table><tr><td>Name</td>..."

// With CSS class
const html2 = wb.toHTML("Sheet1", { className: "data-table" });
~~~~

### `fromJSON(sheet, data, options?)`

Write an array of objects to a sheet. By default, object keys populate the
header row and property values fill data rows. Property values accept
`CellValueInput`, including `DateValueInput` (with optional
`iso?: string | null`) and `FormulaValueInput`; see
[DateValue (TypeScript)](./cell.md#datevalue-typescript).

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.fromJSON("Sheet1", [
    { Name: "Alice", Age: 30, City: "Seoul" },
    { Name: "Bob", Age: 25, City: "Busan" },
]);
await wb.save("output.xlsx");

// With options
wb.fromJSON("Sheet1", data, { startCell: "B2", header: false });
~~~~

> **Security:** `{ type: "formula", formula }` objects become live formulas,
> and `JSON.parse` output can contain them. A sender can plant `DDE`,
> `WEBSERVICE`, or `HYPERLINK` formulas alongside a benign cached result.
> SheetKit stores `WEBSERVICE` under the name that Excel uses in files, so
> assume that Excel for Windows runs it. For untrusted JSON, pass
> `formulas: "reject"` (throws a `TypeError` before writing) or
> `formulas: "text"` (stores the formula source as plain text). Plain strings
> such as `"=1+1"` are always stored as text. `setCellValue`, `setCellValues`,
> `setRowValues`, and `setSheetData` also write formula objects as live
> formulas, so validate untrusted values before passing them.

### Rust CSV serialization

In Rust, use the standalone functions `serialize_csv`,
`serialize_csv_with_policy`, and `serialize_csv_with_limit` to serialize sparse
typed rows to RFC 4180 CSV bytes:

 -  `serialize_csv(rows)`: Serializes with `CsvFormulaPolicy::SpreadsheetSafe`
    and the `64 MiB` (`MAX_CSV_OUTPUT_BYTES`) cap.
 -  `serialize_csv_with_policy(rows, formula_policy)`: Selects
    `CsvFormulaPolicy::SpreadsheetSafe` or `CsvFormulaPolicy::RawExchange`
    while keeping the `64 MiB` cap.
 -  `serialize_csv_with_limit(rows, formula_policy, limit)`: Applies an
    explicit byte ceiling instead of `MAX_CSV_OUTPUT_BYTES`; pass `u64::MAX`
    for `trusted` input.

~~~~ rust
use sheetkit::{serialize_csv_with_limit, CellValue, CsvFormulaPolicy};

let rows = vec![
    (1, vec![(1, CellValue::String("Name".into())), (2, CellValue::String("Score".into()))]),
    (2, vec![(1, CellValue::String("Alice".into())), (2, CellValue::Number(95.0))]),
];
let csv_bytes = serialize_csv_with_limit(&rows, CsvFormulaPolicy::SpreadsheetSafe, u64::MAX)?;
~~~~

### Conversion options

`ToJsonOptions`, `ToCsvOptions`, and `ToHtmlOptions` extend `TraversalOptions`,
accepting `mode` and `limits`. Omitted `limits` fields follow the workbook's
[trust level](../guide/trust-levels.md).

#### `ToJsonOptions`

Configure header mapping and worksheet traversal when exporting to JSON:

| Field    | Type                  | Default           | Description                                                                                                            |
| -------- | --------------------- | ----------------- | ---------------------------------------------------------------------------------------------------------------------- |
| `header` | `boolean \| string[]` | `true`            | `true` uses first row as keys; `false` uses column letters; an array supplies custom keys and treats every row as data |
| `mode`   | `TraversalMode?`      | `'sparse'`        | Worksheet traversal layout (`'sparse'` or `'dense'`)                                                                   |
| `limits` | `TraversalLimits?`    | Workbook defaults | Traversal row, column, cell, and output byte limits                                                                    |

#### `ToCsvOptions`

Configure CSV syntax, formula neutralization, and traversal limits:

| Field           | Type                                   | Default              | Description                                                                      |
| --------------- | -------------------------------------- | -------------------- | -------------------------------------------------------------------------------- |
| `delimiter`     | `string`                               | `","`                | Field delimiter character                                                        |
| `quote`         | `string`                               | `"\""`               | Quote character                                                                  |
| `lineEnding`    | `string`                               | `"\n"`               | Line ending (`"\n"` or `"\r\n"`)                                                 |
| `formulaPolicy` | `'spreadsheet-safe' \| 'raw-exchange'` | `'spreadsheet-safe'` | Formula neutralization and delimiter-safe quoting policy                         |
| `mode`          | `TraversalMode?`                       | `'sparse'`           | Worksheet traversal layout (`'sparse'` or `'dense'`)                             |
| `limits`        | `TraversalLimits?`                     | Workbook defaults    | Traversal limits; `maxOutputBytes` defaults to `64 MiB` on `untrusted` workbooks |

Under `'spreadsheet-safe'`, `toCSV` neutralizes formula-capable text and quotes
any field containing `,`, `;`, or `TAB` regardless of `delimiter`, so
spreadsheets configured for a different list separator still parse one field.
Select `'raw-exchange'` explicitly for non-spreadsheet consumers that require
raw text. On `untrusted` workbooks, `limits.maxOutputBytes` cannot exceed
`64 MiB` (`MAX_CSV_OUTPUT_BYTES`).

#### `ToHtmlOptions`

Configure HTML table styling and traversal limits:

| Field       | Type               | Default           | Description                                                                       |
| ----------- | ------------------ | ----------------- | --------------------------------------------------------------------------------- |
| `className` | `string?`          | `undefined`       | CSS class for the `<table>` element                                               |
| `mode`      | `TraversalMode?`   | `'sparse'`        | Worksheet traversal layout (`'sparse'` or `'dense'`)                              |
| `limits`    | `TraversalLimits?` | Workbook defaults | Traversal limits; `maxOutputBytes` defaults to `512 MiB` on `untrusted` workbooks |

On `trusted` workbooks, `toHTML` has no default `maxOutputBytes` limit when
`limits.maxOutputBytes` is omitted.

#### `FromJsonOptions`

Configure target range, header writing, import limits, and formula object
handling:

| Field       | Type                            | Default                | Description                                                                                                                                         |
| ----------- | ------------------------------- | ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------- |
| `startCell` | `string`                        | `"A1"`                 | Top-left cell to start writing                                                                                                                      |
| `header`    | `boolean \| string[]`           | `true`                 | `true` writes object keys as header row; `false` writes data only; an array sets header names and column order (unknown row keys throw `TypeError`) |
| `limits`    | `FromJsonLimits?`               | Finite secure defaults | Bounds rows, columns, cells, and retained bytes for one import                                                                                      |
| `formulas`  | `'allow' \| 'reject' \| 'text'` | `'allow'`              | Handling of `{ type: 'formula' }` objects: write live formulas, throw `TypeError`, or store source as text                                          |
