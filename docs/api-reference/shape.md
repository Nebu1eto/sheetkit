Shapes
======

Insert preset geometry shapes into worksheets. Shapes are anchored between two
cells (top-left and bottom-right) and support text, fill colors, and line
styling.


Supported shape types
---------------------

SheetKit supports 28 preset shapes. In the table below, **Rust** lists the
`ShapeType` enum variant, **TypeScript** lists the canonical `shapeType`
string, and **OOXML Preset** lists the `a:prstGeom/@prst` value written to the
drawing XML.

| Rust                             | TypeScript              | OOXML Preset            | Description                 |
| -------------------------------- | ----------------------- | ----------------------- | --------------------------- |
| `ShapeType::Rect`                | `"rect"`                | `rect`                  | Rectangle                   |
| `ShapeType::RoundRect`           | `"roundRect"`           | `roundRect`             | Rounded rectangle           |
| `ShapeType::Ellipse`             | `"ellipse"`             | `ellipse`               | Ellipse / circle            |
| `ShapeType::Triangle`            | `"triangle"`            | `triangle`              | Triangle                    |
| `ShapeType::Diamond`             | `"diamond"`             | `diamond`               | Diamond                     |
| `ShapeType::Pentagon`            | `"pentagon"`            | `pentagon`              | Pentagon                    |
| `ShapeType::Hexagon`             | `"hexagon"`             | `hexagon`               | Hexagon                     |
| `ShapeType::Octagon`             | `"octagon"`             | `octagon`               | Octagon                     |
| `ShapeType::RightArrow`          | `"rightArrow"`          | `rightArrow`            | Right arrow                 |
| `ShapeType::LeftArrow`           | `"leftArrow"`           | `leftArrow`             | Left arrow                  |
| `ShapeType::UpArrow`             | `"upArrow"`             | `upArrow`               | Up arrow                    |
| `ShapeType::DownArrow`           | `"downArrow"`           | `downArrow`             | Down arrow                  |
| `ShapeType::LeftRightArrow`      | `"leftRightArrow"`      | `leftRightArrow`        | Left-right arrow            |
| `ShapeType::UpDownArrow`         | `"upDownArrow"`         | `upDownArrow`           | Up-down arrow               |
| `ShapeType::Star4`               | `"star4"`               | `star4`                 | 4-point star                |
| `ShapeType::Star5`               | `"star5"`               | `star5`                 | 5-point star                |
| `ShapeType::Star6`               | `"star6"`               | `star6`                 | 6-point star                |
| `ShapeType::FlowchartProcess`    | `"flowChartProcess"`    | `flowChartProcess`      | Flowchart process           |
| `ShapeType::FlowchartDecision`   | `"flowChartDecision"`   | `flowChartDecision`     | Flowchart decision          |
| `ShapeType::FlowchartTerminator` | `"flowChartTerminator"` | `flowChartTerminator`   | Flowchart terminator        |
| `ShapeType::FlowchartData`       | `"flowChartData"`       | `flowChartInputOutput`  | Flowchart data (I/O)        |
| `ShapeType::Heart`               | `"heart"`               | `heart`                 | Heart                       |
| `ShapeType::Lightning`           | `"lightning"`           | `lightningBolt`         | Lightning bolt              |
| `ShapeType::Plus`                | `"plus"`                | `mathPlus`              | Plus sign                   |
| `ShapeType::Minus`               | `"minus"`               | `mathMinus`             | Minus sign                  |
| `ShapeType::Cloud`               | `"cloud"`               | `cloud`                 | Cloud                       |
| `ShapeType::Callout1`            | `"callout1"`            | `wedgeRectCallout`      | Rectangular callout         |
| `ShapeType::Callout2`            | `"callout2"`            | `wedgeRoundRectCallout` | Rounded rectangular callout |

Shape type strings in TypeScript (and `ShapeType::parse` in Rust) are matched
case-insensitively. Common aliases are also accepted: `"rectangle"` for
`"rect"`, `"roundedRectangle"` for `"roundRect"`, `"circle"` and `"oval"` for
`"ellipse"`, and OOXML preset names such as `"lightningBolt"`, `"mathPlus"`,
`"mathMinus"`, `"wedgeRectCallout"`, and `"wedgeRoundRectCallout"`.


Shape operations
----------------

### `add_shape(sheet, config)` / `addShape(sheet, config)`

Add a shape to a worksheet, anchored between `from_cell` and `to_cell`.

The following table lists the parameters for `add_shape` and `addShape`.

| Parameter (Rust / TS) | Rust Type      | TS Type         | Description                                 |
| --------------------- | -------------- | --------------- | ------------------------------------------- |
| `sheet`               | `&str`         | `string`        | Target worksheet name                       |
| `config`              | `&ShapeConfig` | `JsShapeConfig` | Shape type, anchor cells, text, and styling |

Add a styled rounded rectangle spanning from `"B2"` to `"F10"` in Rust.

~~~~ rust
use sheetkit::{ShapeConfig, ShapeType, Workbook};

let mut wb = Workbook::new();
let config = ShapeConfig {
    shape_type: ShapeType::RoundRect,
    from_cell: "B2".to_string(),
    to_cell: "F10".to_string(),
    text: Some("Hello World".to_string()),
    fill_color: Some("4472C4".to_string()),
    line_color: Some("2F528F".to_string()),
    line_width: Some(1.5),
};
wb.add_shape("Sheet1", &config)?;
~~~~

Add the same shape in TypeScript.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.addShape("Sheet1", {
    shapeType: "roundRect",
    fromCell: "B2",
    toCell: "F10",
    text: "Hello World",
    fillColor: "4472C4",
    lineColor: "2F528F",
    lineWidth: 1.5,
});
~~~~

Returns `SheetNotFound` if `sheet` does not exist, `InvalidCellReference` if
`from_cell` or `to_cell` is invalid, and `InvalidArgument` if a color
is not hex text (the message names the fill or the line) or if `line_width` is
non-finite or outside `0.0..=1584.0` points. Passing an unknown `shapeType`
string in TypeScript (or to `ShapeType::parse` in Rust) returns an error
(`Error::Internal` in Rust).


Configuration types
-------------------

### `ShapeConfig`

The `ShapeConfig` struct (`JsShapeConfig` in TypeScript) specifies the shape
geometry, anchor bounds, and optional text and styling.

| Field (Rust / TS)          | Rust Type        | TS Type   | Description                                                                                  |
| -------------------------- | ---------------- | --------- | -------------------------------------------------------------------------------------------- |
| `shape_type` / `shapeType` | `ShapeType`      | `string`  | Preset shape type (required; see [Supported shape types](#supported-shape-types))            |
| `from_cell` / `fromCell`   | `String`         | `string`  | Top-left anchor cell, such as `"B2"` (required)                                              |
| `to_cell` / `toCell`       | `String`         | `string`  | Bottom-right anchor cell, such as `"F10"` (required)                                         |
| `text`                     | `Option<String>` | `string?` | Text displayed inside the shape (optional)                                                   |
| `fill_color` / `fillColor` | `Option<String>` | `string?` | Fill color as `RRGGBB` or `AARRGGBB` hex, with or without `#`, such as `"4472C4"` (optional) |
| `line_color` / `lineColor` | `Option<String>` | `string?` | Line color in the same forms, such as `"2F528F"` (optional)                                  |
| `line_width` / `lineWidth` | `Option<f64>`    | `number?` | Line width in points from `0` to `1584` (optional)                                           |


Behavior notes
--------------

Shapes do not require external relationship entries (unlike charts and images)
because they are embedded directly in the drawing XML.

 -  Each shape is written as an `<xdr:sp>` element inside `<xdr:twoCellAnchor>`.
 -  Fill and line colors are checked before anything changes. An alpha other
    than `FF` becomes the transparency of the fill or line.
 -  Line width is converted from points to EMU internally (`1` point = `12,700`
    EMU).
 -  Multiple shapes can be added to the same worksheet and coexist with charts
    and images.
