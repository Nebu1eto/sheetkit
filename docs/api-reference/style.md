Styles
======

Apply fonts, fills, gradients, borders, alignment, number formats, and cell
protection to cells, rows, and columns.


Registering and applying styles
-------------------------------

Styles are registered once with `add_style` / `addStyle`, which returns a
numeric style ID. You then pass that ID to cell, row, or column style methods.

### `add_style(style)` / `addStyle(style)`

Register a style definition and return its numeric style ID (`u32` in Rust,
`number` in TypeScript). Identical styles are deduplicated: registering the
same style twice returns the same ID. A font or border of an opened file is
reused only when it has no property that `Style` cannot express, such as
superscript or a theme font.

`InvalidArgument` is returned, and nothing changes, for text that is not a
color, for a built-in number format ID that is neither known nor defined in the
workbook, and for a text rotation or indent outside its range.

To deduplicate a style, SheetKit scans the stylesheet tables that the style
uses. On untrusted workbooks, if any of those tables (fonts, fills, borders,
or—for a custom number format—number formats, cell style formats, and
differential formats) exceeds `130,860` entries, the call fails with
`CellStylesExceeded` (`cell styles exceeded`) without changing the workbook.

**Rust:**

~~~~ rust
use sheetkit::{style::*, Workbook};

let mut wb = Workbook::open("report.xlsx")?;
let style = Style {
    font: Some(FontStyle {
        name: Some("Arial".to_string()),
        size: Some(12.0),
        bold: true,
        color: Some(StyleColor::Rgb("#FF0000".to_string())),
        ..Default::default()
    }),
    fill: Some(FillStyle {
        pattern: PatternType::Solid,
        fg_color: Some(StyleColor::Rgb("#FFFF00".to_string())),
        bg_color: None,
        gradient: None,
    }),
    num_fmt: Some(NumFmtStyle::Custom("#,##0.00".to_string())),
    ..Default::default()
};
let style_id: u32 = wb.add_style(&style)?;
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = await Workbook.open("report.xlsx");
const styleId = wb.addStyle({
    font: {
        name: "Arial",
        size: 12,
        bold: true,
        color: "#FF0000",
    },
    fill: {
        pattern: "solid",
        fgColor: "#FFFF00",
    },
    customNumFmt: "#,##0.00",
});
~~~~

### `set_cell_style` / `get_cell_style` (`setCellStyle` / `getCellStyle`)

Apply a style ID to a single cell, or get the style ID currently applied to a
cell. Returns `None` in Rust or `null` in TypeScript when the cell uses the
default style.

**Rust:**

~~~~ rust
wb.set_cell_style("Sheet1", "A1", style_id)?;
let current: Option<u32> = wb.get_cell_style("Sheet1", "A1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.setCellStyle("Sheet1", "A1", styleId);
const current: number | null = wb.getCellStyle("Sheet1", "A1");
~~~~


Style components
----------------

### `FontStyle`

Configure font family, size, color, and text decorations with `FontStyle`
(`JsFontStyle` in TypeScript).

| Field (Rust / TS) | Rust Type            | TS Type    | Description                                              |
| ----------------- | -------------------- | ---------- | -------------------------------------------------------- |
| `name`            | `Option<String>`     | `string?`  | Font family name (e.g., `"Calibri"`, `"Arial"`)          |
| `size`            | `Option<f64>`        | `number?`  | Font size in points; must be finite and greater than `0` |
| `bold`            | `bool`               | `boolean?` | Bold text                                                |
| `italic`          | `bool`               | `boolean?` | Italic text                                              |
| `underline`       | `bool`               | `boolean?` | Underline text                                           |
| `strikethrough`   | `bool`               | `boolean?` | Strikethrough text                                       |
| `color`           | `Option<StyleColor>` | `string?`  | Font color                                               |

Colors use `StyleColor` in Rust and formatted color strings in TypeScript:

 -  **Rust (`StyleColor`)**: `StyleColor::Rgb("FF0000FF".into())` (or
    `"#FF0000"`), `StyleColor::Theme(1)`, `StyleColor::Indexed(8)`.
 -  **TypeScript**: `"#FF0000"` or `"FF0000"` (RGB hex), `"FFFF0000"` or
    `"#FFFF0000"` (ARGB hex), `"theme:1"` (theme index), `"indexed:8"` (indexed
    color).

Hex colors are stored as eight upper-case digits, with alpha `FF` when none is
given, and getters return that form. Any other text, such as `"red"` or
`"#FFF"`, returns `invalid colour '...': expected RRGGBB or AARRGGBB hex`.
Files with invalid colors open and keep them, but passing such a style back to
`add_style` is an error.

### `FillStyle`

Configure pattern or gradient cell fills with `FillStyle` (`JsFillStyle` in
TypeScript).

| Field (Rust / TS)      | Rust Type                   | TS Type   | Description                                                              |
| ---------------------- | --------------------------- | --------- | ------------------------------------------------------------------------ |
| `pattern`              | `PatternType`               | `string?` | Fill pattern type (defaults to `"none"` in TypeScript)                   |
| `fg_color` / `fgColor` | `Option<StyleColor>`        | `string?` | Foreground color                                                         |
| `bg_color` / `bgColor` | `Option<StyleColor>`        | `string?` | Background color                                                         |
| `gradient`             | `Option<GradientFillStyle>` | —         | Gradient fill (Rust only; mutually exclusive with pattern fill when set) |

The table below lists all supported `PatternType` values.

| Rust Variant              | TS Value       | Description |
| ------------------------- | -------------- | ----------- |
| `PatternType::None`       | `"none"`       | No fill     |
| `PatternType::Solid`      | `"solid"`      | Solid fill  |
| `PatternType::Gray125`    | `"gray125"`    | 12.5% gray  |
| `PatternType::DarkGray`   | `"darkGray"`   | Dark gray   |
| `PatternType::MediumGray` | `"mediumGray"` | Medium gray |
| `PatternType::LightGray`  | `"lightGray"`  | Light gray  |

### Gradient fill (Rust only)

`FillStyle` supports linear and path gradient fills in Rust through the
`gradient` field. The TypeScript `JsFillStyle` binding does not expose gradient
fills yet.

#### `GradientFillStyle`

Define gradient geometry and color stops using `GradientFillStyle`.

| Field (Rust / TS) | Rust Type           | TS Type | Description                                         |
| ----------------- | ------------------- | ------- | --------------------------------------------------- |
| `gradient_type`   | `GradientType`      | —       | Gradient geometry (`Linear` or `Path`)              |
| `degree`          | `Option<f64>`       | —       | Rotation angle in degrees for linear gradients      |
| `left`            | `Option<f64>`       | —       | Left coordinate for path gradients (`0.0`–`1.0`)    |
| `right`           | `Option<f64>`       | —       | Right coordinate for path gradients (`0.0`–`1.0`)   |
| `top`             | `Option<f64>`       | —       | Top coordinate for path gradients (`0.0`–`1.0`)     |
| `bottom`          | `Option<f64>`       | —       | Bottom coordinate for path gradients (`0.0`–`1.0`)  |
| `stops`           | `Vec<GradientStop>` | —       | Color stops defining transitions along the gradient |

#### `GradientStop` and `GradientType`

Each entry in `stops` specifies a normalized offset and color, and
`GradientType` selects the gradient mode (`GradientType::Linear` or
`GradientType::Path`).

| Field (Rust / TS) | Rust Type    | TS Type | Description                 |
| ----------------- | ------------ | ------- | --------------------------- |
| `position`        | `f64`        | —       | Stop position (`0.0`–`1.0`) |
| `color`           | `StyleColor` | —       | Color at this stop          |

The following Rust example registers a vertical (`90.0` degree) linear gradient
fill:

~~~~ rust
use sheetkit::style::*;
use sheetkit::Workbook;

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
~~~~

### `BorderStyle`

Configure borders on each cell edge using `BorderStyle` (`JsBorderStyle` in
TypeScript).

| Field (Rust / TS) | Rust Type                 | TS Type              | Description                               |
| ----------------- | ------------------------- | -------------------- | ----------------------------------------- |
| `left`            | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | Left border                               |
| `right`           | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | Right border                              |
| `top`             | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | Top border                                |
| `bottom`          | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | Bottom border                             |
| `diagonal`        | `Option<BorderSideStyle>` | `JsBorderSideStyle?` | Diagonal border, drawn in both directions |

#### `BorderSideStyle`

Each border side accepts a `BorderSideStyle` (`JsBorderSideStyle` in
TypeScript) with a line style and optional color.

| Field (Rust / TS) | Rust Type            | TS Type   | Description       |
| ----------------- | -------------------- | --------- | ----------------- |
| `style`           | `BorderLineStyle`    | `string?` | Border line style |
| `color`           | `Option<StyleColor>` | `string?` | Border color      |

The table below lists all supported `BorderLineStyle` values.

| Rust Variant                        | TS Value             | Description              |
| ----------------------------------- | -------------------- | ------------------------ |
| `BorderLineStyle::Thin`             | `"thin"`             | Thin line                |
| `BorderLineStyle::Medium`           | `"medium"`           | Medium line              |
| `BorderLineStyle::Thick`            | `"thick"`            | Thick line               |
| `BorderLineStyle::Dashed`           | `"dashed"`           | Dashed line              |
| `BorderLineStyle::Dotted`           | `"dotted"`           | Dotted line              |
| `BorderLineStyle::Double`           | `"double"`           | Double line              |
| `BorderLineStyle::Hair`             | `"hair"`             | Hairline                 |
| `BorderLineStyle::MediumDashed`     | `"mediumDashed"`     | Medium dashed line       |
| `BorderLineStyle::DashDot`          | `"dashDot"`          | Dash-dot line            |
| `BorderLineStyle::MediumDashDot`    | `"mediumDashDot"`    | Medium dash-dot line     |
| `BorderLineStyle::DashDotDot`       | `"dashDotDot"`       | Dash-dot-dot line        |
| `BorderLineStyle::MediumDashDotDot` | `"mediumDashDotDot"` | Medium dash-dot-dot line |
| `BorderLineStyle::SlantDashDot`     | `"slantDashDot"`     | Slanted dash-dot line    |

**Rust:**

~~~~ rust
use sheetkit::style::*;

let style = Style {
    border: Some(BorderStyle {
        top: Some(BorderSideStyle {
            style: BorderLineStyle::Thin,
            color: Some(StyleColor::Rgb("#000000".to_string())),
        }),
        bottom: Some(BorderSideStyle {
            style: BorderLineStyle::Double,
            color: Some(StyleColor::Rgb("#0000FF".to_string())),
        }),
        ..Default::default()
    }),
    ..Default::default()
};
~~~~

**TypeScript:**

~~~~ typescript
const styleId = wb.addStyle({
    border: {
        top: { style: "thin", color: "#000000" },
        bottom: { style: "double", color: "#0000FF" },
    },
});
~~~~

### `AlignmentStyle`

Control horizontal and vertical alignment, wrapping, rotation, and indentation
with `AlignmentStyle` (`JsAlignmentStyle` in TypeScript).

| Field (Rust / TS)                | Rust Type                 | TS Type    | Description                                           |
| -------------------------------- | ------------------------- | ---------- | ----------------------------------------------------- |
| `horizontal`                     | `Option<HorizontalAlign>` | `string?`  | Horizontal alignment                                  |
| `vertical`                       | `Option<VerticalAlign>`   | `string?`  | Vertical alignment                                    |
| `wrap_text` / `wrapText`         | `bool`                    | `boolean?` | Wrap text within the cell                             |
| `text_rotation` / `textRotation` | `Option<u32>`             | `number?`  | Rotation from `0` to `180`, or `255` for stacked text |
| `indent`                         | `Option<u32>`             | `number?`  | Indentation level, up to `250`                        |
| `shrink_to_fit` / `shrinkToFit`  | `bool`                    | `boolean?` | Shrink text to fit column width                       |

The `HorizontalAlign` enum (`horizontal` in TypeScript) accepts these values:

 -  `HorizontalAlign::General` / `"general"`
 -  `HorizontalAlign::Left` / `"left"`
 -  `HorizontalAlign::Center` / `"center"`
 -  `HorizontalAlign::Right` / `"right"`
 -  `HorizontalAlign::Fill` / `"fill"`
 -  `HorizontalAlign::Justify` / `"justify"`
 -  `HorizontalAlign::CenterContinuous` / `"centerContinuous"`
 -  `HorizontalAlign::Distributed` / `"distributed"`

The `VerticalAlign` enum (`vertical` in TypeScript) accepts these values:

 -  `VerticalAlign::Top` / `"top"`
 -  `VerticalAlign::Center` / `"center"`
 -  `VerticalAlign::Bottom` / `"bottom"`
 -  `VerticalAlign::Justify` / `"justify"`
 -  `VerticalAlign::Distributed` / `"distributed"`

### `NumFmtStyle`

Number formats control how numeric and date values are rendered in cells.

| Field (Rust / TS)          | Rust Type             | TS Type   | Description                                                                                                  |
| -------------------------- | --------------------- | --------- | ------------------------------------------------------------------------------------------------------------ |
| `num_fmt` / `numFmtId`     | `Option<NumFmtStyle>` | `number?` | Rust `NumFmtStyle` enum, or built-in format ID in TypeScript                                                 |
| `num_fmt` / `customNumFmt` | `Option<NumFmtStyle>` | `string?` | Custom format code string, refused when Excel cannot open it; takes precedence over `numFmtId` in TypeScript |

**Rust:**

~~~~ rust
use sheetkit::style::NumFmtStyle;

// Built-in format by ID
let pct = NumFmtStyle::Builtin(9); // 0%

// Custom format string
let decimal = NumFmtStyle::Custom("#,##0.00".to_string());
~~~~

**TypeScript:**

~~~~ typescript
// Built-in format
wb.addStyle({ numFmtId: 9 }); // 0%

// Custom format (takes precedence if numFmtId is also provided)
wb.addStyle({ customNumFmt: "#,##0.00" });
~~~~

The table below lists commonly used built-in number format IDs.

| ID   | Format Code     | Description                           |
| ---- | --------------- | ------------------------------------- |
| `0`  | `General`       | General                               |
| `1`  | `0`             | Integer                               |
| `2`  | `0.00`          | Two decimal places                    |
| `3`  | `#,##0`         | Thousands separator                   |
| `4`  | `#,##0.00`      | Thousands separator with two decimals |
| `9`  | `0%`            | Percentage                            |
| `10` | `0.00%`         | Percentage with two decimals          |
| `11` | `0.00E+00`      | Scientific notation                   |
| `14` | `m/d/yyyy`      | Date                                  |
| `15` | `d-mmm-yy`      | Date                                  |
| `20` | `h:mm`          | Time                                  |
| `21` | `h:mm:ss`       | Time with seconds                     |
| `22` | `m/d/yyyy h:mm` | Date and time                         |
| `49` | `@`             | Text                                  |

### `ProtectionStyle`

Control whether cells can be edited or whether their formulas are hidden with
`ProtectionStyle` (`JsProtectionStyle` in TypeScript).

| Field (Rust / TS) | Rust Type | TS Type    | Description                                                 |
| ----------------- | --------- | ---------- | ----------------------------------------------------------- |
| `locked`          | `bool`    | `boolean?` | Lock the cell (defaults to `true` in TypeScript)            |
| `hidden`          | `bool`    | `boolean?` | Hide formulas in protected sheet view (defaults to `false`) |

> Cell protection takes effect only when sheet protection is enabled on the
> worksheet.
