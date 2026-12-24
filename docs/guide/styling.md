Styling
=======

Styles define how cells look and format their values. You register a style
definition once to get a numeric style ID, then apply that ID to cells, rows,
or columns. Identical style definitions are deduplicated automatically.

A `Style` (`JsStyle` in TypeScript) combines any subset of six components:
font, fill, border, alignment, number format, and protection. See the
[Style API Reference](../api-reference/style.md) for exhaustive field tables
and built-in format IDs.


Style registration and deduplication
------------------------------------

Call `add_style` (`addStyle` in TypeScript) to register a style definition,
then pass the returned ID to `set_cell_style` (`setCellStyle`),
`set_row_style`, or `set_col_style`.

### Rust

Register a style with `Style` and apply it to cell `A1`.

~~~~ rust
use sheetkit::{
    AlignmentStyle, BorderLineStyle, BorderSideStyle, BorderStyle, FillStyle, FontStyle,
    HorizontalAlign, PatternType, Style, StyleColor, VerticalAlign, Workbook,
};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Register a style
    let style_id = wb.add_style(&Style {
        font: Some(FontStyle {
            name: Some("Arial".into()),
            size: Some(14.0),
            bold: true,
            color: Some(StyleColor::Rgb("#FFFFFF".into())),
            ..Default::default()
        }),
        fill: Some(FillStyle {
            pattern: PatternType::Solid,
            fg_color: Some(StyleColor::Rgb("#4472C4".into())),
            bg_color: None,
            gradient: None,
        }),
        border: Some(BorderStyle {
            bottom: Some(BorderSideStyle {
                style: BorderLineStyle::Thin,
                color: Some(StyleColor::Rgb("#000000".into())),
            }),
            ..Default::default()
        }),
        alignment: Some(AlignmentStyle {
            horizontal: Some(HorizontalAlign::Center),
            vertical: Some(VerticalAlign::Center),
            wrap_text: true,
            ..Default::default()
        }),
        ..Default::default()
    })?;

    // Apply the style to a cell
    wb.set_cell_style("Sheet1", "A1", style_id)?;

    // Read the style ID of a cell (None if default)
    let current_style: Option<u32> = wb.get_cell_style("Sheet1", "A1")?;
    println!("Style ID: {:?}", current_style);

    Ok(())
}
~~~~

### TypeScript

Pass a plain `JsStyle` object to `addStyle` and apply the returned numeric ID
with `setCellStyle`.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Register a style
const styleId = wb.addStyle({
  font: {
    name: 'Arial',
    size: 14,
    bold: true,
    color: '#FFFFFF',
  },
  fill: {
    pattern: 'solid',
    fgColor: '#4472C4',
  },
  border: {
    bottom: { style: 'thin', color: '#000000' },
  },
  alignment: {
    horizontal: 'center',
    vertical: 'center',
    wrapText: true,
  },
});

// Apply the style to a cell
wb.setCellStyle('Sheet1', 'A1', styleId);

// Read the style ID of a cell (null if default)
const currentStyle: number | null = wb.getCellStyle('Sheet1', 'A1');
console.log('Style ID:', currentStyle);
~~~~


Fonts
-----

`FontStyle` (`JsFontStyle` in TypeScript) sets the font family (`name`), point
`size`, boolean flags (`bold`, `italic`, `underline`, `strikethrough`), and
`color`.

Colors accept three forms across both languages:

 -  **RGB hex**: `StyleColor::Rgb("#FF0000".into())` in Rust, or `"#FF0000"` in
    TypeScript. Six or eight hex digits (`RRGGBB` or `AARRGGBB`) with or without
    `#` are accepted, and getters return eight upper-case digits
    (`"FFFF0000"`). Any other text is an error.
 -  **Theme index**: `StyleColor::Theme(1)` in Rust, or `"theme:1"` in
    TypeScript.
 -  **Indexed color**: `StyleColor::Indexed(8)` in Rust, or `"indexed:8"` in
    TypeScript.


Fills
-----

Cells support solid or patterned fills (`FillStyle`) and multi-stop gradient
fills (`GradientFillStyle`).

### Pattern fills

`FillStyle` (`JsFillStyle` in TypeScript) specifies a `pattern`, optional
foreground color (`fg_color` / `fgColor`), and optional background color
(`bg_color` / `bgColor`).

 -  **Rust `PatternType` variants**: `None`, `Solid`, `Gray125`, `DarkGray`,
    `MediumGray`, `LightGray`.
 -  **TypeScript camelCase strings**: `"none"`, `"solid"`, `"gray125"`,
    `"darkGray"`, `"mediumGray"`, `"lightGray"`.

### Gradient fills

In Rust, `FillStyle::gradient` accepts a `GradientFillStyle` for linear or path
gradients. Set `pattern` to `PatternType::None` and provide `stops` with
positions from `0.0` to `1.0`.

~~~~ rust
use sheetkit::{
    FillStyle, GradientFillStyle, GradientStop, GradientType, PatternType, Style, StyleColor,
    Workbook,
};

fn main() -> sheetkit::Result<()> {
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
                        color: StyleColor::Rgb("FFFFFFFF".into()),
                    },
                    GradientStop {
                        position: 1.0,
                        color: StyleColor::Rgb("FF4472C4".into()),
                    },
                ],
            }),
        }),
        ..Default::default()
    })?;

    wb.set_cell_style("Sheet1", "A1", style_id)?;
    Ok(())
}
~~~~

See the [Style API Reference](../api-reference/style.md) and
[Gradient Fill Reference](../api-reference/style.md#gradient-fill-rust-only)
for path gradient coordinates (`left`, `right`, `top`, `bottom`).


Borders
-------

`BorderStyle` (`JsBorderStyle` in TypeScript) configures up to five positions:
`left`, `right`, `top`, `bottom`, and `diagonal`. Each position takes a
`BorderSideStyle` with a line `style` and an optional `color`.

 -  **Rust `BorderLineStyle` variants**: `Thin`, `Medium`, `Thick`, `Dashed`,
    `Dotted`, `Double`, `Hair`, `MediumDashed`, `DashDot`, `MediumDashDot`,
    `DashDotDot`, `MediumDashDotDot`, `SlantDashDot`.
 -  **TypeScript camelCase strings**: `"thin"`, `"medium"`, `"thick"`,
    `"dashed"`, `"dotted"`, `"double"`, `"hair"`, `"mediumDashed"`,
    `"dashDot"`, `"mediumDashDot"`, `"dashDotDot"`, `"mediumDashDotDot"`,
    `"slantDashDot"`.


Alignment
---------

`AlignmentStyle` (`JsAlignmentStyle` in TypeScript) controls text placement
(`horizontal`, `vertical`), `wrap_text` (`wrapText`), `text_rotation`
(`textRotation`) from 0 to 180 degrees or 255 for stacked text, `indent` (up to
250), and `shrink_to_fit` (`shrinkToFit`).

 -  **Horizontal values**: `General`, `Left`, `Center`, `Right`, `Fill`,
    `Justify`, `CenterContinuous`, `Distributed` (camelCase strings in
    TypeScript, such as `"centerContinuous"`).
 -  **Vertical values**: `Top`, `Center`, `Bottom`, `Justify`, `Distributed`
    (camelCase strings in TypeScript, such as `"center"`).


Number formats
--------------

Number formats control how numeric and date values render as text without
modifying the stored cell value.

### Rust

Use `NumFmtStyle::Builtin` for standard Excel format IDs or
`NumFmtStyle::Custom` for format strings. A custom code that Excel cannot open
is an error; see
[Codes that Excel cannot open](../api-reference/cell.md#codes-that-excel-cannot-open).

~~~~ rust
use sheetkit::style::NumFmtStyle;
use sheetkit::{Style, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    // Built-in format (9 = 0%)
    let pct_style = wb.add_style(&Style {
        num_fmt: Some(NumFmtStyle::Builtin(9)),
        ..Default::default()
    })?;

    // Custom format string
    let currency_style = wb.add_style(&Style {
        num_fmt: Some(NumFmtStyle::Custom("#,##0.00".into())),
        ..Default::default()
    })?;

    wb.set_cell_style("Sheet1", "A1", pct_style)?;
    wb.set_cell_style("Sheet1", "B1", currency_style)?;
    Ok(())
}
~~~~

### TypeScript

Pass `numFmtId` for a built-in format ID or `customNumFmt` for a custom format
string on the style object.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Built-in format (9 = 0%)
const pctStyle = wb.addStyle({ numFmtId: 9 });

// Custom format string
const currencyStyle = wb.addStyle({ customNumFmt: '#,##0.00' });

wb.setCellStyle('Sheet1', 'A1', pctStyle);
wb.setCellStyle('Sheet1', 'B1', currencyStyle);
~~~~

See the [Style API Reference](../api-reference/style.md) for the table of
common built-in number format IDs.


Protection
----------

`ProtectionStyle` (`JsProtectionStyle` in TypeScript) sets `locked` (default
`true`) and `hidden` (hides formulas when sheet protection is enabled). These
flags take effect only after you enable sheet protection; see
[Security and interoperability](./security-and-interop.md).


Theme colors
------------

Resolve workbook theme color slots (`0` through `11`) with an optional tint
value (`-1.0` to `1.0`, where positive values lighten and negative values
darken).

Theme color indices map to the twelve standard slots: `0` (`lt1`), `1` (`dk1`),
`2` (`lt2`), `3` (`dk2`), `4`–`9` (`accent1`–`accent6`), `10` (`hlink`), and
`11` (`folHlink`).

### Rust

`get_theme_color` returns an `Option<String>` with an 8-digit ARGB hex string,
or `None` if the index is out of range.

~~~~ rust
use sheetkit::Workbook;

let wb = Workbook::new();

// Get accent1 color (no tint)
let color = wb.get_theme_color(4, None); // Some("FF4472C4")

// Lighten black (index 0) by 50%
let lightened = wb.get_theme_color(0, Some(0.5)); // Some("FF7F7F7F")

// Out of range returns None
let invalid = wb.get_theme_color(99, None); // None
~~~~

### TypeScript

`getThemeColor` returns an ARGB hex string or `null` when the index is out of
range.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Get accent1 color (no tint)
const color = wb.getThemeColor(4, null); // "FF4472C4"

// Lighten black by 50%
const lightened = wb.getThemeColor(0, 0.5); // "FF7F7F7F"

// Darken white by 50%
const darkened = wb.getThemeColor(1, -0.5); // "FF7F7F7F"

// Out of range returns null
const invalid = wb.getThemeColor(99, null); // null
~~~~

See [Theme Colors](../api-reference/advanced.md#theme-colors) in the Advanced
API Reference for default slot colors.


Rich text
---------

Rich text stores multiple independently formatted text runs inside a single
cell.

### Rust

Pass a `Vec<RichTextRun>` to `set_cell_rich_text`, and read it back with
`get_cell_rich_text`. Rich text cells also appear as `CellValue::RichString` in
`get_cell_value`, and `rich_text_to_plain` extracts the concatenated plain text.

~~~~ rust
use sheetkit::{RichTextRun, Workbook};

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();

    wb.set_cell_rich_text(
        "Sheet1",
        "A1",
        vec![
            RichTextRun {
                text: "Bold red".to_string(),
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
        ],
    )?;

    if let Some(runs) = wb.get_cell_rich_text("Sheet1", "A1")? {
        for run in &runs {
            println!("Text: {:?}, Bold: {}", run.text, run.bold);
        }
    }

    Ok(())
}
~~~~

### TypeScript

Pass an array of `JsRichTextRun` objects to `setCellRichText` and read them
back with `getCellRichText`.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

wb.setCellRichText('Sheet1', 'A1', [
  { text: 'Bold red', font: 'Arial', size: 14, bold: true, color: '#FF0000' },
  { text: ' normal text' },
]);

const runs = wb.getCellRichText('Sheet1', 'A1');
if (runs) {
  for (const run of runs) {
    console.log(`Text: ${run.text}, Bold: ${run.bold ?? false}`);
  }
}
~~~~

See [Rich Text](../api-reference/advanced.md#rich-text) in the Advanced API
Reference for `RichTextRun` field definitions and `rich_text_to_plain`.
