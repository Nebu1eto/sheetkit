SVG rendering
=============

SheetKit renders a worksheet to a standalone SVG string for visual previews,
thumbnails, or embedding in web pages. The renderer builds the SVG from the
worksheet's cell values, styles, column widths, and row heights.


Basic usage
-----------

Open a workbook, pass `RenderOptions` (`JsRenderOptions` in TypeScript) to
`render_to_svg` (`renderToSvg`), and write the returned SVG string to disk.

### Rust

Call `wb.render_to_svg` with `RenderOptions` and propagate errors with `?`.

~~~~ rust
use std::fs;
use sheetkit::{RenderOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("report.xlsx")?;
    let svg = wb.render_to_svg(&RenderOptions {
        sheet_name: "Sheet1".to_string(),
        ..RenderOptions::default()
    })?;

    fs::write("preview.svg", svg)?;
    Ok(())
}
~~~~

### TypeScript

Place all imports at the top of the file, open the workbook with
`await Workbook.open`, and pass `JsRenderOptions` to `wb.renderToSvg`.

~~~~ typescript
import { writeFileSync } from 'node:fs';
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('report.xlsx');
const svg = wb.renderToSvg({ sheetName: 'Sheet1' });

writeFileSync('preview.svg', svg);
~~~~


Render options
--------------

The table below lists all fields on Rust `RenderOptions` and TypeScript
`JsRenderOptions`.

| Field (Rust / TS)                           | Rust Type        | TS Type    | Description                                                                                |
| ------------------------------------------- | ---------------- | ---------- | ------------------------------------------------------------------------------------------ |
| `sheet_name` / `sheetName`                  | `String`         | `string`   | Name of the sheet to render (required)                                                     |
| `range`                                     | `Option<String>` | `string?`  | Cell range to render (e.g., `"A1:F20"`); defaults to the used range when omitted or `None` |
| `show_gridlines` / `showGridlines`          | `bool`           | `boolean?` | Whether to draw gridlines between cells (default: `true`)                                  |
| `show_headers` / `showHeaders`              | `bool`           | `boolean?` | Whether to draw row and column headers (`A`, `B`, `1`, `2`) (default: `true`)              |
| `scale`                                     | `f64`            | `number?`  | Output scale factor, where `2.0` doubles dimensions (default: `1.0`)                       |
| `default_font_family` / `defaultFontFamily` | `String`         | `string?`  | Default font family for cell text (default: `"Arial"`)                                     |
| `default_font_size` / `defaultFontSize`     | `f64`            | `number?`  | Default font size in points (default: `11.0`)                                              |

Rendering uses dense traversal limits and enforces a `64 MiB` SVG output limit
on untrusted workbooks. To pass custom traversal limits, call
`wb.render_to_svg_with_limits` in Rust or pass a second `TraversalOptions`
argument to `wb.renderToSvg(options, traversal)` in TypeScript.


Rendering a sub-range
---------------------

Set `range` to render only a specific rectangular area instead of the entire
used range.

### Rust

Assign `range: Some("A1:D10".to_string())` on `RenderOptions`.

~~~~ rust
use sheetkit::{RenderOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("report.xlsx")?;
    let _svg = wb.render_to_svg(&RenderOptions {
        sheet_name: "Sheet1".to_string(),
        range: Some("A1:D10".to_string()),
        ..RenderOptions::default()
    })?;
    Ok(())
}
~~~~

### TypeScript

Pass `range: 'A1:D10'` in the options object.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('report.xlsx');
const svg = wb.renderToSvg({
  sheetName: 'Sheet1',
  range: 'A1:D10',
});
~~~~


Controlling visual output
-------------------------

Toggle headers and gridlines, or adjust `scale` to render at a higher
resolution.

### Rust

Disable headers and gridlines or double the output scale in `RenderOptions`.

~~~~ rust
use sheetkit::{RenderOptions, Workbook};

fn main() -> sheetkit::Result<()> {
    let wb = Workbook::open("report.xlsx")?;

    // Minimal rendering without headers or gridlines
    let _minimal = wb.render_to_svg(&RenderOptions {
        sheet_name: "Sheet1".to_string(),
        show_gridlines: false,
        show_headers: false,
        ..RenderOptions::default()
    })?;

    // High-resolution rendering (2x scale)
    let _svg_2x = wb.render_to_svg(&RenderOptions {
        sheet_name: "Sheet1".to_string(),
        scale: 2.0,
        ..RenderOptions::default()
    })?;

    Ok(())
}
~~~~

### TypeScript

Pass `showGridlines`, `showHeaders`, and `scale` in `JsRenderOptions`.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = await Workbook.open('report.xlsx');

// Minimal rendering without headers or gridlines
const minimal = wb.renderToSvg({
  sheetName: 'Sheet1',
  showGridlines: false,
  showHeaders: false,
});

// High-resolution rendering (2x scale)
const svg2x = wb.renderToSvg({
  sheetName: 'Sheet1',
  scale: 2,
});
~~~~


Low-level rendering function
----------------------------

In Rust, `sheetkit_core::render::render_to_svg` (and
`render_to_svg_with_limits`) renders directly from `WorksheetXml`,
`SharedStringTable`, and `StyleSheet` references when you do not hold a
`Workbook` instance.


Supported features
------------------

The SVG renderer supports the following worksheet elements and styles:

 -  Cell text values (strings, numbers, booleans, dates, and cached formula
    results)
 -  Column widths and row heights (explicit values and defaults)
 -  Font styles: bold, italic, underline, strikethrough, font color, font
    family, and font size
 -  Theme colors with their tint in fonts, fills, and borders
 -  Solid pattern cell fills
 -  Cell borders (left, right, top, and bottom) with line style and color
 -  Text alignment (horizontal: left, center, right; vertical: top, center,
    bottom)
 -  Row and column headers with background shading
 -  Configurable gridline visibility
 -  Output scaling via `scale`
 -  Sub-range rendering via `range`


Known limitations
-----------------

The renderer does not yet support the following worksheet features:

 -  Merged cells (rendered as individual cells)
 -  Conditional formatting (rule colors are not applied)
 -  Images and charts
 -  Rich text (per-run formatting inside a cell)
 -  Gradient fills
 -  Indexed colors (rendered as black) and tints on RGB colors (ignored)
 -  Number format display (raw values are shown, so a date appears as its serial
    number)
 -  Text wrapping and overflow
 -  Diagonal borders
 -  Hidden rows and columns
 -  Collapsed outline/group levels
