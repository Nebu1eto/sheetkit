Layout and views
================

Configure freeze panes, print layout, sheet display options, and sheet tab
visibility.


Freeze panes
------------

Freeze panes lock leading rows and columns so they stay visible while
scrolling. (`unset_panes` and `unsetPanes` also remove any pre-existing split
pane configuration loaded from a file.)

### `wb.set_panes(sheet, cell)` / `wb.setPanes(sheet, cell)`

Set freeze panes on `sheet`. The `cell` argument names the top-left cell of the
scrollable area:

 -  `"A2"` freezes row 1.
 -  `"B1"` freezes column A.
 -  `"B2"` freezes row 1 and column A.
 -  `"C3"` freezes rows 1–2 and columns A–B.

Passing `"A1"` returns an `InvalidCellReference` error because freezing at `A1`
has no effect.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_panes("Sheet1", "B2")?; // freeze row 1 and column A
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setPanes("Sheet1", "B2"); // freeze row 1 and column A
~~~~

### `wb.unset_panes(sheet)` / `wb.unsetPanes(sheet)`

Remove any freeze or split panes from `sheet`.

**Rust:**

~~~~ rust
wb.unset_panes("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
wb.unsetPanes("Sheet1");
~~~~

### `wb.get_panes(sheet)` / `wb.getPanes(sheet)`

Return the current freeze pane cell reference, or `None` (`null` in TypeScript)
if no panes are configured.

**Rust:**

~~~~ rust
let pane: Option<String> = wb.get_panes("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const pane: string | null = wb.getPanes("Sheet1");
~~~~


Page layout
-----------

Page layout settings control how a worksheet prints, including margins, paper
size, orientation, scaling, print options, headers and footers, and row page
breaks.

### `wb.set_page_margins(sheet, margins)` / `wb.setPageMargins(sheet, margins)`

Set page margins in inches. Every margin must be a finite number no less than
`0`; otherwise an `InvalidArgument` error is returned and the worksheet is
unchanged.

**Rust:**

~~~~ rust
use sheetkit::page_layout::PageMarginsConfig;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_page_margins("Sheet1", &PageMarginsConfig {
        left: 0.7,
        right: 0.7,
        top: 0.75,
        bottom: 0.75,
        header: 0.3,
        footer: 0.3,
    })?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setPageMargins("Sheet1", {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
});
~~~~

#### `PageMarginsConfig`

The table below lists all fields on `PageMarginsConfig` (`JsPageMargins` in
TypeScript) with their default values in inches:

| Field (Rust / TS)   | Rust Type | TS Type  | Description                              |
| ------------------- | --------- | -------- | ---------------------------------------- |
| `left` / `left`     | `f64`     | `number` | Left margin in inches (default `0.7`)    |
| `right` / `right`   | `f64`     | `number` | Right margin in inches (default `0.7`)   |
| `top` / `top`       | `f64`     | `number` | Top margin in inches (default `0.75`)    |
| `bottom` / `bottom` | `f64`     | `number` | Bottom margin in inches (default `0.75`) |
| `header` / `header` | `f64`     | `number` | Header margin in inches (default `0.3`)  |
| `footer` / `footer` | `f64`     | `number` | Footer margin in inches (default `0.3`)  |

### `wb.get_page_margins(sheet)` / `wb.getPageMargins(sheet)`

Return page margins for `sheet`, or Excel default values if margins were not
explicitly set.

**Rust:**

~~~~ rust
let margins = wb.get_page_margins("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const margins = wb.getPageMargins("Sheet1");
~~~~

### `wb.set_page_setup(sheet, orientation, paper_size, scale, fit_to_width, fit_to_height)` / `wb.setPageSetup(sheet, setup)`

Configure paper size, orientation, print scale, and fit-to-page options. Only
non-`None` (`undefined`) fields are updated; existing values for omitted fields
are preserved.

Setting a fit count turns on fit to page, and `scale` is then ignored in print,
also when you pass both. A count of `0` means as many pages as needed, and an
unset count means 1. Setting both counts to `0`, or setting `scale` without a
count, turns fit to page off again. The stored counts stay and apply again when
a later call sets a count. In TypeScript, an unknown orientation or paper size
throws.

**Rust:**

~~~~ rust
use sheetkit::page_layout::{Orientation, PaperSize};
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_page_setup(
        "Sheet1",
        Some(Orientation::Landscape),
        Some(PaperSize::A4),
        Some(100),
        Some(1),
        Some(1),
    )?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setPageSetup("Sheet1", {
    paperSize: "a4",
    orientation: "landscape",
    scale: 100,
    fitToWidth: 1,
    fitToHeight: 1,
});
~~~~

#### `PageSetup` options

The table below lists all fields accepted by `set_page_setup` and `JsPageSetup`:

| Field (Rust / TS)               | Rust Type             | TS Type   | Description                                                                      |
| ------------------------------- | --------------------- | --------- | -------------------------------------------------------------------------------- |
| `orientation` / `orientation`   | `Option<Orientation>` | `string?` | Page orientation (`"portrait"` or `"landscape"`)                                 |
| `paper_size` / `paperSize`      | `Option<PaperSize>`   | `string?` | Paper size identifier                                                            |
| `scale` / `scale`               | `Option<u32>`         | `number?` | Print scale percentage from `10` to `400`; other values return `InvalidArgument` |
| `fit_to_width` / `fitToWidth`   | `Option<u32>`         | `number?` | Number of pages wide, or `0` for as many as needed                               |
| `fit_to_height` / `fitToHeight` | `Option<u32>`         | `number?` | Number of pages tall, or `0` for as many as needed                               |

#### `Orientation` and `PaperSize`

Supported orientation and paper size values map between Rust enums and
TypeScript strings as shown below:

| Rust                     | TypeScript    | Description                |
| ------------------------ | ------------- | -------------------------- |
| `Orientation::Portrait`  | `"portrait"`  | Portrait orientation       |
| `Orientation::Landscape` | `"landscape"` | Landscape orientation      |
| `PaperSize::Letter`      | `"letter"`    | US Letter (OOXML code `1`) |
| `PaperSize::Tabloid`     | `"tabloid"`   | Tabloid (OOXML code `3`)   |
| `PaperSize::Legal`       | `"legal"`     | US Legal (OOXML code `5`)  |
| `PaperSize::A3`          | `"a3"`        | ISO A3 (OOXML code `8`)    |
| `PaperSize::A4`          | `"a4"`        | ISO A4 (OOXML code `9`)    |
| `PaperSize::A5`          | `"a5"`        | ISO A5 (OOXML code `11`)   |
| `PaperSize::B4`          | `"b4"`        | JIS B4 (OOXML code `12`)   |
| `PaperSize::B5`          | `"b5"`        | JIS B5 (OOXML code `13`)   |

### `wb.get_orientation` / `wb.get_paper_size` / `wb.get_page_setup_details` / `wb.getPageSetup(sheet)`

Read the current page setup values for `sheet`. Rust exposes three getters
(`get_orientation`, `get_paper_size`, and `get_page_setup_details`), while
TypeScript returns a single `JsPageSetup` object from `getPageSetup`.

**Rust:**

~~~~ rust
let orientation = wb.get_orientation("Sheet1")?;
let paper_size = wb.get_paper_size("Sheet1")?;
let (scale, fit_to_width, fit_to_height) = wb.get_page_setup_details("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const setup = wb.getPageSetup("Sheet1");
console.log(setup.paperSize, setup.orientation, setup.scale);
~~~~

### `wb.set_print_options(sheet, grid_lines, headings, h_centered, v_centered)` / `wb.setPrintOptions(sheet, opts)`

Set print options for gridlines, row/column headings, and page centering. Only
non-`None` (`undefined`) fields are applied.

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_print_options("Sheet1", Some(true), Some(false), Some(true), Some(false))?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setPrintOptions("Sheet1", {
    gridLines: true,
    headings: false,
    horizontalCentered: true,
    verticalCentered: false,
});
~~~~

#### `PrintOptions`

The table below lists all print option fields (`JsPrintOptions` in TypeScript):

| Field (Rust / TS)                   | Rust Type      | TS Type    | Description                                     |
| ----------------------------------- | -------------- | ---------- | ----------------------------------------------- |
| `grid_lines` / `gridLines`          | `Option<bool>` | `boolean?` | Print worksheet gridlines                       |
| `headings` / `headings`             | `Option<bool>` | `boolean?` | Print row and column headings                   |
| `h_centered` / `horizontalCentered` | `Option<bool>` | `boolean?` | Center printed content horizontally on the page |
| `v_centered` / `verticalCentered`   | `Option<bool>` | `boolean?` | Center printed content vertically on the page   |

### `wb.get_print_options(sheet)` / `wb.getPrintOptions(sheet)`

Return print options for `sheet`. Rust returns
`(Option<bool>, Option<bool>, Option<bool>, Option<bool>)`, and TypeScript
returns `JsPrintOptions`.

**Rust:**

~~~~ rust
let (grid_lines, headings, h_centered, v_centered) = wb.get_print_options("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const opts = wb.getPrintOptions("Sheet1");
~~~~

### `wb.set_header_footer(sheet, header, footer)` / `wb.setHeaderFooter(sheet, header?, footer?)`

Set header and footer print text. Pass `None` (`undefined` or `null` in
TypeScript) to leave either field unchanged.

Header and footer strings support standard Excel formatting codes:

 -  `&L` left section
 -  `&C` center section
 -  `&R` right section
 -  `&P` current page number
 -  `&N` total page count
 -  `&D` current date
 -  `&T` current time
 -  `&F` workbook file name
 -  `&A` worksheet tab name

**Rust:**

~~~~ rust
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_header_footer(
        "Sheet1",
        Some("&C&A - Monthly Report"),
        Some("&LPage &P of &N&R&D"),
    )?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setHeaderFooter(
    "Sheet1",
    "&C&A - Monthly Report",
    "&LPage &P of &N&R&D",
);
~~~~

### `wb.get_header_footer(sheet)` / `wb.getHeaderFooter(sheet)`

Return the header and footer strings for `sheet`.

**Rust:**

~~~~ rust
let (header, footer) = wb.get_header_footer("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const result = wb.getHeaderFooter("Sheet1");
console.log(result.header, result.footer);
~~~~

### `wb.insert_page_break(sheet, row)` / `wb.insertPageBreak(sheet, row)`

Insert a horizontal page break before the 1-based `row`. Calling this when a
break already exists at `row` is a no-op.

**Rust:**

~~~~ rust
wb.insert_page_break("Sheet1", 20)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.insertPageBreak("Sheet1", 20);
~~~~

### `wb.get_page_breaks(sheet)` / `wb.getPageBreaks(sheet)`

Return all 1-based row page break positions on `sheet`.

**Rust:**

~~~~ rust
let breaks: Vec<u32> = wb.get_page_breaks("Sheet1")?;
~~~~

**TypeScript:**

~~~~ typescript
const breaks: number[] = wb.getPageBreaks("Sheet1");
~~~~

### `wb.remove_page_break(sheet, row)` / `wb.removePageBreak(sheet, row)`

Remove a horizontal page break at the 1-based `row`. Calling this when no break
exists at `row` is a no-op.

**Rust:**

~~~~ rust
wb.remove_page_break("Sheet1", 20)?;
~~~~

**TypeScript:**

~~~~ typescript
wb.removePageBreak("Sheet1", 20);
~~~~


Sheet view options
------------------

Sheet view options control how a worksheet renders in the Excel UI, including
gridlines, formula display, headers, zoom level, view mode, and top-left scroll
cell. Updating view options does not alter existing freeze pane settings.

### `wb.set_sheet_view_options(sheet, options)` / `wb.setSheetViewOptions(sheet, options)`

Apply display options to `sheet`. Only non-`None` (`undefined`) fields are
changed; existing values for omitted fields are preserved. Zoom values outside
`10`–`400` return an `InvalidArgument` error.

**Rust:**

~~~~ rust
use sheetkit::sheet::{SheetViewOptions, ViewMode};
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options("Sheet1", &SheetViewOptions {
        show_gridlines: Some(false),
        show_formulas: Some(true),
        zoom_scale: Some(150),
        view_mode: Some(ViewMode::PageBreak),
        top_left_cell: Some("C10".to_string()),
        ..Default::default()
    })?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.setSheetViewOptions("Sheet1", {
    showGridlines: false,
    showFormulas: true,
    zoomScale: 150,
    viewMode: "pageBreak",
    topLeftCell: "C10",
});
~~~~

### `wb.get_sheet_view_options(sheet)` / `wb.getSheetViewOptions(sheet)`

Return the current view options for `sheet`.

**Rust:**

~~~~ rust
let opts = wb.get_sheet_view_options("Sheet1")?;
println!("Zoom: {:?}", opts.zoom_scale);
~~~~

**TypeScript:**

~~~~ typescript
const opts = wb.getSheetViewOptions("Sheet1");
console.log("Zoom:", opts.zoomScale);
~~~~

### `SheetViewOptions`

The table below lists all fields on `SheetViewOptions` (`JsSheetViewOptions` in
TypeScript):

| Field (Rust / TS)                            | Rust Type          | TS Type    | Description                                                      |
| -------------------------------------------- | ------------------ | ---------- | ---------------------------------------------------------------- |
| `show_gridlines` / `showGridlines`           | `Option<bool>`     | `boolean?` | Display worksheet gridlines (default `true`)                     |
| `show_formulas` / `showFormulas`             | `Option<bool>`     | `boolean?` | Display formulas instead of calculated results (default `false`) |
| `show_row_col_headers` / `showRowColHeaders` | `Option<bool>`     | `boolean?` | Display row and column headers (default `true`)                  |
| `zoom_scale` / `zoomScale`                   | `Option<u32>`      | `number?`  | Zoom percentage from `10` to `400` (default `100`)               |
| `view_mode` / `viewMode`                     | `Option<ViewMode>` | `string?`  | Active worksheet view mode                                       |
| `top_left_cell` / `topLeftCell`              | `Option<String>`   | `string?`  | Top-left visible cell in the viewport (for example, `"A1"`)      |

### `ViewMode`

The table below lists all view modes in Rust and TypeScript. An unknown string
throws in TypeScript:

| Rust                   | TypeScript     | Description                   |
| ---------------------- | -------------- | ----------------------------- |
| `ViewMode::Normal`     | `"normal"`     | Normal editing view (default) |
| `ViewMode::PageBreak`  | `"pageBreak"`  | Page break preview            |
| `ViewMode::PageLayout` | `"pageLayout"` | Page layout view              |


Sheet visibility
----------------

Sheet visibility controls whether a sheet tab appears in the Excel UI. At least
one sheet in the workbook must remain visible at all times.

### `wb.set_sheet_visibility(sheet, visibility)` / `wb.setSheetVisibility(sheet, visibility)`

Set the visibility state of `sheet`. Returns an `InvalidArgument` error if
hiding `sheet` would leave no visible sheets in the workbook. Chart, dialog, and
macro sheets can be hidden and count as visible sheets.

When you hide the active sheet, the next visible sheet becomes active, or the
nearest visible one before it when none follows. Showing the sheet again does
not activate it.

**Rust:**

~~~~ rust
use sheetkit::sheet::SheetVisibility;
use sheetkit::Workbook;

fn main() -> sheetkit::Result<()> {
    let mut wb = Workbook::new();
    wb.new_sheet("Hidden")?;
    wb.set_sheet_visibility("Hidden", SheetVisibility::Hidden)?;

    wb.new_sheet("Secret")?;
    wb.set_sheet_visibility("Secret", SheetVisibility::VeryHidden)?;
    Ok(())
}
~~~~

**TypeScript:**

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.newSheet("Hidden");
wb.setSheetVisibility("Hidden", "hidden");

wb.newSheet("Secret");
wb.setSheetVisibility("Secret", "veryHidden");
~~~~

### `wb.get_sheet_visibility(sheet)` / `wb.getSheetVisibility(sheet)`

Return the current visibility state of `sheet`.

**Rust:**

~~~~ rust
use sheetkit::sheet::SheetVisibility;

let vis = wb.get_sheet_visibility("Hidden")?;
assert_eq!(vis, SheetVisibility::Hidden);
~~~~

**TypeScript:**

~~~~ typescript
const vis = wb.getSheetVisibility("Hidden"); // "hidden"
~~~~

### `SheetVisibility`

The table below lists all sheet visibility states:

| Rust                          | TypeScript     | Description                                                   |
| ----------------------------- | -------------- | ------------------------------------------------------------- |
| `SheetVisibility::Visible`    | `"visible"`    | Visible sheet tab (default)                                   |
| `SheetVisibility::Hidden`     | `"hidden"`     | Hidden sheet tab (can be unhidden in the editor UI)           |
| `SheetVisibility::VeryHidden` | `"veryHidden"` | Very hidden sheet tab (can only be unhidden programmatically) |
