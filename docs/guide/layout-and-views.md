Layout and views
================

Configure worksheet scrolling, print formatting, display options, tab
visibility, defined names, and workbook metadata.


Freeze and split panes
----------------------

Lock rows and columns so they stay visible while scrolling. The freeze cell
identifies the top-left cell of the scrollable area: `"A2"` freezes row 1,
`"B1"` freezes column A, and `"B2"` freezes both.

### Rust

Use `set_panes`, `get_panes`, and `unset_panes` to manage freeze panes on a
sheet.

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();

// Freeze the top row
wb.set_panes("Sheet1", "A2")?;

// Freeze the first column
wb.set_panes("Sheet1", "B1")?;

// Freeze both the top row and the first column
wb.set_panes("Sheet1", "B2")?;

// Read the current pane setting
let pane: Option<String> = wb.get_panes("Sheet1")?;

// Remove freeze panes
wb.unset_panes("Sheet1")?;
~~~~

### TypeScript

Use `setPanes`, `getPanes`, and `unsetPanes` on a `Workbook` instance.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Freeze the top row
wb.setPanes('Sheet1', 'A2');

// Freeze the first column
wb.setPanes('Sheet1', 'B1');

// Freeze both the top row and the first column
wb.setPanes('Sheet1', 'B2');

// Read the current pane setting
const pane: string | null = wb.getPanes('Sheet1');

// Remove freeze panes
wb.unsetPanes('Sheet1');
~~~~


Page layout
-----------

Control how a worksheet appears when printed by configuring margins, paper
size, orientation, print options, headers and footers, and row page breaks.

To fit a sheet on a number of pages, set `fit_to_width` or `fit_to_height`
(`fitToWidth` or `fitToHeight`). A count of `0` means as many pages as needed.
`scale` then has no effect in print until a later call sets `scale` without a
count.

### Rust

Configure print layout on a sheet using `sheetkit::page_layout` types and
workbook layout methods.

~~~~ rust
use sheetkit::page_layout::{Orientation, PageMarginsConfig, PaperSize};
use sheetkit::Workbook;

let mut wb = Workbook::new();

// Set margins in inches
wb.set_page_margins("Sheet1", &PageMarginsConfig {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
})?;

// Set paper size, orientation, and scale
wb.set_page_setup(
    "Sheet1",
    Some(Orientation::Landscape),
    Some(PaperSize::A4),
    Some(100),
    None,
    None,
)?;

// Configure print options (gridlines, headings, horizontal/vertical centering)
wb.set_print_options("Sheet1", Some(true), Some(false), Some(true), Some(false))?;
let (grid_lines, headings, h_centered, v_centered) = wb.get_print_options("Sheet1")?;

// Set header and footer text
wb.set_header_footer("Sheet1", Some("&CMonthly Report"), Some("&LPage &P of &N"))?;

// Manage horizontal page breaks (1-based row number)
wb.insert_page_break("Sheet1", 20)?;
let breaks: Vec<u32> = wb.get_page_breaks("Sheet1")?;
wb.remove_page_break("Sheet1", 20)?;
~~~~

### TypeScript

Configure the same page layout settings with object options in TypeScript.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Set margins in inches
wb.setPageMargins('Sheet1', {
    left: 0.7,
    right: 0.7,
    top: 0.75,
    bottom: 0.75,
    header: 0.3,
    footer: 0.3,
});

// Set paper size, orientation, and scale
wb.setPageSetup('Sheet1', {
    paperSize: 'a4',
    orientation: 'landscape',
    scale: 100,
});

// Configure print options
wb.setPrintOptions('Sheet1', {
    gridLines: true,
    headings: false,
    horizontalCentered: true,
    verticalCentered: false,
});
const printOpts = wb.getPrintOptions('Sheet1');

// Set header and footer text
wb.setHeaderFooter('Sheet1', '&CMonthly Report', '&LPage &P of &N');

// Manage horizontal page breaks (1-based row number)
wb.insertPageBreak('Sheet1', 20);
const breaks: number[] = wb.getPageBreaks('Sheet1');
wb.removePageBreak('Sheet1', 20);
~~~~


Sheet view options
------------------

Sheet view options control how a worksheet renders on screen, including
gridlines, formula display, zoom percentage (10–400), view mode (`"normal"`,
`"pageBreak"`, or `"pageLayout"`), and the top-left visible cell. Updating view
options does not alter existing freeze pane settings.

For all `SheetViewOptions` and `ViewMode` fields, see
[Layout and views API reference](../api-reference/layout-and-views.md).

### Rust

Use `SheetViewOptions` and `ViewMode` to read and update display settings.

~~~~ rust
use sheetkit::sheet::{SheetViewOptions, ViewMode};
use sheetkit::Workbook;

let mut wb = Workbook::new();

// Hide gridlines and set zoom to 150%
wb.set_sheet_view_options("Sheet1", &SheetViewOptions {
    show_gridlines: Some(false),
    zoom_scale: Some(150),
    ..Default::default()
})?;

// Switch to page break preview
wb.set_sheet_view_options("Sheet1", &SheetViewOptions {
    view_mode: Some(ViewMode::PageBreak),
    ..Default::default()
})?;

// Read current settings
let opts = wb.get_sheet_view_options("Sheet1")?;
~~~~

### TypeScript

Pass a `JsSheetViewOptions` object to `setSheetViewOptions` and read the
current state with `getSheetViewOptions`.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Hide gridlines and set zoom to 150%
wb.setSheetViewOptions('Sheet1', {
    showGridlines: false,
    zoomScale: 150,
});

// Switch to page break preview
wb.setSheetViewOptions('Sheet1', {
    viewMode: 'pageBreak',
});

// Read current settings
const opts = wb.getSheetViewOptions('Sheet1');
~~~~


Sheet visibility
----------------

Control whether worksheet tabs appear in spreadsheet applications. Each sheet
is `Visible` (default), `Hidden` (users can unhide it in the UI), or
`VeryHidden` (can only be unhidden programmatically). At least one sheet in a
workbook must stay visible.

For full error behavior and signatures, see
[Layout and views API reference](../api-reference/layout-and-views.md).

### Rust

Use `SheetVisibility` with `set_sheet_visibility` and `get_sheet_visibility`.

~~~~ rust
use sheetkit::sheet::SheetVisibility;
use sheetkit::Workbook;

let mut wb = Workbook::new();
wb.new_sheet("Config")?;
wb.new_sheet("Internal")?;

// Hide the Config sheet (users can unhide via Excel UI)
wb.set_sheet_visibility("Config", SheetVisibility::Hidden)?;

// Mark Internal as very hidden (code only)
wb.set_sheet_visibility("Internal", SheetVisibility::VeryHidden)?;

// Check visibility
let vis = wb.get_sheet_visibility("Config")?;
assert_eq!(vis, SheetVisibility::Hidden);

// Make visible again
wb.set_sheet_visibility("Config", SheetVisibility::Visible)?;
~~~~

### TypeScript

Pass `'visible'`, `'hidden'`, or `'veryHidden'` to `setSheetVisibility`.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();
wb.newSheet('Config');
wb.newSheet('Internal');

// Hide sheets
wb.setSheetVisibility('Config', 'hidden');
wb.setSheetVisibility('Internal', 'veryHidden');

// Check visibility
const vis = wb.getSheetVisibility('Config'); // 'hidden'

// Make visible again
wb.setSheetVisibility('Config', 'visible');
~~~~


Defined names
-------------

Defined names assign a readable identifier to a cell range or formula. Names
can be workbook-scoped (available across all sheets) or sheet-scoped (available
only on one sheet).

For validation rules and struct details, see
[Defined names API reference](../api-reference/advanced.md#defined-names).

### Rust

Manage defined names with `set_defined_name`, `get_defined_name`,
`get_all_defined_names`, and `delete_defined_name`.

~~~~ rust
use sheetkit::Workbook;

let mut wb = Workbook::new();

// Workbook-scoped name
wb.set_defined_name("SalesTotal", "Sheet1!$B$10", None, None)?;

// Sheet-scoped name with a comment
wb.set_defined_name(
    "LocalRange",
    "Sheet1!$A$1:$D$10",
    Some("Sheet1"),
    Some("Local data range"),
)?;

// Read a defined name
if let Some(info) = wb.get_defined_name("SalesTotal", None)? {
    println!("Value: {}", info.value);
}

// List all defined names
let names = wb.get_all_defined_names();

// Delete a defined name
wb.delete_defined_name("SalesTotal", None)?;
~~~~

### TypeScript

Pass a configuration object to `setDefinedName`, and pass `null` or omit the
scope argument for workbook-scoped lookups and deletions.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Workbook-scoped name
wb.setDefinedName({
    name: 'SalesTotal',
    value: 'Sheet1!$B$10',
});

// Sheet-scoped name with a comment
wb.setDefinedName({
    name: 'LocalRange',
    value: 'Sheet1!$A$1:$D$10',
    scope: 'Sheet1',
    comment: 'Local data range',
});

// Read a defined name (null = workbook scope)
const info = wb.getDefinedName('SalesTotal', null);

// List all defined names
const names = wb.getDefinedNames();

// Delete a defined name
wb.deleteDefinedName('SalesTotal', null);
~~~~


Document properties
-------------------

Read and write workbook metadata across three categories: core properties
(title, author, timestamps), application properties (application name, company,
version), and custom key-value properties.

For complete type details, see
[Document properties API reference](../api-reference/advanced.md#document-properties).

### Rust

Use `DocProperties`, `AppProperties`, and `CustomPropertyValue` to update and
query metadata.

~~~~ rust
use sheetkit::{AppProperties, CustomPropertyValue, DocProperties, Workbook};

let mut wb = Workbook::new();

// Core document properties
wb.set_doc_props(DocProperties {
    title: Some("Annual Report".into()),
    creator: Some("SheetKit".into()),
    description: Some("Financial data for 2025".into()),
    ..Default::default()
});
let props = wb.get_doc_props();

// Application properties
wb.set_app_props(AppProperties {
    application: Some("SheetKit".into()),
    company: Some("Acme Corp".into()),
    ..Default::default()
});
let app_props = wb.get_app_props();

// Custom properties (string, integer, float, boolean, or datetime)
wb.set_custom_property("Project", CustomPropertyValue::String("SheetKit".into()));
wb.set_custom_property("Version", CustomPropertyValue::Int(1));
wb.set_custom_property("Released", CustomPropertyValue::Bool(false));

let val = wb.get_custom_property("Project");
let deleted = wb.delete_custom_property("Version");
~~~~

### TypeScript

Pass plain objects for core and application properties, and pass string,
number, or boolean values directly to `setCustomProperty`. A number must be
finite.

~~~~ typescript
import { Workbook } from '@sheetkit/node';

const wb = new Workbook();

// Core document properties
wb.setDocProps({
    title: 'Annual Report',
    creator: 'SheetKit',
    description: 'Financial data for 2025',
});
const props = wb.getDocProps();

// Application properties
wb.setAppProps({
    application: 'SheetKit',
    company: 'Acme Corp',
});
const appProps = wb.getAppProps();

// Custom properties (string, number, or boolean)
wb.setCustomProperty('Project', 'SheetKit');
wb.setCustomProperty('Version', 1);
wb.setCustomProperty('Released', false);

const val = wb.getCustomProperty('Project');       // string | number | boolean | null
const deleted: boolean = wb.deleteCustomProperty('Version');
~~~~

### Core properties fields

The table below lists all fields on `DocProperties` / `JsDocProperties`.

| Field (Rust / TS)                     | Rust Type        | TS Type   | Description                            |
| ------------------------------------- | ---------------- | --------- | -------------------------------------- |
| `title`                               | `Option<String>` | `string?` | Document title                         |
| `subject`                             | `Option<String>` | `string?` | Document subject                       |
| `creator`                             | `Option<String>` | `string?` | Author name                            |
| `keywords`                            | `Option<String>` | `string?` | Search keywords                        |
| `description`                         | `Option<String>` | `string?` | Document description                   |
| `last_modified_by` / `lastModifiedBy` | `Option<String>` | `string?` | Last editor                            |
| `revision`                            | `Option<String>` | `string?` | Revision number                        |
| `created`                             | `Option<String>` | `string?` | Creation timestamp (ISO 8601)          |
| `modified`                            | `Option<String>` | `string?` | Last modification timestamp (ISO 8601) |
| `category`                            | `Option<String>` | `string?` | Document category                      |
| `content_status` / `contentStatus`    | `Option<String>` | `string?` | Content status                         |

### Application properties fields

The table below lists all fields on `AppProperties` / `JsAppProperties`.

| Field (Rust / TS)              | Rust Type        | TS Type   | Description             |
| ------------------------------ | ---------------- | --------- | ----------------------- |
| `application`                  | `Option<String>` | `string?` | Application name        |
| `doc_security` / `docSecurity` | `Option<u32>`    | `number?` | Document security level |
| `company`                      | `Option<String>` | `string?` | Company name            |
| `app_version` / `appVersion`   | `Option<String>` | `string?` | Application version     |
| `manager`                      | `Option<String>` | `string?` | Manager name            |
| `template`                     | `Option<String>` | `string?` | Template name           |
