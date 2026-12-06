SheetKit API Reference
======================

This reference documents every public method, type, and configuration option in
the `sheetkit` Rust crate and the `@sheetkit/node` TypeScript package. Each
section provides code examples under `**Rust:**` and `**TypeScript:**` headings.

For task-oriented walkthroughs, see the [User Guide](../guide/index.md).


Reference by topic
------------------

The API reference spans 17 topic pages grouped by workflow area.

### Core operations

These pages cover workbook lifecycle, sheet management, cell values, and
row/column manipulation.

 -  **[Workbook I/O](./workbook.md)**: Create, open, and save `.xlsx`, `.xlsm`,
    `.xltx`, `.xltm`, and `.xlam` files, read and write buffers, manage trust
    levels and resource limits, configure `OpenOptions` and `SaveOptions`,
    detect or set `WorkbookFormat`, and preserve VBA projects.
 -  **[Sheet management](./sheet.md)**: Create, delete, rename, copy, list, and
    activate sheets, and check Excel sheet-name constraints.
 -  **[Cell operations](./cell.md)**: Read and write cell values, convert
    `CellValue` and `DateValue` types, format values, and inspect date
    detection rules.
 -  **[Row and column operations](./row-column.md)**: Insert, delete,
    duplicate, resize, hide, group, and style rows and columns, and iterate
    over rows and columns.

### Styling and formatting

This page covers cell styling primitives and gradient fills.

 -  **[Styles](./style.md)**: Define and apply fonts, solid and gradient fills,
    borders, alignment, number formats, and cell protection.

### Content and visualization

These pages cover charts, images, geometric shapes, slicers, and form controls.

 -  **[Charts](./chart.md)**: Create and configure 57 chart types
    (`ChartConfig`, `ChartSeries`, `View3DConfig`) with custom titles, legends,
    axes, and 3D views.
 -  **[Images](./image.md)**: Insert images in 11 formats (PNG, JPEG, GIF, BMP,
    ICO, TIFF, SVG, EMF, EMZ, WMF, WMZ), control anchoring and size
    (`ImageConfig`), and retrieve `PictureInfo` metadata.
 -  **[Shapes](./shape.md)**: Add preset geometric shapes (`ShapeType`,
    `ShapeConfig`) with custom position, size, fill, border, and text content.
 -  **[Slicers](./slicer.md)**: Add visual filters for Excel tables
    (`SlicerConfig`) and inspect `SlicerInfo` metadata and item selection.
 -  **[Form controls](./form-control.md)**: Add interactive buttons, check
    boxes, option buttons, spin buttons, scroll bars, group boxes, and labels
    (`FormControlConfig`, `FormControlInfo`) with cell links and macro bindings.

### Data features and formulas

These pages cover worksheet data structures, serialization utilities, and
formula evaluation.

 -  **[Data features](./data-features.md)**: Merge cells, manage hyperlinks,
    apply data validation and conditional formatting, add legacy comments,
    configure auto-filters and Excel tables, and convert data to or from JSON,
    CSV, and HTML.
 -  **[Formulas](./formula.md)**: Evaluate formulas across 164 built-in
    functions, configure `FormulaLimits` and `CellDataProvider`, and control
    whole-column/row references and blank-cell handling.

### Streaming and large files

This page covers streaming readers/writers and raw binary buffer transfers.

 -  **[Streaming and bulk transfer](./streaming-and-transfer.md)**: Generate
    large sheets with `StreamWriter`, read rows forward with
    `SheetStreamReader`, and transfer cell data in bulk using `getRowsBuffer`,
    `getRowsBufferV2`, `SheetData`, and `setSheetDataBuffer`.

### Security and layout

These pages cover file encryption, protection settings, print layout, and view
state.

 -  **[Security and protection](./security-and-protection.md)**: Encrypt and
    decrypt files with passwords, and configure workbook and sheet protection.
 -  **[Layout and views](./layout-and-views.md)**: Configure freeze and split
    panes, page layout and print settings, sheet view options (gridlines, zoom,
    formula display), and sheet visibility.

### Errors and advanced features

These pages cover structured error handling, workbook metadata, pivot tables,
sparklines, and utility helpers.

 -  **[Errors and limits](./errors.md)**: Handle all 50 Rust `Error` variants,
    `ResourceLimitError`, and `isResourceLimitError` in TypeScript.
 -  **[Advanced features](./advanced.md)**: Configure defined names, document
    properties, pivot tables, sparklines, theme colors, rich text, threaded
    comments, VBA project extraction, and Rust date and cell-reference
    utilities.
