Images
======

Embed raster and vector images into worksheets and inspect or delete anchored
pictures.


Supported formats
-----------------

SheetKit supports 11 image formats. Format strings are matched
case-insensitively (for example, `"PNG"`, `"Svg"`, and `"TIFF"` are all
accepted).

| Format | Extensions    | MIME Type       |
| ------ | ------------- | --------------- |
| PNG    | `png`         | `image/png`     |
| JPEG   | `jpeg`, `jpg` | `image/jpeg`    |
| GIF    | `gif`         | `image/gif`     |
| BMP    | `bmp`         | `image/bmp`     |
| ICO    | `ico`         | `image/x-icon`  |
| TIFF   | `tiff`, `tif` | `image/tiff`    |
| SVG    | `svg`         | `image/svg+xml` |
| EMF    | `emf`         | `image/x-emf`   |
| EMZ    | `emz`         | `image/x-emz`   |
| WMF    | `wmf`         | `image/x-wmf`   |
| WMZ    | `wmz`         | `image/x-wmz`   |


Image operations
----------------

### `add_image(sheet, config)` / `addImage(sheet, config)`

Add an image to a worksheet anchored at the top-left corner of `from_cell`
(`fromCell` in TypeScript).

The following table lists the parameters for `add_image` and `addImage`.

| Parameter (Rust / TS) | Rust Type      | TS Type         | Description                                      |
| --------------------- | -------------- | --------------- | ------------------------------------------------ |
| `sheet`               | `&str`         | `string`        | Target worksheet name                            |
| `config`              | `&ImageConfig` | `JsImageConfig` | Image bytes, format, anchor cell, and dimensions |

Add a PNG image anchored at `"B2"` in Rust.

~~~~ rust
use sheetkit::image::{ImageConfig, ImageFormat};
use sheetkit::Workbook;

let mut wb = Workbook::new();
let image_data = std::fs::read("logo.png")?;
let config = ImageConfig {
    data: image_data,
    format: ImageFormat::Png,
    from_cell: "B2".to_string(),
    width_px: 200,
    height_px: 100,
};
wb.add_image("Sheet1", &config)?;
~~~~

Add the same PNG image anchored at `"B2"` in TypeScript.

~~~~ typescript
import { readFileSync } from "node:fs";
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
const imageData = readFileSync("logo.png");
wb.addImage("Sheet1", {
    data: imageData,
    format: "png",
    fromCell: "B2",
    widthPx: 200,
    heightPx: 100,
});
~~~~

Returns `SheetNotFound` if `sheet` does not exist and `InvalidCellReference` if
`from_cell` is invalid. Passing empty image data or zero dimensions returns an
error, and passing an unrecognized format string in TypeScript (or to
`ImageFormat::from_extension` in Rust) returns `UnsupportedImageFormat`.

### `delete_picture(sheet, cell)` / `deletePicture(sheet, cell)`

Delete a picture anchored at `cell`. Searches both one-cell and two-cell
anchors, removes the drawing anchor and relationship entry, and deletes the
image media part and content type override if no other drawing references that
image. A linked picture can be deleted too, although `get_pictures` does not
list it because the file holds no data for it. Pictures inside a group belong
to the group and are neither listed nor deleted.

The following table lists the parameters for `delete_picture` and
`deletePicture`.

| Parameter (Rust / TS) | Rust Type | TS Type  | Description                               |
| --------------------- | --------- | -------- | ----------------------------------------- |
| `sheet`               | `&str`    | `string` | Target worksheet name                     |
| `cell`                | `&str`    | `string` | Anchor cell of the picture (e.g., `"B2"`) |

Delete the picture anchored at `"B2"` in Rust.

~~~~ rust
wb.delete_picture("Sheet1", "B2")?;
~~~~

Delete the same picture in TypeScript.

~~~~ typescript
wb.deletePicture("Sheet1", "B2");
~~~~

Returns `SheetNotFound` if `sheet` does not exist or `PictureNotFound` if no
picture is anchored at `cell`.

### `get_pictures(sheet, cell)` / `getPictures(sheet, cell)`

Retrieve all pictures anchored at `cell`. Returns `Vec<PictureInfo>` in Rust
and `JsPictureInfo[]` in TypeScript.

Each returned picture copies the image part it references. On untrusted
workbooks, copies of the same image part beyond the first count toward a 256
MiB per-call output budget. If the pictures at `cell` would exceed that budget,
the call fails with `resource_limit_exceeded` (operation `data_traverse`,
category `output`, dimension `output_bytes`) before copying any bytes.

The following table lists the parameters for `get_pictures` and `getPictures`.

| Parameter (Rust / TS) | Rust Type | TS Type  | Description                         |
| --------------------- | --------- | -------- | ----------------------------------- |
| `sheet`               | `&str`    | `string` | Target worksheet name               |
| `cell`                | `&str`    | `string` | Anchor cell to query (e.g., `"B2"`) |

Read all pictures anchored at `"B2"` in Rust.

~~~~ rust
let pictures = wb.get_pictures("Sheet1", "B2")?;
for pic in &pictures {
    println!(
        "Format: {}, Cell: {}, Size: {}x{}",
        pic.format.extension(),
        pic.cell,
        pic.width_px,
        pic.height_px
    );
    // pic.data holds the raw image bytes
}
~~~~

Read all pictures anchored at `"B2"` in TypeScript.

~~~~ typescript
const pictures = wb.getPictures("Sheet1", "B2");
for (const pic of pictures) {
    console.log(`Format: ${pic.format}, Cell: ${pic.cell}, Size: ${pic.widthPx}x${pic.heightPx}`);
    // pic.data is a Buffer holding the raw image bytes
}
~~~~

Returns `SheetNotFound` if `sheet` does not exist or `InvalidCellReference` if
`cell` is invalid.

### `get_picture_cells(sheet)` / `getPictureCells(sheet)`

List all anchor cell references that contain pictures on `sheet`. Returns
`Vec<String>` in Rust and `string[]` in TypeScript (for example,
`["A1", "B2", "D5"]`).

The following table lists the parameters for `get_picture_cells` and
`getPictureCells`.

| Parameter (Rust / TS) | Rust Type | TS Type  | Description           |
| --------------------- | --------- | -------- | --------------------- |
| `sheet`               | `&str`    | `string` | Target worksheet name |

List all cells with pictures on `Sheet1` in Rust.

~~~~ rust
let cells = wb.get_picture_cells("Sheet1")?;
for cell in &cells {
    println!("Picture at: {}", cell);
}
~~~~

List all cells with pictures on `Sheet1` in TypeScript.

~~~~ typescript
const cells = wb.getPictureCells("Sheet1");
for (const cell of cells) {
    console.log(`Picture at: ${cell}`);
}
~~~~

Returns `SheetNotFound` if `sheet` does not exist.


Configuration and return types
------------------------------

### `ImageConfig`

The `ImageConfig` struct (`JsImageConfig` in TypeScript) configures an image to
embed on a worksheet.

| Field (Rust / TS)        | Rust Type     | TS Type  | Description                                                |
| ------------------------ | ------------- | -------- | ---------------------------------------------------------- |
| `data`                   | `Vec<u8>`     | `Buffer` | Raw image bytes                                            |
| `format`                 | `ImageFormat` | `string` | Image format (see [Supported formats](#supported-formats)) |
| `from_cell` / `fromCell` | `String`      | `string` | Top-left anchor cell (e.g., `"B2"`)                        |
| `width_px` / `widthPx`   | `u32`         | `number` | Image width in pixels (must be greater than `0`)           |
| `height_px` / `heightPx` | `u32`         | `number` | Image height in pixels (must be greater than `0`)          |

### `PictureInfo`

The `PictureInfo` struct (`JsPictureInfo` in TypeScript) describes a picture
returned by `get_pictures` or `getPictures`.

| Field (Rust / TS)        | Rust Type     | TS Type  | Description                                                 |
| ------------------------ | ------------- | -------- | ----------------------------------------------------------- |
| `data`                   | `Vec<u8>`     | `Buffer` | Raw image bytes                                             |
| `format`                 | `ImageFormat` | `string` | Image format enum in Rust or extension string in TypeScript |
| `cell`                   | `String`      | `string` | Anchor cell reference (e.g., `"B2"`)                        |
| `width_px` / `widthPx`   | `u32`         | `number` | Image width in pixels                                       |
| `height_px` / `heightPx` | `u32`         | `number` | Image height in pixels                                      |
