Charts
======

Charts render data from cell ranges across 57 chart types and are anchored
between two cells (the top-left and bottom-right corners of the chart area).


Chart operations
----------------

### `add_chart(sheet, from_cell, to_cell, config)` / `addChart(sheet, fromCell, toCell, config)`

Add a chart to a worksheet, anchored between `from_cell` and `to_cell`.

The following table lists the parameters for `add_chart` and `addChart`.

| Parameter (Rust / TS)    | Rust Type      | TS Type         | Description                              |
| ------------------------ | -------------- | --------------- | ---------------------------------------- |
| `sheet`                  | `&str`         | `string`        | Target worksheet name                    |
| `from_cell` / `fromCell` | `&str`         | `string`        | Top-left anchor cell (e.g., `"D1"`)      |
| `to_cell` / `toCell`     | `&str`         | `string`        | Bottom-right anchor cell (e.g., `"K15"`) |
| `config`                 | `&ChartConfig` | `JsChartConfig` | Chart configuration                      |

Add a column chart to `Sheet1` in Rust.

~~~~ rust
use sheetkit::{ChartConfig, ChartSeries, ChartType, Workbook};

let mut wb = Workbook::new();
let config = ChartConfig {
    chart_type: ChartType::Col,
    title: Some("Quarterly Sales".to_string()),
    series: vec![ChartSeries {
        name: "Revenue".to_string(),
        categories: "Sheet1!$A$2:$A$5".to_string(),
        values: "Sheet1!$B$2:$B$5".to_string(),
        x_values: None,
        bubble_sizes: None,
    }],
    show_legend: true,
    view_3d: None,
};
wb.add_chart("Sheet1", "D1", "K15", &config)?;
~~~~

Add the same column chart in TypeScript.

~~~~ typescript
import { Workbook } from "@sheetkit/node";

const wb = new Workbook();
wb.addChart("Sheet1", "D1", "K15", {
    chartType: "col",
    title: "Quarterly Sales",
    series: [{
        name: "Revenue",
        categories: "Sheet1!$A$2:$A$5",
        values: "Sheet1!$B$2:$B$5",
    }],
    showLegend: true,
});
~~~~

Returns `SheetNotFound` if `sheet` does not exist, `InvalidCellReference` if
`from_cell` or `to_cell` is invalid, and `InvalidArgument` if a stock chart
receives the wrong number of series. In Node.js, `chartType` must be one of the
supported values; unknown strings and out-of-range `view3D` integers return an
error.

### `delete_chart(sheet, cell)` / `deleteChart(sheet, cell)`

Delete a chart anchored at `cell`. This removes the chart data, drawing anchor,
relationship entry, and content type override. When another drawing still
references the same chart part, only the anchor and that drawing's relationship
are removed while the chart part stays intact.

The following table lists the parameters for `delete_chart` and `deleteChart`.

| Parameter (Rust / TS) | Rust Type | TS Type  | Description                             |
| --------------------- | --------- | -------- | --------------------------------------- |
| `sheet`               | `&str`    | `string` | Target worksheet name                   |
| `cell`                | `&str`    | `string` | Anchor cell of the chart (e.g., `"D1"`) |

Delete a chart anchored at `"D1"` in Rust.

~~~~ rust
wb.delete_chart("Sheet1", "D1")?;
~~~~

Delete the same chart in TypeScript.

~~~~ typescript
wb.deleteChart("Sheet1", "D1");
~~~~

Returns `SheetNotFound` if `sheet` does not exist or `ChartNotFound` if no
chart is anchored at `cell`.

### Charts and edits of rows, columns, and sheets

Inserting, removing, and duplicating rows or columns shifts series references
for every chart pointing to the edited sheet, and renaming or deleting a sheet
changes them as well. Updated fields include series names, categories, values,
X values, Y values, and bubble sizes.

This behavior applies to both charts added with `add_chart` and charts read
from an existing file. For file-loaded charts, only those reference strings
change while the rest of the chart part is saved byte for byte. Charts that do
not reference the edited sheet remain unchanged. If a chart part cannot be read
or rewritten, the edit fails and leaves the workbook unchanged.

Chart title references, multi-level category references, data label ranges,
error bar ranges, and Excel 2013 extension references are not updated. Deleting
the entire category column of a series writes `#REF!` into its category
reference. See
[Known Limitations](../guide/known-limitations.md#structural-edits).

Newly serialized chart parts use a `c:chartSpace` root, and drawing parts use
an `xdr:wsDr` root. Parts saved from retained raw XML keep their original
roots, including legacy unprefixed roots. SheetKit reads both root forms.


Configuration reference
-----------------------

### `ChartConfig`

The `ChartConfig` struct (`JsChartConfig` in TypeScript) defines the chart
type, title, series list, legend visibility, and optional 3D view settings.

| Field (Rust / TS)            | Rust Type              | TS Type           | Description                                                         |
| ---------------------------- | ---------------------- | ----------------- | ------------------------------------------------------------------- |
| `chart_type` / `chartType`   | `ChartType`            | `string`          | Chart type (see [Supported chart types](#supported-chart-types-57)) |
| `title`                      | `Option<String>`       | `string?`         | Optional chart title                                                |
| `series`                     | `Vec<ChartSeries>`     | `JsChartSeries[]` | Data series list                                                    |
| `show_legend` / `showLegend` | `bool`                 | `boolean?`        | Show legend (defaults to `true` in TypeScript)                      |
| `view_3d` / `view3D`         | `Option<View3DConfig>` | `JsView3DConfig?` | Optional 3D rotation and perspective settings                       |

### `ChartSeries`

The `ChartSeries` struct (`JsChartSeries` in TypeScript) describes one data
series in the chart.

| Field (Rust / TS)              | Rust Type        | TS Type   | Description                                                  |
| ------------------------------ | ---------------- | --------- | ------------------------------------------------------------ |
| `name`                         | `String`         | `string`  | Series name or cell reference (required)                     |
| `categories`                   | `String`         | `string`  | Category axis range, such as `"Sheet1!$A$2:$A$5"` (required) |
| `values`                       | `String`         | `string`  | Value axis range, such as `"Sheet1!$B$2:$B$5"` (required)    |
| `x_values` / `xValues`         | `Option<String>` | `string?` | X-axis values for scatter and bubble charts (optional)       |
| `bubble_sizes` / `bubbleSizes` | `Option<String>` | `string?` | Bubble size range for bubble charts (optional)               |

### `View3DConfig`

The `View3DConfig` struct (`JsView3DConfig` in TypeScript) configures 3D camera
angles and perspective. When omitted on a 3D chart type, Excel-compatible
defaults are populated automatically.

A contour chart is a surface seen from above. For `contour` and
`wireframeContour`, fields that you leave out keep that view, and another
`rot_x` / `rotX` turns the chart into a surface in 3D.

| Field (Rust / TS)                     | Rust Type      | TS Type    | Description                                           |
| ------------------------------------- | -------------- | ---------- | ----------------------------------------------------- |
| `rot_x` / `rotX`                      | `Option<i32>`  | `number?`  | X-axis rotation angle in degrees                      |
| `rot_y` / `rotY`                      | `Option<i32>`  | `number?`  | Y-axis rotation angle in degrees                      |
| `depth_percent` / `depthPercent`      | `Option<u32>`  | `number?`  | Depth as a percentage of chart width (`100` = normal) |
| `right_angle_axes` / `rightAngleAxes` | `Option<bool>` | `boolean?` | Use right-angle axes                                  |
| `perspective`                         | `Option<u32>`  | `number?`  | Perspective field of view in degrees                  |

### Supported chart types (57)

SheetKit supports 57 chart types grouped by family below. In TypeScript, chart
type strings are matched case-insensitively, and three legacy aliases are also
accepted: `"scatterStraight"` for `"scatterLine"`, `"surfaceTop"` for
`"contour"`, and `"surfaceTopWireframe"` for `"wireframeContour"`.

#### Column charts

The following table lists the 15 column chart types.

| Rust                                     | TypeScript                      | Description                     |
| ---------------------------------------- | ------------------------------- | ------------------------------- |
| `ChartType::Col`                         | `"col"`                         | Clustered column                |
| `ChartType::ColStacked`                  | `"colStacked"`                  | Stacked column                  |
| `ChartType::ColPercentStacked`           | `"colPercentStacked"`           | 100% stacked column             |
| `ChartType::Col3D`                       | `"col3D"`                       | 3D clustered column             |
| `ChartType::Col3DStacked`                | `"col3DStacked"`                | 3D stacked column               |
| `ChartType::Col3DPercentStacked`         | `"col3DPercentStacked"`         | 3D 100% stacked column          |
| `ChartType::Col3DCone`                   | `"col3DCone"`                   | 3D cone column                  |
| `ChartType::Col3DConeStacked`            | `"col3DConeStacked"`            | 3D stacked cone column          |
| `ChartType::Col3DConePercentStacked`     | `"col3DConePercentStacked"`     | 3D 100% stacked cone column     |
| `ChartType::Col3DPyramid`                | `"col3DPyramid"`                | 3D pyramid column               |
| `ChartType::Col3DPyramidStacked`         | `"col3DPyramidStacked"`         | 3D stacked pyramid column       |
| `ChartType::Col3DPyramidPercentStacked`  | `"col3DPyramidPercentStacked"`  | 3D 100% stacked pyramid column  |
| `ChartType::Col3DCylinder`               | `"col3DCylinder"`               | 3D cylinder column              |
| `ChartType::Col3DCylinderStacked`        | `"col3DCylinderStacked"`        | 3D stacked cylinder column      |
| `ChartType::Col3DCylinderPercentStacked` | `"col3DCylinderPercentStacked"` | 3D 100% stacked cylinder column |

#### Bar charts

The following table lists the 6 bar chart types.

| Rust                             | TypeScript              | Description         |
| -------------------------------- | ----------------------- | ------------------- |
| `ChartType::Bar`                 | `"bar"`                 | Clustered bar       |
| `ChartType::BarStacked`          | `"barStacked"`          | Stacked bar         |
| `ChartType::BarPercentStacked`   | `"barPercentStacked"`   | 100% stacked bar    |
| `ChartType::Bar3D`               | `"bar3D"`               | 3D clustered bar    |
| `ChartType::Bar3DStacked`        | `"bar3DStacked"`        | 3D stacked bar      |
| `ChartType::Bar3DPercentStacked` | `"bar3DPercentStacked"` | 3D 100% stacked bar |

#### Line charts

The following table lists the 4 line chart types.

| Rust                            | TypeScript             | Description       |
| ------------------------------- | ---------------------- | ----------------- |
| `ChartType::Line`               | `"line"`               | Line              |
| `ChartType::LineStacked`        | `"lineStacked"`        | Stacked line      |
| `ChartType::LinePercentStacked` | `"linePercentStacked"` | 100% stacked line |
| `ChartType::Line3D`             | `"line3D"`             | 3D line           |

#### Pie charts

The following table lists the 4 pie chart types.

| Rust                  | TypeScript   | Description |
| --------------------- | ------------ | ----------- |
| `ChartType::Pie`      | `"pie"`      | Pie         |
| `ChartType::Pie3D`    | `"pie3D"`    | 3D pie      |
| `ChartType::PieOfPie` | `"pieOfPie"` | Pie of pie  |
| `ChartType::BarOfPie` | `"barOfPie"` | Bar of pie  |

#### Area charts

The following table lists the 6 area chart types.

| Rust                              | TypeScript               | Description          |
| --------------------------------- | ------------------------ | -------------------- |
| `ChartType::Area`                 | `"area"`                 | Area                 |
| `ChartType::AreaStacked`          | `"areaStacked"`          | Stacked area         |
| `ChartType::AreaPercentStacked`   | `"areaPercentStacked"`   | 100% stacked area    |
| `ChartType::Area3D`               | `"area3D"`               | 3D area              |
| `ChartType::Area3DStacked`        | `"area3DStacked"`        | 3D stacked area      |
| `ChartType::Area3DPercentStacked` | `"area3DPercentStacked"` | 3D 100% stacked area |

#### Scatter charts

The following table lists the 3 scatter chart types.

| Rust                       | TypeScript        | Description                    |
| -------------------------- | ----------------- | ------------------------------ |
| `ChartType::Scatter`       | `"scatter"`       | Markers without lines          |
| `ChartType::ScatterSmooth` | `"scatterSmooth"` | Smooth lines with markers      |
| `ChartType::ScatterLine`   | `"scatterLine"`   | Straight lines without markers |

#### Radar charts

The following table lists the 3 radar chart types.

| Rust                     | TypeScript      | Description        |
| ------------------------ | --------------- | ------------------ |
| `ChartType::Radar`       | `"radar"`       | Radar              |
| `ChartType::RadarFilled` | `"radarFilled"` | Filled radar       |
| `ChartType::RadarMarker` | `"radarMarker"` | Radar with markers |

#### Stock charts

The following table lists the 4 stock chart types.

| Rust                    | TypeScript     | Description                |
| ----------------------- | -------------- | -------------------------- |
| `ChartType::StockHLC`   | `"stockHLC"`   | High-Low-Close             |
| `ChartType::StockOHLC`  | `"stockOHLC"`  | Open-High-Low-Close        |
| `ChartType::StockVHLC`  | `"stockVHLC"`  | Volume-High-Low-Close      |
| `ChartType::StockVOHLC` | `"stockVOHLC"` | Volume-Open-High-Low-Close |

Stock charts require series in the order named by the chart type. `stockHLC`,
`stockOHLC`, `stockVHLC`, and `stockVOHLC` require exactly 3, 4, 4, and 5
series respectively; `add_chart` / `addChart` returns `InvalidArgument` for any
other count.

#### Surface and contour charts

The following table lists the 6 surface and contour chart types.

| Rust                            | TypeScript             | Description                       |
| ------------------------------- | ---------------------- | --------------------------------- |
| `ChartType::Surface`            | `"surface"`            | 3D surface                        |
| `ChartType::Surface3D`          | `"surface3D"`          | 3D surface, the same as `Surface` |
| `ChartType::SurfaceWireframe`   | `"surfaceWireframe"`   | Wireframe surface                 |
| `ChartType::SurfaceWireframe3D` | `"surfaceWireframe3D"` | The same as `SurfaceWireframe`    |
| `ChartType::Contour`            | `"contour"`            | Contour (surface from above)      |
| `ChartType::WireframeContour`   | `"wireframeContour"`   | Wireframe contour (from above)    |

#### Other charts

The following table lists the doughnut and bubble chart types.

| Rust                  | TypeScript   | Description |
| --------------------- | ------------ | ----------- |
| `ChartType::Doughnut` | `"doughnut"` | Doughnut    |
| `ChartType::Bubble`   | `"bubble"`   | Bubble      |
| `ChartType::Bubble3D` | `"bubble3D"` | 3D bubble   |

#### Combo charts

The following table lists the 3 combo chart types.

| Rust                               | TypeScript                | Description                |
| ---------------------------------- | ------------------------- | -------------------------- |
| `ChartType::ColLine`               | `"colLine"`               | Column + line combo        |
| `ChartType::ColLineStacked`        | `"colLineStacked"`        | Stacked column + line      |
| `ChartType::ColLinePercentStacked` | `"colLinePercentStacked"` | 100% stacked column + line |
