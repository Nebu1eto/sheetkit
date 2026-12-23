//! Chart XML schema structures.
//!
//! Represents `xl/charts/chart{N}.xml` in the OOXML package.

use serde::{Deserialize, Serialize};

use crate::namespaces;

/// Root element for a chart part, written as `c:chartSpace`. The
/// deserializer does not check the root name.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename = "c:chartSpace")]
pub struct ChartSpace {
    #[serde(rename = "@xmlns:c", default = "default_chart_ns")]
    pub xmlns_c: String,

    #[serde(rename = "@xmlns:a", default = "default_drawing_ml_ns")]
    pub xmlns_a: String,

    #[serde(rename = "@xmlns:r", default = "crate::default_relationships_ns")]
    pub xmlns_r: String,

    #[serde(rename(serialize = "c:chart", deserialize = "chart"))]
    pub chart: Chart,
}

impl Default for ChartSpace {
    fn default() -> Self {
        Self {
            xmlns_c: namespaces::DRAWING_ML_CHART.to_string(),
            xmlns_a: namespaces::DRAWING_ML.to_string(),
            xmlns_r: namespaces::RELATIONSHIPS.to_string(),
            chart: Chart::default(),
        }
    }
}

/// The chart element containing plot area, legend, and title.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Chart {
    #[serde(
        rename(serialize = "c:title", deserialize = "title"),
        skip_serializing_if = "Option::is_none"
    )]
    pub title: Option<ChartTitle>,

    #[serde(
        rename(serialize = "c:view3D", deserialize = "view3D"),
        skip_serializing_if = "Option::is_none"
    )]
    pub view_3d: Option<View3D>,

    #[serde(rename(serialize = "c:plotArea", deserialize = "plotArea"))]
    pub plot_area: PlotArea,

    #[serde(
        rename(serialize = "c:legend", deserialize = "legend"),
        skip_serializing_if = "Option::is_none"
    )]
    pub legend: Option<Legend>,

    #[serde(
        rename(serialize = "c:plotVisOnly", deserialize = "plotVisOnly"),
        skip_serializing_if = "Option::is_none"
    )]
    pub plot_vis_only: Option<BoolVal>,
}

/// Chart title.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartTitle {
    #[serde(rename(serialize = "c:tx", deserialize = "tx"))]
    pub tx: TitleTx,

    /// Excel draws the title over the plot area without this element.
    #[serde(
        rename(serialize = "c:overlay", deserialize = "overlay"),
        skip_serializing_if = "Option::is_none"
    )]
    pub overlay: Option<BoolVal>,
}

/// Title text body.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct TitleTx {
    #[serde(rename(serialize = "c:rich", deserialize = "rich"))]
    pub rich: RichText,
}

/// Rich text body for chart titles.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct RichText {
    #[serde(rename(serialize = "a:bodyPr", deserialize = "bodyPr"))]
    pub body_pr: BodyPr,

    #[serde(rename(serialize = "a:p", deserialize = "p"))]
    pub paragraphs: Vec<Paragraph>,
}

/// Body properties (empty marker for chart titles).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BodyPr {}

/// A paragraph in rich text.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Paragraph {
    #[serde(rename(serialize = "a:r", deserialize = "r"), default)]
    pub runs: Vec<Run>,
}

/// A text run within a paragraph.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Run {
    #[serde(rename(serialize = "a:t", deserialize = "t"))]
    pub t: String,
}

/// Plot area containing chart type definitions and axes.
#[derive(Debug, Clone, PartialEq, Serialize, Default)]
pub struct PlotArea {
    #[serde(rename = "c:layout", skip_serializing_if = "Option::is_none")]
    pub layout: Option<Layout>,

    #[serde(rename = "c:barChart", skip_serializing_if = "Option::is_none")]
    pub bar_chart: Option<BarChart>,

    #[serde(rename = "c:bar3DChart", skip_serializing_if = "Option::is_none")]
    pub bar_3d_chart: Option<Bar3DChart>,

    #[serde(rename = "c:lineChart", skip_serializing_if = "Option::is_none")]
    pub line_chart: Option<LineChart>,

    #[serde(rename = "c:line3DChart", skip_serializing_if = "Option::is_none")]
    pub line_3d_chart: Option<Line3DChart>,

    #[serde(rename = "c:pieChart", skip_serializing_if = "Option::is_none")]
    pub pie_chart: Option<PieChart>,

    #[serde(rename = "c:pie3DChart", skip_serializing_if = "Option::is_none")]
    pub pie_3d_chart: Option<Pie3DChart>,

    #[serde(rename = "c:doughnutChart", skip_serializing_if = "Option::is_none")]
    pub doughnut_chart: Option<DoughnutChart>,

    #[serde(rename = "c:areaChart", skip_serializing_if = "Option::is_none")]
    pub area_chart: Option<AreaChart>,

    #[serde(rename = "c:area3DChart", skip_serializing_if = "Option::is_none")]
    pub area_3d_chart: Option<Area3DChart>,

    #[serde(rename = "c:scatterChart", skip_serializing_if = "Option::is_none")]
    pub scatter_chart: Option<ScatterChart>,

    #[serde(rename = "c:bubbleChart", skip_serializing_if = "Option::is_none")]
    pub bubble_chart: Option<BubbleChart>,

    #[serde(rename = "c:radarChart", skip_serializing_if = "Option::is_none")]
    pub radar_chart: Option<RadarChart>,

    #[serde(rename = "c:stockChart", skip_serializing_if = "Option::is_none")]
    pub stock_chart: Option<StockChart>,

    #[serde(rename = "c:surfaceChart", skip_serializing_if = "Option::is_none")]
    pub surface_chart: Option<SurfaceChart>,

    #[serde(rename = "c:surface3DChart", skip_serializing_if = "Option::is_none")]
    pub surface_3d_chart: Option<Surface3DChart>,

    #[serde(rename = "c:ofPieChart", skip_serializing_if = "Option::is_none")]
    pub of_pie_chart: Option<OfPieChart>,

    #[serde(rename = "c:catAx", skip_serializing_if = "Option::is_none")]
    pub cat_ax: Option<CatAx>,

    #[serde(rename = "c:valAx", skip_serializing_if = "Option::is_none")]
    pub val_ax: Option<ValAx>,

    #[serde(rename = "c:valAx", default, skip_serializing_if = "Vec::is_empty")]
    pub additional_val_axes: Vec<ValAx>,

    #[serde(rename = "c:serAx", skip_serializing_if = "Option::is_none")]
    pub ser_ax: Option<SerAx>,
}

#[derive(Deserialize)]
struct PlotAreaDe {
    #[serde(rename = "layout")]
    layout: Option<Layout>,
    #[serde(rename = "barChart")]
    bar_chart: Option<BarChart>,
    #[serde(rename = "bar3DChart")]
    bar_3d_chart: Option<Bar3DChart>,
    #[serde(rename = "lineChart")]
    line_chart: Option<LineChart>,
    #[serde(rename = "line3DChart")]
    line_3d_chart: Option<Line3DChart>,
    #[serde(rename = "pieChart")]
    pie_chart: Option<PieChart>,
    #[serde(rename = "pie3DChart")]
    pie_3d_chart: Option<Pie3DChart>,
    #[serde(rename = "doughnutChart")]
    doughnut_chart: Option<DoughnutChart>,
    #[serde(rename = "areaChart")]
    area_chart: Option<AreaChart>,
    #[serde(rename = "area3DChart")]
    area_3d_chart: Option<Area3DChart>,
    #[serde(rename = "scatterChart")]
    scatter_chart: Option<ScatterChart>,
    #[serde(rename = "bubbleChart")]
    bubble_chart: Option<BubbleChart>,
    #[serde(rename = "radarChart")]
    radar_chart: Option<RadarChart>,
    #[serde(rename = "stockChart")]
    stock_chart: Option<StockChart>,
    #[serde(rename = "surfaceChart")]
    surface_chart: Option<SurfaceChart>,
    #[serde(rename = "surface3DChart")]
    surface_3d_chart: Option<Surface3DChart>,
    #[serde(rename = "ofPieChart")]
    of_pie_chart: Option<OfPieChart>,
    #[serde(rename = "catAx")]
    cat_ax: Option<CatAx>,
    #[serde(rename = "valAx", default)]
    val_axes: Vec<ValAx>,
    #[serde(rename = "serAx")]
    ser_ax: Option<SerAx>,
}

impl<'de> Deserialize<'de> for PlotArea {
    fn deserialize<D: serde::Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let parsed = PlotAreaDe::deserialize(deserializer)?;
        let mut val_axes = parsed.val_axes.into_iter();
        Ok(Self {
            layout: parsed.layout,
            bar_chart: parsed.bar_chart,
            bar_3d_chart: parsed.bar_3d_chart,
            line_chart: parsed.line_chart,
            line_3d_chart: parsed.line_3d_chart,
            pie_chart: parsed.pie_chart,
            pie_3d_chart: parsed.pie_3d_chart,
            doughnut_chart: parsed.doughnut_chart,
            area_chart: parsed.area_chart,
            area_3d_chart: parsed.area_3d_chart,
            scatter_chart: parsed.scatter_chart,
            bubble_chart: parsed.bubble_chart,
            radar_chart: parsed.radar_chart,
            stock_chart: parsed.stock_chart,
            surface_chart: parsed.surface_chart,
            surface_3d_chart: parsed.surface_3d_chart,
            of_pie_chart: parsed.of_pie_chart,
            cat_ax: parsed.cat_ax,
            val_ax: val_axes.next(),
            additional_val_axes: val_axes.collect(),
            ser_ax: parsed.ser_ax,
        })
    }
}

/// Layout (empty, uses automatic layout).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Layout {}

/// Bar chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BarChart {
    #[serde(rename(serialize = "c:barDir", deserialize = "barDir"))]
    pub bar_dir: StringVal,

    #[serde(rename(serialize = "c:grouping", deserialize = "grouping"))]
    pub grouping: StringVal,

    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    /// Gap between bar clusters, as a percentage of the bar width (0 to 500).
    #[serde(
        rename(serialize = "c:gapWidth", deserialize = "gapWidth"),
        skip_serializing_if = "Option::is_none"
    )]
    pub gap_width: Option<UintVal>,

    /// Overlap of the bars in a cluster, as a percentage of the bar width (-100 to 100).
    /// Stacked bars need 100 to share one column.
    #[serde(
        rename(serialize = "c:overlap", deserialize = "overlap"),
        skip_serializing_if = "Option::is_none"
    )]
    pub overlap: Option<IntVal>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

impl Default for BarChart {
    /// An empty chart with the schema defaults: clustered columns.
    fn default() -> Self {
        Self {
            bar_dir: StringVal {
                val: "col".to_string(),
            },
            grouping: StringVal {
                val: "clustered".to_string(),
            },
            vary_colors: None,
            series: Vec::new(),
            gap_width: None,
            overlap: None,
            ax_ids: Vec::new(),
        }
    }
}

/// 3D bar chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Bar3DChart {
    #[serde(rename(serialize = "c:barDir", deserialize = "barDir"))]
    pub bar_dir: StringVal,

    #[serde(rename(serialize = "c:grouping", deserialize = "grouping"))]
    pub grouping: StringVal,

    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(
        rename(serialize = "c:shape", deserialize = "shape"),
        skip_serializing_if = "Option::is_none"
    )]
    pub shape: Option<StringVal>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// Line chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct LineChart {
    #[serde(rename(serialize = "c:grouping", deserialize = "grouping"))]
    pub grouping: StringVal,

    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// 3D line chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Line3DChart {
    #[serde(rename(serialize = "c:grouping", deserialize = "grouping"))]
    pub grouping: StringVal,

    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// Pie chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PieChart {
    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,
}

/// 3D pie chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Pie3DChart {
    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,
}

/// Doughnut chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DoughnutChart {
    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(
        rename(serialize = "c:holeSize", deserialize = "holeSize"),
        skip_serializing_if = "Option::is_none"
    )]
    pub hole_size: Option<UintVal>,
}

/// Area chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct AreaChart {
    #[serde(rename(serialize = "c:grouping", deserialize = "grouping"))]
    pub grouping: StringVal,

    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// 3D area chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Area3DChart {
    #[serde(rename(serialize = "c:grouping", deserialize = "grouping"))]
    pub grouping: StringVal,

    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// Scatter chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ScatterChart {
    #[serde(rename(serialize = "c:scatterStyle", deserialize = "scatterStyle"))]
    pub scatter_style: StringVal,

    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<ScatterSeries>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// Scatter series (uses xVal/yVal instead of cat/val).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ScatterSeries {
    #[serde(rename(serialize = "c:idx", deserialize = "idx"))]
    pub idx: UintVal,

    #[serde(rename(serialize = "c:order", deserialize = "order"))]
    pub order: UintVal,

    #[serde(
        rename(serialize = "c:tx", deserialize = "tx"),
        skip_serializing_if = "Option::is_none"
    )]
    pub tx: Option<SeriesText>,

    #[serde(
        rename(serialize = "c:spPr", deserialize = "spPr"),
        skip_serializing_if = "Option::is_none"
    )]
    pub sp_pr: Option<SeriesShapeProperties>,

    #[serde(
        rename(serialize = "c:marker", deserialize = "marker"),
        skip_serializing_if = "Option::is_none"
    )]
    pub marker: Option<Marker>,

    #[serde(
        rename(serialize = "c:xVal", deserialize = "xVal"),
        skip_serializing_if = "Option::is_none"
    )]
    pub x_val: Option<CategoryRef>,

    #[serde(
        rename(serialize = "c:yVal", deserialize = "yVal"),
        skip_serializing_if = "Option::is_none"
    )]
    pub y_val: Option<ValueRef>,

    /// Excel smooths the lines of a line or scatter series without this element.
    #[serde(
        rename(serialize = "c:smooth", deserialize = "smooth"),
        skip_serializing_if = "Option::is_none"
    )]
    pub smooth: Option<BoolVal>,
}

/// Shape properties of a series, of which only the line is modeled.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SeriesShapeProperties {
    #[serde(
        rename(serialize = "a:ln", deserialize = "ln"),
        skip_serializing_if = "Option::is_none"
    )]
    pub line: Option<SeriesLine>,
}

/// The line of a series, of which only the absence of a fill is modeled.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SeriesLine {
    /// Present when the line is not drawn.
    #[serde(
        rename(serialize = "a:noFill", deserialize = "noFill"),
        skip_serializing_if = "Option::is_none"
    )]
    pub no_fill: Option<NoFill>,
}

/// The absence of a fill.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct NoFill {}

/// Markers at the points of a series.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Marker {
    /// An `ST_MarkerStyle` value such as `none` or `dot`.
    #[serde(
        rename(serialize = "c:symbol", deserialize = "symbol"),
        skip_serializing_if = "Option::is_none"
    )]
    pub symbol: Option<StringVal>,

    #[serde(
        rename(serialize = "c:size", deserialize = "size"),
        skip_serializing_if = "Option::is_none"
    )]
    pub size: Option<UintVal>,
}

/// Bubble chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BubbleChart {
    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<BubbleSeries>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// Bubble series (uses xVal/yVal/bubbleSize).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BubbleSeries {
    #[serde(rename(serialize = "c:idx", deserialize = "idx"))]
    pub idx: UintVal,

    #[serde(rename(serialize = "c:order", deserialize = "order"))]
    pub order: UintVal,

    #[serde(
        rename(serialize = "c:tx", deserialize = "tx"),
        skip_serializing_if = "Option::is_none"
    )]
    pub tx: Option<SeriesText>,

    #[serde(
        rename(serialize = "c:xVal", deserialize = "xVal"),
        skip_serializing_if = "Option::is_none"
    )]
    pub x_val: Option<CategoryRef>,

    #[serde(
        rename(serialize = "c:yVal", deserialize = "yVal"),
        skip_serializing_if = "Option::is_none"
    )]
    pub y_val: Option<ValueRef>,

    #[serde(
        rename(serialize = "c:bubbleSize", deserialize = "bubbleSize"),
        skip_serializing_if = "Option::is_none"
    )]
    pub bubble_size: Option<ValueRef>,

    #[serde(
        rename(serialize = "c:bubble3D", deserialize = "bubble3D"),
        skip_serializing_if = "Option::is_none"
    )]
    pub bubble_3d: Option<BoolVal>,
}

/// Radar chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct RadarChart {
    #[serde(rename(serialize = "c:radarStyle", deserialize = "radarStyle"))]
    pub radar_style: StringVal,

    /// Excel gives each point of a single series its own color without this element.
    #[serde(
        rename(serialize = "c:varyColors", deserialize = "varyColors"),
        skip_serializing_if = "Option::is_none"
    )]
    pub vary_colors: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// Stock chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct StockChart {
    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(
        rename(serialize = "c:hiLowLines", deserialize = "hiLowLines"),
        skip_serializing_if = "Option::is_none"
    )]
    pub hi_low_lines: Option<HighLowLines>,

    #[serde(
        rename(serialize = "c:upDownBars", deserialize = "upDownBars"),
        skip_serializing_if = "Option::is_none"
    )]
    pub up_down_bars: Option<UpDownBars>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// High-low lines for stock charts.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct HighLowLines {}

/// Up/down bars for open-high-low-close stock charts.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct UpDownBars {}

/// Surface chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SurfaceChart {
    #[serde(
        rename(serialize = "c:wireframe", deserialize = "wireframe"),
        skip_serializing_if = "Option::is_none"
    )]
    pub wireframe: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// 3D surface chart definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Surface3DChart {
    #[serde(
        rename(serialize = "c:wireframe", deserialize = "wireframe"),
        skip_serializing_if = "Option::is_none"
    )]
    pub wireframe: Option<BoolVal>,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(rename(serialize = "c:axId", deserialize = "axId"), default)]
    pub ax_ids: Vec<UintVal>,
}

/// Of-pie chart definition (pie-of-pie or bar-of-pie).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct OfPieChart {
    #[serde(rename(serialize = "c:ofPieType", deserialize = "ofPieType"))]
    pub of_pie_type: StringVal,

    #[serde(rename(serialize = "c:ser", deserialize = "ser"), default)]
    pub series: Vec<Series>,

    #[serde(
        rename(serialize = "c:serLines", deserialize = "serLines"),
        skip_serializing_if = "Option::is_none"
    )]
    pub ser_lines: Option<SerLines>,
}

/// Series lines marker element.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SerLines {}

/// A data series within a chart.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Series {
    #[serde(rename(serialize = "c:idx", deserialize = "idx"))]
    pub idx: UintVal,

    #[serde(rename(serialize = "c:order", deserialize = "order"))]
    pub order: UintVal,

    #[serde(
        rename(serialize = "c:tx", deserialize = "tx"),
        skip_serializing_if = "Option::is_none"
    )]
    pub tx: Option<SeriesText>,

    #[serde(
        rename(serialize = "c:spPr", deserialize = "spPr"),
        skip_serializing_if = "Option::is_none"
    )]
    pub sp_pr: Option<SeriesShapeProperties>,

    #[serde(
        rename(serialize = "c:marker", deserialize = "marker"),
        skip_serializing_if = "Option::is_none"
    )]
    pub marker: Option<Marker>,

    #[serde(
        rename(serialize = "c:cat", deserialize = "cat"),
        skip_serializing_if = "Option::is_none"
    )]
    pub cat: Option<CategoryRef>,

    #[serde(
        rename(serialize = "c:val", deserialize = "val"),
        skip_serializing_if = "Option::is_none"
    )]
    pub val: Option<ValueRef>,

    /// Excel smooths the lines of a line or scatter series without this element.
    #[serde(
        rename(serialize = "c:smooth", deserialize = "smooth"),
        skip_serializing_if = "Option::is_none"
    )]
    pub smooth: Option<BoolVal>,
}

/// Series text (name) reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SeriesText {
    #[serde(
        rename(serialize = "c:strRef", deserialize = "strRef"),
        skip_serializing_if = "Option::is_none"
    )]
    pub str_ref: Option<StrRef>,

    #[serde(
        rename(serialize = "c:v", deserialize = "v"),
        skip_serializing_if = "Option::is_none"
    )]
    pub v: Option<String>,
}

/// String reference (a formula to a cell range).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct StrRef {
    #[serde(rename(serialize = "c:f", deserialize = "f"))]
    pub f: String,
}

/// Category axis data reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CategoryRef {
    #[serde(
        rename(serialize = "c:strRef", deserialize = "strRef"),
        skip_serializing_if = "Option::is_none"
    )]
    pub str_ref: Option<StrRef>,

    #[serde(
        rename(serialize = "c:numRef", deserialize = "numRef"),
        skip_serializing_if = "Option::is_none"
    )]
    pub num_ref: Option<NumRef>,
}

/// Value axis data reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ValueRef {
    #[serde(
        rename(serialize = "c:numRef", deserialize = "numRef"),
        skip_serializing_if = "Option::is_none"
    )]
    pub num_ref: Option<NumRef>,
}

/// Numeric reference (a formula to a numeric cell range).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct NumRef {
    #[serde(rename(serialize = "c:f", deserialize = "f"))]
    pub f: String,

    #[serde(
        rename(serialize = "c:numCache", deserialize = "numCache"),
        skip_serializing_if = "Option::is_none"
    )]
    pub num_cache: Option<NumCache>,
}

/// Cached values of a reference, which are not modeled.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct NumCache {}

/// Chart legend.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Legend {
    #[serde(rename(serialize = "c:legendPos", deserialize = "legendPos"))]
    pub legend_pos: StringVal,

    /// Excel draws the legend over the plot area without this element.
    #[serde(
        rename(serialize = "c:overlay", deserialize = "overlay"),
        skip_serializing_if = "Option::is_none"
    )]
    pub overlay: Option<BoolVal>,
}

/// Category axis.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CatAx {
    #[serde(rename(serialize = "c:axId", deserialize = "axId"))]
    pub ax_id: UintVal,

    #[serde(rename(serialize = "c:scaling", deserialize = "scaling"))]
    pub scaling: Scaling,

    #[serde(rename(serialize = "c:delete", deserialize = "delete"))]
    pub delete: BoolVal,

    #[serde(rename(serialize = "c:axPos", deserialize = "axPos"))]
    pub ax_pos: StringVal,

    #[serde(rename(serialize = "c:crossAx", deserialize = "crossAx"))]
    pub cross_ax: UintVal,
}

/// Value axis.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ValAx {
    #[serde(rename(serialize = "c:axId", deserialize = "axId"))]
    pub ax_id: UintVal,

    #[serde(rename(serialize = "c:scaling", deserialize = "scaling"))]
    pub scaling: Scaling,

    #[serde(rename(serialize = "c:delete", deserialize = "delete"))]
    pub delete: BoolVal,

    #[serde(rename(serialize = "c:axPos", deserialize = "axPos"))]
    pub ax_pos: StringVal,

    #[serde(rename(serialize = "c:crossAx", deserialize = "crossAx"))]
    pub cross_ax: UintVal,
}

/// Series axis (used by surface and some 3D charts).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SerAx {
    #[serde(rename(serialize = "c:axId", deserialize = "axId"))]
    pub ax_id: UintVal,

    #[serde(rename(serialize = "c:scaling", deserialize = "scaling"))]
    pub scaling: Scaling,

    #[serde(rename(serialize = "c:delete", deserialize = "delete"))]
    pub delete: BoolVal,

    #[serde(rename(serialize = "c:axPos", deserialize = "axPos"))]
    pub ax_pos: StringVal,

    #[serde(rename(serialize = "c:crossAx", deserialize = "crossAx"))]
    pub cross_ax: UintVal,
}

/// 3D view settings.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct View3D {
    #[serde(
        rename(serialize = "c:rotX", deserialize = "rotX"),
        skip_serializing_if = "Option::is_none"
    )]
    pub rot_x: Option<IntVal>,

    #[serde(
        rename(serialize = "c:rotY", deserialize = "rotY"),
        skip_serializing_if = "Option::is_none"
    )]
    pub rot_y: Option<IntVal>,

    #[serde(
        rename(serialize = "c:depthPercent", deserialize = "depthPercent"),
        skip_serializing_if = "Option::is_none"
    )]
    pub depth_percent: Option<UintVal>,

    #[serde(
        rename(serialize = "c:rAngAx", deserialize = "rAngAx"),
        skip_serializing_if = "Option::is_none"
    )]
    pub r_ang_ax: Option<BoolVal>,

    #[serde(
        rename(serialize = "c:perspective", deserialize = "perspective"),
        skip_serializing_if = "Option::is_none"
    )]
    pub perspective: Option<UintVal>,
}

/// Axis scaling (orientation).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Scaling {
    #[serde(rename(serialize = "c:orientation", deserialize = "orientation"))]
    pub orientation: StringVal,
}

/// A wrapper for a string `val` attribute.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct StringVal {
    #[serde(rename = "@val")]
    pub val: String,
}

/// A wrapper for an unsigned integer `val` attribute.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct UintVal {
    #[serde(rename = "@val")]
    pub val: u32,
}

/// A wrapper for a signed integer `val` attribute.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct IntVal {
    #[serde(rename = "@val")]
    pub val: i32,
}

/// A wrapper for a boolean `val` attribute.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BoolVal {
    #[serde(rename = "@val", deserialize_with = "crate::boolean::deserialize")]
    pub val: bool,
}

fn default_chart_ns() -> String {
    namespaces::DRAWING_ML_CHART.to_string()
}

fn default_drawing_ml_ns() -> String {
    namespaces::DRAWING_ML.to_string()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_chart_space_default() {
        let cs = ChartSpace::default();
        assert_eq!(cs.xmlns_c, namespaces::DRAWING_ML_CHART);
        assert_eq!(cs.xmlns_a, namespaces::DRAWING_ML);
        assert_eq!(cs.xmlns_r, namespaces::RELATIONSHIPS);
    }

    #[test]
    fn test_chart_space_root_is_in_the_chart_namespace() {
        let xml = quick_xml::se::to_string(&ChartSpace::default()).unwrap();
        assert!(xml.starts_with("<c:chartSpace xmlns:c=\""), "{xml}");
        assert!(xml.ends_with("</c:chartSpace>"), "{xml}");
    }

    #[test]
    fn test_series_serialize() {
        let series = Series {
            marker: None,
            smooth: None,
            sp_pr: None,
            idx: UintVal { val: 0 },
            order: UintVal { val: 0 },
            tx: Some(SeriesText {
                str_ref: None,
                v: Some("Sales".to_string()),
            }),
            cat: Some(CategoryRef {
                str_ref: Some(StrRef {
                    f: "Sheet1!$A$2:$A$6".to_string(),
                }),
                num_ref: None,
            }),
            val: Some(ValueRef {
                num_ref: Some(NumRef {
                    num_cache: None,
                    f: "Sheet1!$B$2:$B$6".to_string(),
                }),
            }),
        };
        let xml = quick_xml::se::to_string(&series).unwrap();
        assert!(xml.contains("Sheet1!$A$2:$A$6"));
        assert!(xml.contains("Sheet1!$B$2:$B$6"));
    }

    #[test]
    fn test_bar_chart_serialize() {
        let bar = BarChart {
            bar_dir: StringVal {
                val: "col".to_string(),
            },
            grouping: StringVal {
                val: "clustered".to_string(),
            },
            ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }],
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&bar).unwrap();
        assert!(xml.contains("col"));
        assert!(xml.contains("clustered"));
    }

    #[test]
    fn test_bar_chart_writes_gap_width_and_overlap_between_series_and_axes() {
        let bar = BarChart {
            series: vec![Series {
                marker: None,
                smooth: None,
                sp_pr: None,
                idx: UintVal { val: 0 },
                order: UintVal { val: 0 },
                tx: None,
                cat: None,
                val: None,
            }],
            gap_width: Some(UintVal { val: 75 }),
            overlap: Some(IntVal { val: -10 }),
            ax_ids: vec![UintVal { val: 1 }],
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&bar).unwrap();
        assert!(
            xml.ends_with(
                "</c:ser><c:gapWidth val=\"75\"/><c:overlap val=\"-10\"/><c:axId val=\"1\"/></BarChart>"
            ),
            "{xml}"
        );
    }

    #[test]
    fn test_bar_3d_chart_serialize() {
        let bar = Bar3DChart {
            vary_colors: None,
            bar_dir: StringVal {
                val: "col".to_string(),
            },
            grouping: StringVal {
                val: "clustered".to_string(),
            },
            series: vec![],
            shape: None,
            ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }],
        };
        let xml = quick_xml::se::to_string(&bar).unwrap();
        assert!(xml.contains("col"));
        assert!(xml.contains("clustered"));
    }

    #[test]
    fn test_area_chart_serialize() {
        let area = AreaChart {
            vary_colors: None,
            grouping: StringVal {
                val: "standard".to_string(),
            },
            series: vec![],
            ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }],
        };
        let xml = quick_xml::se::to_string(&area).unwrap();
        assert!(xml.contains("standard"));
    }

    #[test]
    fn test_scatter_chart_serialize() {
        let scatter = ScatterChart {
            vary_colors: None,
            scatter_style: StringVal {
                val: "lineMarker".to_string(),
            },
            series: vec![ScatterSeries {
                marker: None,
                smooth: None,
                sp_pr: None,
                idx: UintVal { val: 0 },
                order: UintVal { val: 0 },
                tx: None,
                x_val: Some(CategoryRef {
                    str_ref: None,
                    num_ref: Some(NumRef {
                        num_cache: None,
                        f: "Sheet1!$A$2:$A$6".to_string(),
                    }),
                }),
                y_val: Some(ValueRef {
                    num_ref: Some(NumRef {
                        num_cache: None,
                        f: "Sheet1!$B$2:$B$6".to_string(),
                    }),
                }),
            }],
            ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }],
        };
        let xml = quick_xml::se::to_string(&scatter).unwrap();
        assert!(xml.contains("lineMarker"));
        assert!(xml.contains("Sheet1!$A$2:$A$6"));
        assert!(xml.contains("Sheet1!$B$2:$B$6"));
    }

    #[test]
    fn test_bubble_chart_serialize() {
        let bubble = BubbleChart {
            vary_colors: None,
            series: vec![BubbleSeries {
                idx: UintVal { val: 0 },
                order: UintVal { val: 0 },
                tx: None,
                x_val: None,
                y_val: None,
                bubble_size: Some(ValueRef {
                    num_ref: Some(NumRef {
                        num_cache: None,
                        f: "Sheet1!$C$2:$C$6".to_string(),
                    }),
                }),
                bubble_3d: None,
            }],
            ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }],
        };
        let xml = quick_xml::se::to_string(&bubble).unwrap();
        assert!(xml.contains("Sheet1!$C$2:$C$6"));
    }

    #[test]
    fn test_radar_chart_serialize() {
        let radar = RadarChart {
            vary_colors: None,
            radar_style: StringVal {
                val: "marker".to_string(),
            },
            series: vec![],
            ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }],
        };
        let xml = quick_xml::se::to_string(&radar).unwrap();
        assert!(xml.contains("marker"));
    }

    #[test]
    fn test_surface_chart_serialize() {
        let surface = SurfaceChart {
            wireframe: Some(BoolVal { val: true }),
            series: vec![],
            ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }, UintVal { val: 3 }],
        };
        let xml = quick_xml::se::to_string(&surface).unwrap();
        assert!(xml.contains("val=\"true\""));
    }

    #[test]
    fn test_view_3d_serialize() {
        let view = View3D {
            rot_x: Some(IntVal { val: 15 }),
            rot_y: Some(IntVal { val: 20 }),
            depth_percent: Some(UintVal { val: 150 }),
            r_ang_ax: Some(BoolVal { val: true }),
            perspective: Some(UintVal { val: 30 }),
        };
        let xml = quick_xml::se::to_string(&view).unwrap();
        assert!(xml.contains("val=\"15\""));
        assert!(xml.contains("val=\"20\""));
        assert!(xml.contains("val=\"150\""));
    }

    #[test]
    fn test_ser_ax_serialize() {
        let ser_ax = SerAx {
            ax_id: UintVal { val: 3 },
            scaling: Scaling {
                orientation: StringVal {
                    val: "minMax".to_string(),
                },
            },
            delete: BoolVal { val: false },
            ax_pos: StringVal {
                val: "b".to_string(),
            },
            cross_ax: UintVal { val: 1 },
        };
        let xml = quick_xml::se::to_string(&ser_ax).unwrap();
        assert!(xml.contains("val=\"3\""));
        assert!(xml.contains("minMax"));
    }

    /// The writer uses prefixed names and the reader local ones.
    #[test]
    fn test_chart_space_reads_what_it_writes() {
        let axis_scaling = || Scaling {
            orientation: StringVal {
                val: "minMax".to_string(),
            },
        };
        let text = |f: &str| StrRef { f: f.to_string() };
        let numbers = |f: &str| NumRef {
            f: f.to_string(),
            num_cache: Some(NumCache {}),
        };
        let chart_space = ChartSpace {
            chart: Chart {
                title: Some(ChartTitle {
                    overlay: Some(BoolVal { val: false }),
                    tx: TitleTx {
                        rich: RichText {
                            body_pr: BodyPr {},
                            paragraphs: vec![Paragraph {
                                runs: vec![Run {
                                    t: "Sales".to_string(),
                                }],
                            }],
                        },
                    },
                }),
                view_3d: Some(View3D {
                    rot_x: Some(IntVal { val: -5 }),
                    rot_y: Some(IntVal { val: 6 }),
                    depth_percent: Some(UintVal { val: 7 }),
                    r_ang_ax: Some(BoolVal { val: true }),
                    perspective: Some(UintVal { val: 8 }),
                }),
                plot_area: PlotArea {
                    layout: Some(Layout {}),
                    bar_chart: Some(BarChart {
                        series: vec![Series {
                            marker: Some(Marker {
                                symbol: Some(StringVal {
                                    val: "dot".to_string(),
                                }),
                                size: Some(UintVal { val: 3 }),
                            }),
                            smooth: Some(BoolVal { val: false }),
                            sp_pr: Some(SeriesShapeProperties {
                                line: Some(SeriesLine {
                                    no_fill: Some(NoFill {}),
                                }),
                            }),
                            idx: UintVal { val: 0 },
                            order: UintVal { val: 1 },
                            tx: Some(SeriesText {
                                str_ref: Some(text("S!$B$1")),
                                v: None,
                            }),
                            cat: Some(CategoryRef {
                                str_ref: Some(text("S!$A$2:$A$4")),
                                num_ref: None,
                            }),
                            val: Some(ValueRef {
                                num_ref: Some(numbers("S!$B$2:$B$4")),
                            }),
                        }],
                        overlap: Some(IntVal { val: 100 }),
                        ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }],
                        ..BarChart::default()
                    }),
                    cat_ax: Some(CatAx {
                        ax_id: UintVal { val: 1 },
                        scaling: axis_scaling(),
                        delete: BoolVal { val: false },
                        ax_pos: StringVal {
                            val: "b".to_string(),
                        },
                        cross_ax: UintVal { val: 2 },
                    }),
                    ..PlotArea::default()
                },
                legend: Some(Legend {
                    overlay: Some(BoolVal { val: false }),
                    legend_pos: StringVal {
                        val: "r".to_string(),
                    },
                }),
                plot_vis_only: Some(BoolVal { val: true }),
            },
            ..ChartSpace::default()
        };

        let xml = quick_xml::se::to_string(&chart_space).unwrap();
        assert!(xml.contains("<c:f>S!$B$2:$B$4</c:f>"), "{xml}");
        assert_eq!(
            quick_xml::de::from_str::<ChartSpace>(&xml).unwrap(),
            chart_space
        );
    }

    #[test]
    fn test_plot_area_roundtrips_multiple_value_axes() {
        let axis = |id: u32, position: &str| ValAx {
            ax_id: UintVal { val: id },
            scaling: Scaling {
                orientation: StringVal {
                    val: "minMax".to_string(),
                },
            },
            delete: BoolVal { val: false },
            ax_pos: StringVal {
                val: position.to_string(),
            },
            cross_ax: UintVal { val: 1 },
        };
        let plot_area = PlotArea {
            val_ax: Some(axis(2, "l")),
            additional_val_axes: vec![axis(3, "r")],
            ..PlotArea::default()
        };

        let xml = quick_xml::se::to_string(&plot_area).unwrap();
        assert_eq!(xml.matches("valAx").count(), 4);
        let inner = xml
            .strip_prefix("<PlotArea>")
            .and_then(|xml| xml.strip_suffix("</PlotArea>"))
            .unwrap();
        let xml = format!(
            "<c:plotArea xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">{inner}</c:plotArea>"
        );
        let parsed: PlotArea = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.val_ax.as_ref().map(|axis| axis.ax_id.val), Some(2));
        assert_eq!(parsed.additional_val_axes[0].ax_id.val, 3);
    }

    #[test]
    fn test_legend_serialize() {
        let legend = Legend {
            overlay: None,
            legend_pos: StringVal {
                val: "b".to_string(),
            },
        };
        let xml = quick_xml::se::to_string(&legend).unwrap();
        assert!(xml.contains("val=\"b\""));
    }

    #[test]
    fn test_chart_title_serialize() {
        let title = ChartTitle {
            overlay: None,
            tx: TitleTx {
                rich: RichText {
                    body_pr: BodyPr {},
                    paragraphs: vec![Paragraph {
                        runs: vec![Run {
                            t: "My Chart".to_string(),
                        }],
                    }],
                },
            },
        };
        let xml = quick_xml::se::to_string(&title).unwrap();
        assert!(xml.contains("My Chart"));
    }

    #[test]
    fn test_num_ref_serialize() {
        let num_ref = NumRef {
            num_cache: None,
            f: "Sheet1!$B$1:$B$5".to_string(),
        };
        let xml = quick_xml::se::to_string(&num_ref).unwrap();
        assert!(xml.contains("Sheet1!$B$1:$B$5"));
    }

    #[test]
    fn test_str_ref_serialize() {
        let str_ref = StrRef {
            f: "Sheet1!$A$1".to_string(),
        };
        let xml = quick_xml::se::to_string(&str_ref).unwrap();
        assert!(xml.contains("Sheet1!$A$1"));
    }

    #[test]
    fn test_plot_area_default_all_none() {
        let pa = PlotArea::default();
        assert!(pa.layout.is_none());
        assert!(pa.bar_chart.is_none());
        assert!(pa.bar_3d_chart.is_none());
        assert!(pa.line_chart.is_none());
        assert!(pa.line_3d_chart.is_none());
        assert!(pa.pie_chart.is_none());
        assert!(pa.pie_3d_chart.is_none());
        assert!(pa.doughnut_chart.is_none());
        assert!(pa.area_chart.is_none());
        assert!(pa.area_3d_chart.is_none());
        assert!(pa.scatter_chart.is_none());
        assert!(pa.bubble_chart.is_none());
        assert!(pa.radar_chart.is_none());
        assert!(pa.stock_chart.is_none());
        assert!(pa.surface_chart.is_none());
        assert!(pa.surface_3d_chart.is_none());
        assert!(pa.of_pie_chart.is_none());
        assert!(pa.cat_ax.is_none());
        assert!(pa.val_ax.is_none());
        assert!(pa.ser_ax.is_none());
    }

    #[test]
    fn test_chart_with_view_3d() {
        let chart = Chart {
            title: None,
            view_3d: Some(View3D {
                rot_x: Some(IntVal { val: 15 }),
                rot_y: Some(IntVal { val: 20 }),
                depth_percent: None,
                r_ang_ax: Some(BoolVal { val: true }),
                perspective: None,
            }),
            plot_area: PlotArea::default(),
            legend: None,
            plot_vis_only: None,
        };
        let xml = quick_xml::se::to_string(&chart).unwrap();
        assert!(xml.contains("val=\"15\""));
        assert!(xml.contains("val=\"20\""));
    }

    #[test]
    fn test_doughnut_chart_serialize() {
        let doughnut = DoughnutChart {
            series: vec![],
            hole_size: Some(UintVal { val: 50 }),
        };
        let xml = quick_xml::se::to_string(&doughnut).unwrap();
        assert!(xml.contains("val=\"50\""));
    }

    #[test]
    fn test_bar_3d_chart_with_shape() {
        let bar = Bar3DChart {
            vary_colors: None,
            bar_dir: StringVal {
                val: "col".to_string(),
            },
            grouping: StringVal {
                val: "clustered".to_string(),
            },
            series: vec![],
            shape: Some(StringVal {
                val: "cone".to_string(),
            }),
            ax_ids: vec![UintVal { val: 1 }, UintVal { val: 2 }],
        };
        let xml = quick_xml::se::to_string(&bar).unwrap();
        assert!(xml.contains("cone"));
    }

    #[test]
    fn test_of_pie_chart_serialize() {
        let of_pie = OfPieChart {
            of_pie_type: StringVal {
                val: "pie".to_string(),
            },
            series: vec![Series {
                marker: None,
                smooth: None,
                sp_pr: None,
                idx: UintVal { val: 0 },
                order: UintVal { val: 0 },
                tx: None,
                cat: None,
                val: None,
            }],
            ser_lines: Some(SerLines {}),
        };
        let xml = quick_xml::se::to_string(&of_pie).unwrap();
        assert!(xml.contains("val=\"pie\""));
        assert!(xml.contains("serLines"));
    }

    #[test]
    fn test_bubble_series_with_bubble_3d() {
        let bs = BubbleSeries {
            idx: UintVal { val: 0 },
            order: UintVal { val: 0 },
            tx: None,
            x_val: None,
            y_val: None,
            bubble_size: None,
            bubble_3d: Some(BoolVal { val: true }),
        };
        let xml = quick_xml::se::to_string(&bs).unwrap();
        assert!(xml.contains("bubble3D"));
        assert!(xml.contains("val=\"true\""));
    }
}
