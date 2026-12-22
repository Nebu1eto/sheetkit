//! Chart builder and management.
//!
//! Provides types for configuring charts and functions for building the
//! corresponding XML structures (ChartSpace and drawing anchors).

use sheetkit_xml::chart::{
    Area3DChart, AreaChart, Bar3DChart, BarChart, BodyPr, BoolVal, BubbleChart, BubbleSeries,
    CatAx, CategoryRef, Chart, ChartSpace, ChartTitle, DoughnutChart, HighLowLines, IntVal, Layout,
    Legend, Line3DChart, LineChart, NumRef, OfPieChart, Paragraph, Pie3DChart, PieChart, PlotArea,
    RadarChart, RichText, Run, Scaling, ScatterChart, ScatterSeries, SerAx, SerLines, Series,
    SeriesText, StockChart, StrRef, StringVal, Surface3DChart, SurfaceChart, TitleTx, UintVal,
    UpDownBars, ValAx, ValueRef, View3D,
};
use sheetkit_xml::drawing::{
    AExt, CNvGraphicFramePr, CNvPr, ChartRef, ClientData, Graphic, GraphicData, GraphicFrame,
    MarkerType, NvGraphicFramePr, Offset, TwoCellAnchor, WsDr, Xfrm,
};
use sheetkit_xml::namespaces;

/// The chart type to render.
#[derive(Debug, Clone, PartialEq)]
pub enum ChartType {
    /// Vertical bar chart (column).
    Col,
    /// Vertical bar chart, stacked.
    ColStacked,
    /// Vertical bar chart, percent stacked.
    ColPercentStacked,
    /// Horizontal bar chart.
    Bar,
    /// Horizontal bar chart, stacked.
    BarStacked,
    /// Horizontal bar chart, percent stacked.
    BarPercentStacked,
    /// Line chart.
    Line,
    /// Pie chart.
    Pie,
    /// Area chart.
    Area,
    /// Area chart, stacked.
    AreaStacked,
    /// Area chart, percent stacked.
    AreaPercentStacked,
    /// 3D area chart.
    Area3D,
    /// 3D area chart, stacked.
    Area3DStacked,
    /// 3D area chart, percent stacked.
    Area3DPercentStacked,
    /// 3D column chart.
    Col3D,
    /// 3D column chart, stacked.
    Col3DStacked,
    /// 3D column chart, percent stacked.
    Col3DPercentStacked,
    /// 3D horizontal bar chart.
    Bar3D,
    /// 3D horizontal bar chart, stacked.
    Bar3DStacked,
    /// 3D horizontal bar chart, percent stacked.
    Bar3DPercentStacked,
    /// Line chart, stacked.
    LineStacked,
    /// Line chart, percent stacked.
    LinePercentStacked,
    /// 3D line chart.
    Line3D,
    /// 3D pie chart.
    Pie3D,
    /// Doughnut chart.
    Doughnut,
    /// Scatter chart (markers only).
    Scatter,
    /// Scatter chart with straight lines.
    ScatterLine,
    /// Scatter chart with smooth lines.
    ScatterSmooth,
    /// Radar chart (standard).
    Radar,
    /// Radar chart with filled area.
    RadarFilled,
    /// Radar chart with markers.
    RadarMarker,
    /// Stock chart: High-Low-Close.
    StockHLC,
    /// Stock chart: Open-High-Low-Close.
    StockOHLC,
    /// Stock chart: Volume-High-Low-Close.
    StockVHLC,
    /// Stock chart: Volume-Open-High-Low-Close.
    StockVOHLC,
    /// Bubble chart.
    Bubble,
    /// Surface chart.
    Surface,
    /// 3D surface chart.
    Surface3D,
    /// Wireframe surface chart.
    SurfaceWireframe,
    /// Wireframe 3D surface chart.
    SurfaceWireframe3D,
    /// Combo chart: column + line.
    ColLine,
    /// Combo chart: column stacked + line.
    ColLineStacked,
    /// Combo chart: column percent stacked + line.
    ColLinePercentStacked,
    /// Pie-of-pie chart.
    PieOfPie,
    /// Bar-of-pie chart.
    BarOfPie,
    /// 3D cone column chart.
    Col3DCone,
    /// 3D cone column chart, stacked.
    Col3DConeStacked,
    /// 3D cone column chart, percent stacked.
    Col3DConePercentStacked,
    /// 3D pyramid column chart.
    Col3DPyramid,
    /// 3D pyramid column chart, stacked.
    Col3DPyramidStacked,
    /// 3D pyramid column chart, percent stacked.
    Col3DPyramidPercentStacked,
    /// 3D cylinder column chart.
    Col3DCylinder,
    /// 3D cylinder column chart, stacked.
    Col3DCylinderStacked,
    /// 3D cylinder column chart, percent stacked.
    Col3DCylinderPercentStacked,
    /// Contour chart (surface chart as 2D projection).
    Contour,
    /// Wireframe contour chart.
    WireframeContour,
    /// 3D bubble chart.
    Bubble3D,
}

/// 3D view configuration for charts.
#[derive(Debug, Clone, Default)]
pub struct View3DConfig {
    /// X-axis rotation angle in degrees.
    pub rot_x: Option<i32>,
    /// Y-axis rotation angle in degrees.
    pub rot_y: Option<i32>,
    /// Depth as a percentage (100 = normal depth).
    pub depth_percent: Option<u32>,
    /// Whether to use right angle axes.
    pub right_angle_axes: Option<bool>,
    /// Perspective angle in degrees.
    pub perspective: Option<u32>,
}

/// Configuration for a chart.
#[derive(Debug, Clone)]
pub struct ChartConfig {
    /// The type of chart.
    pub chart_type: ChartType,
    /// Optional chart title.
    pub title: Option<String>,
    /// Data series for the chart.
    pub series: Vec<ChartSeries>,
    /// Whether to show the legend.
    pub show_legend: bool,
    /// Optional 3D view settings (auto-populated for 3D chart types if not set).
    pub view_3d: Option<View3DConfig>,
}

/// A single data series within a chart.
#[derive(Debug, Clone)]
pub struct ChartSeries {
    /// Series name (a literal string or cell reference like `"Sheet1!$A$1"`).
    pub name: String,
    /// Category axis data range (e.g., `"Sheet1!$A$2:$A$6"`).
    pub categories: String,
    /// Value axis data range (e.g., `"Sheet1!$B$2:$B$6"`).
    pub values: String,
    /// X-axis values for scatter/bubble charts (e.g., `"Sheet1!$A$2:$A$6"`).
    pub x_values: Option<String>,
    /// Bubble sizes for bubble charts (e.g., `"Sheet1!$C$2:$C$6"`).
    pub bubble_sizes: Option<String>,
}

/// Build a `ChartSpace` XML structure from a chart configuration.
pub fn build_chart_xml(config: &ChartConfig) -> ChartSpace {
    let title = config.title.as_ref().map(|t| build_chart_title(t));
    let legend = if config.show_legend {
        Some(Legend {
            legend_pos: StringVal {
                val: "b".to_string(),
            },
        })
    } else {
        None
    };
    let view_3d = build_view_3d(config);
    let plot_area = build_plot_area(config);

    ChartSpace {
        chart: Chart {
            title,
            view_3d,
            plot_area,
            legend,
            plot_vis_only: Some(BoolVal { val: true }),
        },
        ..ChartSpace::default()
    }
}

/// Build a drawing XML structure containing a chart reference.
#[deprecated(since = "1.3.0", note = "use Workbook::add_chart")]
pub fn build_drawing_with_chart(chart_ref_id: &str, from: MarkerType, to: MarkerType) -> WsDr {
    WsDr {
        two_cell_anchors: vec![build_chart_anchor(chart_ref_id, from, to, 2)],
        ..WsDr::default()
    }
}

/// Build a drawing XML structure containing a chart reference with a unique
/// non-visual drawing ID.
#[deprecated(since = "1.3.0", note = "use Workbook::add_chart")]
pub fn build_drawing_with_chart_id(
    chart_ref_id: &str,
    from: MarkerType,
    to: MarkerType,
    object_id: u32,
) -> WsDr {
    WsDr {
        two_cell_anchors: vec![build_chart_anchor(chart_ref_id, from, to, object_id)],
        ..WsDr::default()
    }
}

/// Build the two-cell anchor that shows the chart behind `chart_ref_id`.
/// `object_id` is the drawing object id of the chart frame.
pub(crate) fn build_chart_anchor(
    chart_ref_id: &str,
    from: MarkerType,
    to: MarkerType,
    object_id: u32,
) -> TwoCellAnchor {
    let graphic_frame = GraphicFrame {
        nv_graphic_frame_pr: NvGraphicFramePr {
            c_nv_pr: CNvPr {
                id: object_id,
                name: format!("Chart {}", object_id.saturating_sub(1)),
            },
            c_nv_graphic_frame_pr: CNvGraphicFramePr {},
        },
        xfrm: Xfrm {
            off: Offset { x: 0, y: 0 },
            ext: AExt { cx: 0, cy: 0 },
        },
        graphic: Graphic {
            graphic_data: GraphicData {
                uri: namespaces::DRAWING_ML_CHART.to_string(),
                chart: ChartRef {
                    xmlns_c: namespaces::DRAWING_ML_CHART.to_string(),
                    r_id: chart_ref_id.to_string(),
                },
            },
        },
    };
    TwoCellAnchor {
        from,
        to,
        graphic_frame: Some(graphic_frame),
        pic: None,
        shape: None,
        client_data: ClientData {},
    }
}

fn build_view_3d(config: &ChartConfig) -> Option<View3D> {
    if let Some(v) = &config.view_3d {
        return Some(View3D {
            rot_x: v.rot_x.map(|val| IntVal { val }),
            rot_y: v.rot_y.map(|val| IntVal { val }),
            depth_percent: v.depth_percent.map(|val| UintVal { val }),
            r_ang_ax: v.right_angle_axes.map(|val| BoolVal { val }),
            perspective: v.perspective.map(|val| UintVal { val }),
        });
    }
    if PlotKind::of(&config.chart_type).is_3d() {
        Some(View3D {
            rot_x: Some(IntVal { val: 15 }),
            rot_y: Some(IntVal { val: 20 }),
            depth_percent: None,
            r_ang_ax: Some(BoolVal { val: true }),
            perspective: Some(UintVal { val: 30 }),
        })
    } else {
        None
    }
}

fn build_series_text(series: &ChartSeries) -> Option<SeriesText> {
    if series.name.is_empty() {
        None
    } else if series.name.contains('!') {
        Some(SeriesText {
            str_ref: Some(StrRef {
                f: series.name.clone(),
            }),
            v: None,
        })
    } else {
        Some(SeriesText {
            str_ref: None,
            v: Some(series.name.clone()),
        })
    }
}

fn build_series(index: u32, series: &ChartSeries) -> Series {
    let tx = build_series_text(series);
    let cat = if series.categories.is_empty() {
        None
    } else {
        Some(CategoryRef {
            str_ref: Some(StrRef {
                f: series.categories.clone(),
            }),
            num_ref: None,
        })
    };
    let val = if series.values.is_empty() {
        None
    } else {
        Some(ValueRef {
            num_ref: Some(NumRef {
                f: series.values.clone(),
            }),
        })
    };
    Series {
        idx: UintVal { val: index },
        order: UintVal { val: index },
        tx,
        cat,
        val,
    }
}

fn build_scatter_series(index: u32, series: &ChartSeries) -> ScatterSeries {
    let tx = build_series_text(series);
    let x_val = series
        .x_values
        .as_ref()
        .or(if series.categories.is_empty() {
            None
        } else {
            Some(&series.categories)
        })
        .map(|ref_str| CategoryRef {
            str_ref: None,
            num_ref: Some(NumRef { f: ref_str.clone() }),
        });
    let y_val = if series.values.is_empty() {
        None
    } else {
        Some(ValueRef {
            num_ref: Some(NumRef {
                f: series.values.clone(),
            }),
        })
    };
    ScatterSeries {
        idx: UintVal { val: index },
        order: UintVal { val: index },
        tx,
        x_val,
        y_val,
    }
}

fn build_bubble_series(index: u32, series: &ChartSeries, is_3d: bool) -> BubbleSeries {
    let tx = build_series_text(series);
    let x_val = series
        .x_values
        .as_ref()
        .or(if series.categories.is_empty() {
            None
        } else {
            Some(&series.categories)
        })
        .map(|ref_str| CategoryRef {
            str_ref: None,
            num_ref: Some(NumRef { f: ref_str.clone() }),
        });
    let y_val = if series.values.is_empty() {
        None
    } else {
        Some(ValueRef {
            num_ref: Some(NumRef {
                f: series.values.clone(),
            }),
        })
    };
    let bubble_size = series.bubble_sizes.as_ref().map(|ref_str| ValueRef {
        num_ref: Some(NumRef { f: ref_str.clone() }),
    });
    BubbleSeries {
        idx: UintVal { val: index },
        order: UintVal { val: index },
        tx,
        x_val,
        y_val,
        bubble_size,
        bubble_3d: if is_3d {
            Some(BoolVal { val: true })
        } else {
            None
        },
    }
}

fn build_chart_title(text: &str) -> ChartTitle {
    ChartTitle {
        tx: TitleTx {
            rich: RichText {
                body_pr: BodyPr {},
                paragraphs: vec![Paragraph {
                    runs: vec![Run {
                        t: text.to_string(),
                    }],
                }],
            },
        },
    }
}

fn build_standard_axes() -> (Option<CatAx>, Option<ValAx>) {
    (
        Some(CatAx {
            ax_id: UintVal { val: 1 },
            scaling: Scaling {
                orientation: StringVal {
                    val: "minMax".to_string(),
                },
            },
            delete: BoolVal { val: false },
            ax_pos: StringVal {
                val: "b".to_string(),
            },
            cross_ax: UintVal { val: 2 },
        }),
        Some(ValAx {
            ax_id: UintVal { val: 2 },
            scaling: Scaling {
                orientation: StringVal {
                    val: "minMax".to_string(),
                },
            },
            delete: BoolVal { val: false },
            ax_pos: StringVal {
                val: "l".to_string(),
            },
            cross_ax: UintVal { val: 1 },
        }),
    )
}

fn build_ser_ax() -> SerAx {
    SerAx {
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
    }
}

fn standard_ax_ids() -> Vec<UintVal> {
    vec![UintVal { val: 1 }, UintVal { val: 2 }]
}

fn volume_ax_ids() -> Vec<UintVal> {
    vec![UintVal { val: 1 }, UintVal { val: 3 }]
}

fn build_volume_val_ax() -> ValAx {
    ValAx {
        ax_id: UintVal { val: 3 },
        scaling: Scaling {
            orientation: StringVal {
                val: "minMax".to_string(),
            },
        },
        delete: BoolVal { val: false },
        ax_pos: StringVal {
            val: "r".to_string(),
        },
        cross_ax: UintVal { val: 1 },
    }
}

/// Direction of the bars of a bar chart.
#[derive(Clone, Copy)]
enum BarDirection {
    Column,
    Bar,
}

impl BarDirection {
    /// The `ST_BarDir` value.
    fn as_str(self) -> &'static str {
        match self {
            Self::Column => "col",
            Self::Bar => "bar",
        }
    }
}

/// How the series of a bar, line or area chart combine.
#[derive(Clone, Copy)]
enum Grouping {
    Standard,
    Clustered,
    Stacked,
    PercentStacked,
}

impl Grouping {
    /// The `ST_Grouping` or `ST_BarGrouping` value.
    fn as_str(self) -> &'static str {
        match self {
            Self::Standard => "standard",
            Self::Clustered => "clustered",
            Self::Stacked => "stacked",
            Self::PercentStacked => "percentStacked",
        }
    }

    /// Whether the series are drawn on top of each other.
    fn is_stacked(self) -> bool {
        matches!(self, Self::Stacked | Self::PercentStacked)
    }
}

/// The chart family of a `ChartType` with the settings that distinguish its members.
#[derive(Clone, Copy)]
enum PlotKind {
    Bar(BarDirection, Grouping),
    /// The last field is the `ST_Shape` value, or `None` for the default box.
    Bar3D(BarDirection, Grouping, Option<&'static str>),
    /// Columns for the first half of the series and lines for the rest.
    ColumnLine(Grouping),
    Line(Grouping),
    Line3D(Grouping),
    Area(Grouping),
    Area3D(Grouping),
    Pie,
    Pie3D,
    Doughnut,
    /// The field is the `ST_OfPieType` value.
    OfPie(&'static str),
    /// The field is the `ST_ScatterStyle` value.
    Scatter(&'static str),
    Bubble {
        bubble_3d: bool,
    },
    /// The field is the `ST_RadarStyle` value.
    Radar(&'static str),
    /// With `volume`, the first series becomes a column chart on its own value axis.
    Stock {
        volume: bool,
        up_down_bars: bool,
    },
    Surface {
        wireframe: Option<bool>,
    },
    Surface3D {
        wireframe: Option<bool>,
    },
}

impl PlotKind {
    /// Look up the family and settings of `chart_type`.
    fn of(chart_type: &ChartType) -> Self {
        use BarDirection::{Bar, Column};
        use Grouping::{Clustered, PercentStacked, Stacked, Standard};

        match chart_type {
            ChartType::Col => Self::Bar(Column, Clustered),
            ChartType::ColStacked => Self::Bar(Column, Stacked),
            ChartType::ColPercentStacked => Self::Bar(Column, PercentStacked),
            ChartType::Bar => Self::Bar(Bar, Clustered),
            ChartType::BarStacked => Self::Bar(Bar, Stacked),
            ChartType::BarPercentStacked => Self::Bar(Bar, PercentStacked),
            ChartType::Col3D => Self::Bar3D(Column, Clustered, None),
            ChartType::Col3DStacked => Self::Bar3D(Column, Stacked, None),
            ChartType::Col3DPercentStacked => Self::Bar3D(Column, PercentStacked, None),
            ChartType::Bar3D => Self::Bar3D(Bar, Clustered, None),
            ChartType::Bar3DStacked => Self::Bar3D(Bar, Stacked, None),
            ChartType::Bar3DPercentStacked => Self::Bar3D(Bar, PercentStacked, None),
            ChartType::Col3DCone => Self::Bar3D(Column, Clustered, Some("cone")),
            ChartType::Col3DConeStacked => Self::Bar3D(Column, Stacked, Some("cone")),
            ChartType::Col3DConePercentStacked => Self::Bar3D(Column, PercentStacked, Some("cone")),
            ChartType::Col3DPyramid => Self::Bar3D(Column, Clustered, Some("pyramid")),
            ChartType::Col3DPyramidStacked => Self::Bar3D(Column, Stacked, Some("pyramid")),
            ChartType::Col3DPyramidPercentStacked => {
                Self::Bar3D(Column, PercentStacked, Some("pyramid"))
            }
            ChartType::Col3DCylinder => Self::Bar3D(Column, Clustered, Some("cylinder")),
            ChartType::Col3DCylinderStacked => Self::Bar3D(Column, Stacked, Some("cylinder")),
            ChartType::Col3DCylinderPercentStacked => {
                Self::Bar3D(Column, PercentStacked, Some("cylinder"))
            }
            ChartType::ColLine => Self::ColumnLine(Clustered),
            ChartType::ColLineStacked => Self::ColumnLine(Stacked),
            ChartType::ColLinePercentStacked => Self::ColumnLine(PercentStacked),
            ChartType::Line => Self::Line(Standard),
            ChartType::LineStacked => Self::Line(Stacked),
            ChartType::LinePercentStacked => Self::Line(PercentStacked),
            ChartType::Line3D => Self::Line3D(Standard),
            ChartType::Area => Self::Area(Standard),
            ChartType::AreaStacked => Self::Area(Stacked),
            ChartType::AreaPercentStacked => Self::Area(PercentStacked),
            ChartType::Area3D => Self::Area3D(Standard),
            ChartType::Area3DStacked => Self::Area3D(Stacked),
            ChartType::Area3DPercentStacked => Self::Area3D(PercentStacked),
            ChartType::Pie => Self::Pie,
            ChartType::Pie3D => Self::Pie3D,
            ChartType::Doughnut => Self::Doughnut,
            ChartType::PieOfPie => Self::OfPie("pie"),
            ChartType::BarOfPie => Self::OfPie("bar"),
            ChartType::Scatter => Self::Scatter("lineMarker"),
            ChartType::ScatterLine => Self::Scatter("line"),
            ChartType::ScatterSmooth => Self::Scatter("smoothMarker"),
            ChartType::Bubble => Self::Bubble { bubble_3d: false },
            ChartType::Bubble3D => Self::Bubble { bubble_3d: true },
            ChartType::Radar => Self::Radar("standard"),
            ChartType::RadarFilled => Self::Radar("filled"),
            ChartType::RadarMarker => Self::Radar("marker"),
            ChartType::StockHLC => Self::Stock {
                volume: false,
                up_down_bars: false,
            },
            ChartType::StockOHLC => Self::Stock {
                volume: false,
                up_down_bars: true,
            },
            ChartType::StockVHLC => Self::Stock {
                volume: true,
                up_down_bars: false,
            },
            ChartType::StockVOHLC => Self::Stock {
                volume: true,
                up_down_bars: true,
            },
            ChartType::Surface => Self::Surface { wireframe: None },
            ChartType::SurfaceWireframe | ChartType::WireframeContour => Self::Surface {
                wireframe: Some(true),
            },
            ChartType::Contour => Self::Surface {
                wireframe: Some(false),
            },
            ChartType::Surface3D => Self::Surface3D { wireframe: None },
            ChartType::SurfaceWireframe3D => Self::Surface3D {
                wireframe: Some(true),
            },
        }
    }

    /// Whether the chart is drawn in a 3D view. 3D bubbles are shaded but plotted flat.
    fn is_3d(self) -> bool {
        matches!(
            self,
            Self::Bar3D(..)
                | Self::Line3D(_)
                | Self::Area3D(_)
                | Self::Pie3D
                | Self::Surface3D { .. }
        )
    }

    /// Whether the chart has a category and a value axis.
    fn has_axes(self) -> bool {
        !matches!(
            self,
            Self::Pie | Self::Pie3D | Self::Doughnut | Self::OfPie(_)
        )
    }

    /// Whether the chart also has a series axis.
    fn has_series_axis(self) -> bool {
        matches!(self, Self::Surface { .. } | Self::Surface3D { .. })
    }
}

fn string_val(val: &str) -> StringVal {
    StringVal {
        val: val.to_string(),
    }
}

/// Build the `c:barChart` element of a 2D bar or column chart. Stacked bars overlap fully;
/// without `c:overlap` the segments of a stack are drawn side by side.
fn bar_chart(
    direction: BarDirection,
    grouping: Grouping,
    series: Vec<Series>,
    ax_ids: Vec<UintVal>,
) -> BarChart {
    BarChart {
        bar_dir: string_val(direction.as_str()),
        grouping: string_val(grouping.as_str()),
        series,
        overlap: grouping.is_stacked().then_some(IntVal { val: 100 }),
        ax_ids,
        ..BarChart::default()
    }
}

/// Convert the configured series with `build`, which receives the series position.
fn map_series<T>(config: &ChartConfig, build: impl Fn(u32, &ChartSeries) -> T) -> Vec<T> {
    (0..)
        .zip(&config.series)
        .map(|(i, s)| build(i, s))
        .collect()
}

/// Build the plot area: the chart elements of the configured type and their axes.
fn build_plot_area(config: &ChartConfig) -> PlotArea {
    let kind = PlotKind::of(&config.chart_type);
    let mut plot_area = PlotArea {
        layout: Some(Layout {}),
        ..PlotArea::default()
    };
    let mut ax_ids = vec![];
    if kind.has_axes() {
        (plot_area.cat_ax, plot_area.val_ax) = build_standard_axes();
        ax_ids = standard_ax_ids();
    }
    if kind.has_series_axis() {
        plot_area.ser_ax = Some(build_ser_ax());
        ax_ids.push(UintVal { val: 3 });
    }
    let mut series = map_series(config, build_series);

    match kind {
        PlotKind::Bar(direction, grouping) => {
            plot_area.bar_chart = Some(bar_chart(direction, grouping, series, ax_ids));
        }
        PlotKind::Bar3D(direction, grouping, shape) => {
            plot_area.bar_3d_chart = Some(Bar3DChart {
                bar_dir: string_val(direction.as_str()),
                grouping: string_val(grouping.as_str()),
                series,
                shape: shape.map(string_val),
                ax_ids,
            });
        }
        PlotKind::ColumnLine(grouping) => {
            let line_series = series.split_off(series.len().div_ceil(2));
            plot_area.bar_chart = Some(bar_chart(
                BarDirection::Column,
                grouping,
                series,
                ax_ids.clone(),
            ));
            plot_area.line_chart = Some(LineChart {
                grouping: string_val(Grouping::Standard.as_str()),
                series: line_series,
                ax_ids,
            });
        }
        PlotKind::Line(grouping) => {
            plot_area.line_chart = Some(LineChart {
                grouping: string_val(grouping.as_str()),
                series,
                ax_ids,
            });
        }
        PlotKind::Line3D(grouping) => {
            plot_area.line_3d_chart = Some(Line3DChart {
                grouping: string_val(grouping.as_str()),
                series,
                ax_ids,
            });
        }
        PlotKind::Area(grouping) => {
            plot_area.area_chart = Some(AreaChart {
                grouping: string_val(grouping.as_str()),
                series,
                ax_ids,
            });
        }
        PlotKind::Area3D(grouping) => {
            plot_area.area_3d_chart = Some(Area3DChart {
                grouping: string_val(grouping.as_str()),
                series,
                ax_ids,
            });
        }
        PlotKind::Pie => plot_area.pie_chart = Some(PieChart { series }),
        PlotKind::Pie3D => plot_area.pie_3d_chart = Some(Pie3DChart { series }),
        PlotKind::Doughnut => {
            plot_area.doughnut_chart = Some(DoughnutChart {
                series,
                hole_size: Some(UintVal { val: 50 }),
            });
        }
        PlotKind::OfPie(of_pie_type) => {
            plot_area.of_pie_chart = Some(OfPieChart {
                of_pie_type: string_val(of_pie_type),
                series,
                ser_lines: Some(SerLines {}),
            });
        }
        PlotKind::Scatter(style) => {
            plot_area.scatter_chart = Some(ScatterChart {
                scatter_style: string_val(style),
                series: map_series(config, build_scatter_series),
                ax_ids,
            });
        }
        PlotKind::Bubble { bubble_3d } => {
            plot_area.bubble_chart = Some(BubbleChart {
                series: map_series(config, |i, s| build_bubble_series(i, s, bubble_3d)),
                ax_ids,
            });
        }
        PlotKind::Radar(style) => {
            plot_area.radar_chart = Some(RadarChart {
                radar_style: string_val(style),
                series,
                ax_ids,
            });
        }
        PlotKind::Stock {
            volume,
            up_down_bars,
        } => {
            if volume {
                let price_series = series.split_off(series.len().min(1));
                let volume_series = std::mem::replace(&mut series, price_series);
                plot_area.bar_chart = Some(bar_chart(
                    BarDirection::Column,
                    Grouping::Clustered,
                    volume_series,
                    volume_ax_ids(),
                ));
                plot_area.additional_val_axes.push(build_volume_val_ax());
            }
            plot_area.stock_chart = Some(StockChart {
                series,
                hi_low_lines: Some(HighLowLines {}),
                up_down_bars: up_down_bars.then_some(UpDownBars {}),
                ax_ids,
            });
        }
        PlotKind::Surface { wireframe } => {
            plot_area.surface_chart = Some(SurfaceChart {
                wireframe: wireframe.map(|val| BoolVal { val }),
                series,
                ax_ids,
            });
        }
        PlotKind::Surface3D { wireframe } => {
            plot_area.surface_3d_chart = Some(Surface3DChart {
                wireframe: wireframe.map(|val| BoolVal { val }),
                series,
                ax_ids,
            });
        }
    }

    plot_area
}

#[cfg(test)]
mod tests {
    use super::*;

    fn ss() -> Vec<ChartSeries> {
        vec![ChartSeries {
            name: "Revenue".into(),
            categories: "Sheet1!$A$2:$A$6".into(),
            values: "Sheet1!$B$2:$B$6".into(),
            x_values: None,
            bubble_sizes: None,
        }]
    }

    fn mc(chart_type: ChartType) -> ChartConfig {
        ChartConfig {
            chart_type,
            title: None,
            series: ss(),
            show_legend: false,
            view_3d: None,
        }
    }

    #[test]
    fn test_build_chart_xml_col() {
        let config = ChartConfig {
            chart_type: ChartType::Col,
            title: Some("Sales Chart".into()),
            series: ss(),
            show_legend: true,
            view_3d: None,
        };
        let cs = build_chart_xml(&config);
        assert!(cs.chart.title.is_some());
        assert!(cs.chart.legend.is_some());
        assert!(cs.chart.plot_area.bar_chart.is_some());
        assert!(cs.chart.plot_area.line_chart.is_none());
        assert!(cs.chart.plot_area.pie_chart.is_none());
        assert!(cs.chart.view_3d.is_none());
        let bar = cs.chart.plot_area.bar_chart.unwrap();
        assert_eq!(bar.bar_dir.val, "col");
        assert_eq!(bar.grouping.val, "clustered");
        assert_eq!(bar.series.len(), 1);
        assert_eq!(bar.ax_ids.len(), 2);
    }

    #[test]
    fn test_build_chart_xml_bar() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Bar,
            title: None,
            series: vec![],
            show_legend: false,
            view_3d: None,
        });
        assert!(cs.chart.title.is_none());
        assert!(cs.chart.legend.is_none());
        let bar = cs.chart.plot_area.bar_chart.unwrap();
        assert_eq!(bar.bar_dir.val, "bar");
        assert_eq!(bar.grouping.val, "clustered");
    }

    /// Names the chart elements of a plot area with the settings that tell chart types apart.
    fn describe(plot: &PlotArea) -> String {
        let mut charts = vec![];
        if let Some(bar) = &plot.bar_chart {
            let overlap = match &bar.overlap {
                Some(overlap) => format!(" overlap={}", overlap.val),
                None => String::new(),
            };
            charts.push(format!(
                "bar {} {}{overlap}",
                bar.bar_dir.val, bar.grouping.val
            ));
        }
        if let Some(bar) = &plot.bar_3d_chart {
            let shape = bar.shape.as_ref().map_or("box", |shape| &shape.val);
            charts.push(format!(
                "bar3D {} {} {shape}",
                bar.bar_dir.val, bar.grouping.val
            ));
        }
        if let Some(line) = &plot.line_chart {
            charts.push(format!("line {}", line.grouping.val));
        }
        if let Some(area) = &plot.area_chart {
            charts.push(format!("area {}", area.grouping.val));
        }
        if let Some(area) = &plot.area_3d_chart {
            charts.push(format!("area3D {}", area.grouping.val));
        }
        if let Some(stock) = &plot.stock_chart {
            let mut text = "stock".to_string();
            if stock.hi_low_lines.is_some() {
                text.push_str(" hiLow");
            }
            if stock.up_down_bars.is_some() {
                text.push_str(" upDown");
            }
            charts.push(text);
        }
        charts.join(" + ")
    }

    #[test]
    fn test_stacked_3d_and_stock_variants() {
        // Chart type, its plot area, and whether a 3D view is added.
        let cases = [
            (ChartType::ColStacked, "bar col stacked overlap=100", false),
            (
                ChartType::ColPercentStacked,
                "bar col percentStacked overlap=100",
                false,
            ),
            (ChartType::BarStacked, "bar bar stacked overlap=100", false),
            (
                ChartType::BarPercentStacked,
                "bar bar percentStacked overlap=100",
                false,
            ),
            (ChartType::Col3DStacked, "bar3D col stacked box", true),
            (
                ChartType::Col3DPercentStacked,
                "bar3D col percentStacked box",
                true,
            ),
            (ChartType::Bar3D, "bar3D bar clustered box", true),
            (ChartType::Bar3DStacked, "bar3D bar stacked box", true),
            (
                ChartType::Bar3DPercentStacked,
                "bar3D bar percentStacked box",
                true,
            ),
            (ChartType::Col3DCone, "bar3D col clustered cone", true),
            (ChartType::Col3DConeStacked, "bar3D col stacked cone", true),
            (
                ChartType::Col3DConePercentStacked,
                "bar3D col percentStacked cone",
                true,
            ),
            (ChartType::Col3DPyramid, "bar3D col clustered pyramid", true),
            (
                ChartType::Col3DPyramidStacked,
                "bar3D col stacked pyramid",
                true,
            ),
            (
                ChartType::Col3DPyramidPercentStacked,
                "bar3D col percentStacked pyramid",
                true,
            ),
            (
                ChartType::Col3DCylinder,
                "bar3D col clustered cylinder",
                true,
            ),
            (
                ChartType::Col3DCylinderStacked,
                "bar3D col stacked cylinder",
                true,
            ),
            (
                ChartType::Col3DCylinderPercentStacked,
                "bar3D col percentStacked cylinder",
                true,
            ),
            (ChartType::LineStacked, "line stacked", false),
            (ChartType::LinePercentStacked, "line percentStacked", false),
            (ChartType::AreaStacked, "area stacked", false),
            (ChartType::AreaPercentStacked, "area percentStacked", false),
            (ChartType::Area3D, "area3D standard", true),
            (ChartType::Area3DStacked, "area3D stacked", true),
            (
                ChartType::Area3DPercentStacked,
                "area3D percentStacked",
                true,
            ),
            (ChartType::StockHLC, "stock hiLow", false),
            (ChartType::StockOHLC, "stock hiLow upDown", false),
            (
                ChartType::StockVHLC,
                "bar col clustered + stock hiLow",
                false,
            ),
            (
                ChartType::StockVOHLC,
                "bar col clustered + stock hiLow upDown",
                false,
            ),
        ];
        for (chart_type, plot, has_view_3d) in cases {
            let cs = build_chart_xml(&mc(chart_type.clone()));
            assert_eq!(describe(&cs.chart.plot_area), plot, "{chart_type:?}");
            assert_eq!(cs.chart.view_3d.is_some(), has_view_3d, "{chart_type:?}");
        }
    }

    #[test]
    fn test_line() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Line,
            title: Some("Trend".into()),
            series: vec![ChartSeries {
                name: "Sheet1!$A$1".into(),
                categories: "Sheet1!$A$2:$A$6".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        });
        assert!(cs.chart.plot_area.line_chart.is_some());
        let line = cs.chart.plot_area.line_chart.unwrap();
        assert_eq!(line.grouping.val, "standard");
        assert_eq!(line.series.len(), 1);
        let tx = line.series[0].tx.as_ref().unwrap();
        assert!(tx.str_ref.is_some());
        assert!(tx.v.is_none());
    }

    #[test]
    fn test_pie() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Pie,
            title: Some("Distribution".into()),
            series: vec![ChartSeries {
                name: "Data".into(),
                categories: "Sheet1!$A$2:$A$6".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        });
        assert!(cs.chart.plot_area.pie_chart.is_some());
        assert!(cs.chart.plot_area.cat_ax.is_none());
        assert!(cs.chart.plot_area.val_ax.is_none());
        let pie = cs.chart.plot_area.pie_chart.unwrap();
        let tx = pie.series[0].tx.as_ref().unwrap();
        assert!(tx.str_ref.is_none());
        assert_eq!(tx.v.as_deref(), Some("Data"));
    }

    #[test]
    fn test_no_legend() {
        let cs = build_chart_xml(&mc(ChartType::Col));
        assert!(cs.chart.legend.is_none());
    }

    #[test]
    fn test_axes_present_for_non_pie() {
        let cs = build_chart_xml(&mc(ChartType::Line));
        assert!(cs.chart.plot_area.cat_ax.is_some());
        assert!(cs.chart.plot_area.val_ax.is_some());
    }

    #[test]
    fn test_build_chart_anchor() {
        let from = MarkerType {
            col: 1,
            col_off: 0,
            row: 1,
            row_off: 0,
        };
        let to = MarkerType {
            col: 10,
            col_off: 0,
            row: 15,
            row_off: 0,
        };
        let anchor = build_chart_anchor("rId1", from, to, 2);
        assert_eq!(anchor.from.col, 1);
        assert_eq!(anchor.to.col, 10);
        let gf = anchor.graphic_frame.as_ref().unwrap();
        assert_eq!(gf.graphic.graphic_data.chart.r_id, "rId1");
    }

    #[test]
    fn test_series_literal_name() {
        let s = ChartSeries {
            name: "MyName".into(),
            categories: "Sheet1!$A$2:$A$6".into(),
            values: "Sheet1!$B$2:$B$6".into(),
            x_values: None,
            bubble_sizes: None,
        };
        let xs = build_series(0, &s);
        let tx = xs.tx.as_ref().unwrap();
        assert!(tx.str_ref.is_none());
        assert_eq!(tx.v.as_deref(), Some("MyName"));
    }

    #[test]
    fn test_series_cell_ref_name() {
        let s = ChartSeries {
            name: "Sheet1!$C$1".into(),
            categories: "".into(),
            values: "Sheet1!$B$2:$B$6".into(),
            x_values: None,
            bubble_sizes: None,
        };
        let xs = build_series(0, &s);
        let tx = xs.tx.as_ref().unwrap();
        assert!(tx.str_ref.is_some());
        assert!(tx.v.is_none());
        assert!(xs.cat.is_none());
    }

    #[test]
    fn test_series_empty_name() {
        let s = ChartSeries {
            name: "".into(),
            categories: "Sheet1!$A$2:$A$6".into(),
            values: "Sheet1!$B$2:$B$6".into(),
            x_values: None,
            bubble_sizes: None,
        };
        let xs = build_series(0, &s);
        assert!(xs.tx.is_none());
    }

    #[test]
    fn test_multiple_series() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Col,
            title: None,
            series: vec![
                ChartSeries {
                    name: "A".into(),
                    categories: "Sheet1!$A$2:$A$6".into(),
                    values: "Sheet1!$B$2:$B$6".into(),
                    x_values: None,
                    bubble_sizes: None,
                },
                ChartSeries {
                    name: "B".into(),
                    categories: "Sheet1!$A$2:$A$6".into(),
                    values: "Sheet1!$C$2:$C$6".into(),
                    x_values: None,
                    bubble_sizes: None,
                },
            ],
            show_legend: true,
            view_3d: None,
        });
        let bar = cs.chart.plot_area.bar_chart.unwrap();
        assert_eq!(bar.series.len(), 2);
        assert_eq!(bar.series[0].idx.val, 0);
        assert_eq!(bar.series[1].idx.val, 1);
    }

    #[test]
    fn test_area_chart() {
        let cs = build_chart_xml(&mc(ChartType::Area));
        assert!(cs.chart.plot_area.area_chart.is_some());
        let a = cs.chart.plot_area.area_chart.unwrap();
        assert_eq!(a.grouping.val, "standard");
        assert_eq!(a.ax_ids.len(), 2);
        assert!(cs.chart.view_3d.is_none());
    }

    #[test]
    fn test_col_3d() {
        let cs = build_chart_xml(&mc(ChartType::Col3D));
        assert!(cs.chart.view_3d.is_some());
        let b = cs.chart.plot_area.bar_3d_chart.unwrap();
        assert_eq!(b.bar_dir.val, "col");
        assert_eq!(b.grouping.val, "clustered");
        assert!(b.shape.is_none());
    }

    #[test]
    fn test_line_3d() {
        let cs = build_chart_xml(&mc(ChartType::Line3D));
        assert!(cs.chart.view_3d.is_some());
        assert!(cs.chart.plot_area.line_3d_chart.is_some());
    }

    #[test]
    fn test_pie_3d() {
        let cs = build_chart_xml(&mc(ChartType::Pie3D));
        assert!(cs.chart.view_3d.is_some());
        assert!(cs.chart.plot_area.pie_3d_chart.is_some());
        assert!(cs.chart.plot_area.cat_ax.is_none());
    }

    #[test]
    fn test_doughnut() {
        let cs = build_chart_xml(&mc(ChartType::Doughnut));
        assert!(cs.chart.plot_area.doughnut_chart.is_some());
        assert!(cs.chart.plot_area.cat_ax.is_none());
        let d = cs.chart.plot_area.doughnut_chart.unwrap();
        assert_eq!(d.hole_size.as_ref().unwrap().val, 50);
    }

    #[test]
    fn test_scatter() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Scatter,
            title: None,
            series: vec![ChartSeries {
                name: "XY".into(),
                categories: "Sheet1!$A$2:$A$6".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        });
        let sc = cs.chart.plot_area.scatter_chart.unwrap();
        assert_eq!(sc.scatter_style.val, "lineMarker");
        assert_eq!(sc.series.len(), 1);
        let s = &sc.series[0];
        assert_eq!(
            s.x_val.as_ref().unwrap().num_ref.as_ref().unwrap().f,
            "Sheet1!$A$2:$A$6"
        );
        assert_eq!(
            s.y_val.as_ref().unwrap().num_ref.as_ref().unwrap().f,
            "Sheet1!$B$2:$B$6"
        );
    }

    #[test]
    fn test_scatter_explicit_x() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Scatter,
            title: None,
            series: vec![ChartSeries {
                name: "".into(),
                categories: "Sheet1!$A$2:$A$6".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: Some("Sheet1!$D$2:$D$6".into()),
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        });
        let s = &cs.chart.plot_area.scatter_chart.unwrap().series[0];
        assert_eq!(
            s.x_val.as_ref().unwrap().num_ref.as_ref().unwrap().f,
            "Sheet1!$D$2:$D$6"
        );
    }

    #[test]
    fn test_scatter_line() {
        let cs = build_chart_xml(&mc(ChartType::ScatterLine));
        assert_eq!(
            cs.chart.plot_area.scatter_chart.unwrap().scatter_style.val,
            "line"
        );
    }

    #[test]
    fn test_scatter_smooth() {
        let cs = build_chart_xml(&mc(ChartType::ScatterSmooth));
        assert_eq!(
            cs.chart.plot_area.scatter_chart.unwrap().scatter_style.val,
            "smoothMarker"
        );
    }

    #[test]
    fn test_bubble() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Bubble,
            title: None,
            series: vec![ChartSeries {
                name: "B".into(),
                categories: "Sheet1!$A$2:$A$6".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: None,
                bubble_sizes: Some("Sheet1!$C$2:$C$6".into()),
            }],
            show_legend: false,
            view_3d: None,
        });
        let b = cs.chart.plot_area.bubble_chart.unwrap();
        assert_eq!(b.series.len(), 1);
        assert_eq!(
            b.series[0]
                .bubble_size
                .as_ref()
                .unwrap()
                .num_ref
                .as_ref()
                .unwrap()
                .f,
            "Sheet1!$C$2:$C$6"
        );
    }

    #[test]
    fn test_radar() {
        let cs = build_chart_xml(&mc(ChartType::Radar));
        assert_eq!(
            cs.chart.plot_area.radar_chart.unwrap().radar_style.val,
            "standard"
        );
    }

    #[test]
    fn test_radar_filled() {
        let cs = build_chart_xml(&mc(ChartType::RadarFilled));
        assert_eq!(
            cs.chart.plot_area.radar_chart.unwrap().radar_style.val,
            "filled"
        );
    }

    #[test]
    fn test_radar_marker() {
        let cs = build_chart_xml(&mc(ChartType::RadarMarker));
        assert_eq!(
            cs.chart.plot_area.radar_chart.unwrap().radar_style.val,
            "marker"
        );
    }

    #[test]
    fn test_surface() {
        let cs = build_chart_xml(&mc(ChartType::Surface));
        assert!(cs.chart.plot_area.surface_chart.is_some());
        assert!(cs.chart.plot_area.ser_ax.is_some());
        let sf = cs.chart.plot_area.surface_chart.unwrap();
        assert!(sf.wireframe.is_none());
        assert_eq!(sf.ax_ids.len(), 3);
    }

    #[test]
    fn test_surface_wireframe() {
        let cs = build_chart_xml(&mc(ChartType::SurfaceWireframe));
        let sf = cs.chart.plot_area.surface_chart.unwrap();
        assert!(sf.wireframe.as_ref().unwrap().val);
        assert_eq!(sf.ax_ids.len(), 3);
    }

    #[test]
    fn test_surface_3d() {
        let cs = build_chart_xml(&mc(ChartType::Surface3D));
        assert!(cs.chart.view_3d.is_some());
        assert!(cs.chart.plot_area.surface_3d_chart.is_some());
        assert!(cs.chart.plot_area.ser_ax.is_some());
    }

    #[test]
    fn test_surface_wireframe_3d() {
        let cs = build_chart_xml(&mc(ChartType::SurfaceWireframe3D));
        assert!(cs.chart.view_3d.is_some());
        let sf = cs.chart.plot_area.surface_3d_chart.unwrap();
        assert!(sf.wireframe.as_ref().unwrap().val);
    }

    #[test]
    fn test_col_line_combo() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::ColLine,
            title: None,
            series: vec![
                ChartSeries {
                    name: "A".into(),
                    categories: "Sheet1!$A$2:$A$6".into(),
                    values: "Sheet1!$B$2:$B$6".into(),
                    x_values: None,
                    bubble_sizes: None,
                },
                ChartSeries {
                    name: "B".into(),
                    categories: "Sheet1!$A$2:$A$6".into(),
                    values: "Sheet1!$C$2:$C$6".into(),
                    x_values: None,
                    bubble_sizes: None,
                },
            ],
            show_legend: true,
            view_3d: None,
        });
        assert!(cs.chart.plot_area.bar_chart.is_some());
        assert!(cs.chart.plot_area.line_chart.is_some());
        let bar = cs.chart.plot_area.bar_chart.unwrap();
        assert_eq!(bar.grouping.val, "clustered");
        assert_eq!(bar.series.len(), 1);
        assert_eq!(cs.chart.plot_area.line_chart.unwrap().series.len(), 1);
    }

    #[test]
    fn test_col_line_stacked_combo() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::ColLineStacked,
            title: None,
            series: vec![
                ChartSeries {
                    name: "A".into(),
                    categories: "".into(),
                    values: "Sheet1!$B$2:$B$6".into(),
                    x_values: None,
                    bubble_sizes: None,
                },
                ChartSeries {
                    name: "B".into(),
                    categories: "".into(),
                    values: "Sheet1!$C$2:$C$6".into(),
                    x_values: None,
                    bubble_sizes: None,
                },
                ChartSeries {
                    name: "C".into(),
                    categories: "".into(),
                    values: "Sheet1!$D$2:$D$6".into(),
                    x_values: None,
                    bubble_sizes: None,
                },
            ],
            show_legend: false,
            view_3d: None,
        });
        let bar = cs.chart.plot_area.bar_chart.unwrap();
        assert_eq!(bar.grouping.val, "stacked");
        assert_eq!(bar.series.len(), 2);
        assert_eq!(cs.chart.plot_area.line_chart.unwrap().series.len(), 1);
    }

    #[test]
    fn test_col_line_percent_stacked_combo() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::ColLinePercentStacked,
            title: None,
            series: vec![ChartSeries {
                name: "A".into(),
                categories: "".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        });
        let bar = cs.chart.plot_area.bar_chart.unwrap();
        assert_eq!(bar.grouping.val, "percentStacked");
        assert_eq!(bar.series.len(), 1);
        assert_eq!(cs.chart.plot_area.line_chart.unwrap().series.len(), 0);
    }

    #[test]
    fn test_view_3d_explicit() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Col3D,
            title: None,
            series: vec![],
            show_legend: false,
            view_3d: Some(View3DConfig {
                rot_x: Some(30),
                rot_y: Some(40),
                depth_percent: Some(200),
                right_angle_axes: Some(false),
                perspective: Some(10),
            }),
        });
        let v = cs.chart.view_3d.unwrap();
        assert_eq!(v.rot_x.unwrap().val, 30);
        assert_eq!(v.rot_y.unwrap().val, 40);
        assert_eq!(v.depth_percent.unwrap().val, 200);
        assert!(!v.r_ang_ax.unwrap().val);
        assert_eq!(v.perspective.unwrap().val, 10);
    }

    #[test]
    fn test_view_3d_auto_defaults() {
        let cs = build_chart_xml(&mc(ChartType::Col3D));
        let v = cs.chart.view_3d.unwrap();
        assert_eq!(v.rot_x.unwrap().val, 15);
        assert_eq!(v.rot_y.unwrap().val, 20);
        assert!(v.r_ang_ax.unwrap().val);
        assert_eq!(v.perspective.unwrap().val, 30);
    }

    #[test]
    fn test_non_3d_no_view() {
        let cs = build_chart_xml(&mc(ChartType::Col));
        assert!(cs.chart.view_3d.is_none());
    }

    #[test]
    fn test_every_chart_type_builds_without_series() {
        let types = [
            ChartType::Col,
            ChartType::ColStacked,
            ChartType::ColPercentStacked,
            ChartType::Bar,
            ChartType::BarStacked,
            ChartType::BarPercentStacked,
            ChartType::Line,
            ChartType::Pie,
            ChartType::Area,
            ChartType::AreaStacked,
            ChartType::AreaPercentStacked,
            ChartType::Area3D,
            ChartType::Area3DStacked,
            ChartType::Area3DPercentStacked,
            ChartType::Col3D,
            ChartType::Col3DStacked,
            ChartType::Col3DPercentStacked,
            ChartType::Bar3D,
            ChartType::Bar3DStacked,
            ChartType::Bar3DPercentStacked,
            ChartType::LineStacked,
            ChartType::LinePercentStacked,
            ChartType::Line3D,
            ChartType::Pie3D,
            ChartType::Doughnut,
            ChartType::Scatter,
            ChartType::ScatterLine,
            ChartType::ScatterSmooth,
            ChartType::Radar,
            ChartType::RadarFilled,
            ChartType::RadarMarker,
            ChartType::StockHLC,
            ChartType::StockOHLC,
            ChartType::StockVHLC,
            ChartType::StockVOHLC,
            ChartType::Bubble,
            ChartType::Surface,
            ChartType::Surface3D,
            ChartType::SurfaceWireframe,
            ChartType::SurfaceWireframe3D,
            ChartType::ColLine,
            ChartType::ColLineStacked,
            ChartType::ColLinePercentStacked,
            ChartType::PieOfPie,
            ChartType::BarOfPie,
            ChartType::Col3DCone,
            ChartType::Col3DConeStacked,
            ChartType::Col3DConePercentStacked,
            ChartType::Col3DPyramid,
            ChartType::Col3DPyramidStacked,
            ChartType::Col3DPyramidPercentStacked,
            ChartType::Col3DCylinder,
            ChartType::Col3DCylinderStacked,
            ChartType::Col3DCylinderPercentStacked,
            ChartType::Contour,
            ChartType::WireframeContour,
            ChartType::Bubble3D,
        ];
        for ct in &types {
            let _ = build_chart_xml(&ChartConfig {
                chart_type: ct.clone(),
                title: None,
                series: vec![],
                show_legend: false,
                view_3d: None,
            });
        }
    }

    #[test]
    fn test_scatter_empty_categories() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Scatter,
            title: None,
            series: vec![ChartSeries {
                name: "".into(),
                categories: "".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        });
        let s = &cs.chart.plot_area.scatter_chart.unwrap().series[0];
        assert!(s.x_val.is_none());
        assert!(s.y_val.is_some());
    }

    #[test]
    fn test_bubble_no_sizes() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Bubble,
            title: None,
            series: vec![ChartSeries {
                name: "".into(),
                categories: "Sheet1!$A$2:$A$6".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        });
        assert!(cs.chart.plot_area.bubble_chart.unwrap().series[0]
            .bubble_size
            .is_none());
    }

    #[test]
    fn test_pie_of_pie() {
        let cs = build_chart_xml(&mc(ChartType::PieOfPie));
        assert!(cs.chart.plot_area.of_pie_chart.is_some());
        assert!(cs.chart.plot_area.cat_ax.is_none());
        assert!(cs.chart.plot_area.val_ax.is_none());
        let op = cs.chart.plot_area.of_pie_chart.unwrap();
        assert_eq!(op.of_pie_type.val, "pie");
        assert!(op.ser_lines.is_some());
        assert_eq!(op.series.len(), 1);
    }

    #[test]
    fn test_bar_of_pie() {
        let cs = build_chart_xml(&mc(ChartType::BarOfPie));
        assert!(cs.chart.plot_area.of_pie_chart.is_some());
        assert!(cs.chart.plot_area.cat_ax.is_none());
        let op = cs.chart.plot_area.of_pie_chart.unwrap();
        assert_eq!(op.of_pie_type.val, "bar");
        assert!(op.ser_lines.is_some());
    }

    #[test]
    fn test_contour() {
        let cs = build_chart_xml(&mc(ChartType::Contour));
        assert!(cs.chart.plot_area.surface_chart.is_some());
        assert!(cs.chart.plot_area.ser_ax.is_some());
        let sf = cs.chart.plot_area.surface_chart.unwrap();
        assert!(!sf.wireframe.as_ref().unwrap().val);
        assert_eq!(sf.ax_ids.len(), 3);
    }

    #[test]
    fn test_wireframe_contour() {
        let cs = build_chart_xml(&mc(ChartType::WireframeContour));
        assert!(cs.chart.plot_area.surface_chart.is_some());
        assert!(cs.chart.plot_area.ser_ax.is_some());
        let sf = cs.chart.plot_area.surface_chart.unwrap();
        assert!(sf.wireframe.as_ref().unwrap().val);
        assert_eq!(sf.ax_ids.len(), 3);
    }

    #[test]
    fn test_bubble_3d() {
        let cs = build_chart_xml(&ChartConfig {
            chart_type: ChartType::Bubble3D,
            title: None,
            series: vec![ChartSeries {
                name: "B3D".into(),
                categories: "Sheet1!$A$2:$A$6".into(),
                values: "Sheet1!$B$2:$B$6".into(),
                x_values: None,
                bubble_sizes: Some("Sheet1!$C$2:$C$6".into()),
            }],
            show_legend: false,
            view_3d: None,
        });
        let b = cs.chart.plot_area.bubble_chart.unwrap();
        assert_eq!(b.series.len(), 1);
        assert!(b.series[0].bubble_3d.as_ref().unwrap().val);
    }

    #[test]
    fn test_bubble_no_3d_flag() {
        let cs = build_chart_xml(&mc(ChartType::Bubble));
        let b = cs.chart.plot_area.bubble_chart.unwrap();
        assert!(b.series[0].bubble_3d.is_none());
    }
}
