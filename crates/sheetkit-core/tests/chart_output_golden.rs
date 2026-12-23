//! Exact chart part output for every `ChartType`.
//!
//! The expected text was captured from the release before the plot area builder became
//! table-driven, so any difference is a change in written files. The deliberate changes since
//! then are `c:overlap` in the six charts with stacked 2D bars and, after the files that Excel
//! writes, the axes, views, lines, and markers of the scatter, bubble, line, radar, stock,
//! surface, and contour charts.

mod support;

use sheetkit_core::chart::{build_chart_xml, ChartConfig, ChartSeries, ChartType};
use sheetkit_core::workbook::Workbook;

/// Chart part text before the 3D view and the plot area.
const BEFORE: &str = concat!(
    r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
    r#"<c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Totals</a:t></a:r></a:p>"#,
    r#"</c:rich></c:tx><c:overlay val="false"/></c:title>"#,
);

/// Chart part text after the plot area.
const AFTER: &str = concat!(
    r#"<c:legend><c:legendPos val="b"/><c:overlay val="false"/></c:legend>"#,
    r#"<c:plotVisOnly val="true"/></c:chart>"#,
    r#"</c:chartSpace>"#,
);

/// Text that several charts share, by the placeholder the expectations use for it.
const FRAGMENTS: &[(&str, &str)] = &[
    // First, because they contain other fragments. Each is a series with extra settings.
    (
        "{north}",
        r#"{north_head}{north_cat}{north_val}</c:val></c:ser>"#,
    ),
    (
        "{north_line}",
        r#"{north_head}{north_cat}{north_val}</c:val>{straight}</c:ser>"#,
    ),
    (
        "{north_radar}",
        r#"{north_head}{no_marker}{north_cat}{north_val}</c:val></c:ser>"#,
    ),
    (
        "{north_price}",
        r#"{north_head}{no_line}{no_marker}{north_cat}{north_price_val}{straight}</c:ser>"#,
    ),
    (
        "{north_close}",
        r#"{north_head}{no_line}{dot}{north_cat}{north_price_val}{straight}</c:ser>"#,
    ),
    (
        "{north_points}",
        r#"{north_head}{no_line}{north_xy_data}{straight}</c:ser>"#,
    ),
    (
        "{north_lines}",
        r#"{north_head}{no_marker}{north_xy_data}{straight}</c:ser>"#,
    ),
    (
        "{north_smooth}",
        r#"{north_head}{north_xy_data}<c:smooth val="true"/></c:ser>"#,
    ),
    (
        "{south}",
        r#"{south_head}{south_cat}{south_val}</c:val></c:ser>"#,
    ),
    (
        "{south_line}",
        r#"{south_head}{south_cat}{south_val}</c:val>{straight}</c:ser>"#,
    ),
    (
        "{south_radar}",
        r#"{south_head}{no_marker}{south_cat}{south_val}</c:val></c:ser>"#,
    ),
    (
        "{south_price}",
        r#"{south_head}{no_line}{no_marker}{south_cat}{south_price_val}{straight}</c:ser>"#,
    ),
    (
        "{south_close}",
        r#"{south_head}{no_line}{dot}{south_cat}{south_price_val}{straight}</c:ser>"#,
    ),
    (
        "{south_points}",
        r#"{south_head}{no_line}{south_xy_data}{straight}</c:ser>"#,
    ),
    (
        "{south_lines}",
        r#"{south_head}{no_marker}{south_xy_data}{straight}</c:ser>"#,
    ),
    (
        "{south_smooth}",
        r#"{south_head}{south_xy_data}<c:smooth val="true"/></c:ser>"#,
    ),
    (
        "{north_head}",
        r#"<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>North</c:v></c:tx>"#,
    ),
    (
        "{north_cat}",
        r#"<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f></c:strRef></c:cat>"#,
    ),
    (
        "{north_val}",
        r#"<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f></c:numRef>"#,
    ),
    (
        "{north_price_val}",
        r#"<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache/></c:numRef></c:val>"#,
    ),
    (
        "{north_xy_data}",
        concat!(
            r#"<c:xVal><c:numRef><c:f>Sheet1!$D$2:$D$4</c:f></c:numRef></c:xVal><c:yVal><c:nu"#,
            r#"mRef><c:f>Sheet1!$B$2:$B$4</c:f></c:numRef></c:yVal>"#
        ),
    ),
    (
        "{south_head}",
        concat!(
            r#"<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>Sheet1!$C$1</c:f"#,
            r#"></c:strRef></c:tx>"#
        ),
    ),
    (
        "{south_cat}",
        r#"<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f></c:strRef></c:cat>"#,
    ),
    (
        "{south_val}",
        r#"<c:val><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f></c:numRef>"#,
    ),
    (
        "{south_price_val}",
        r#"<c:val><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f><c:numCache/></c:numRef></c:val>"#,
    ),
    (
        "{south_xy_data}",
        concat!(
            r#"<c:xVal><c:numRef><c:f>Sheet1!$D$2:$D$4</c:f></c:numRef></c:xVal><c:yVal><c:nu"#,
            r#"mRef><c:f>Sheet1!$C$2:$C$4</c:f></c:numRef></c:yVal>"#
        ),
    ),
    ("{straight}", r#"<c:smooth val="false"/>"#),
    ("{no_line}", r#"<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>"#),
    (
        "{no_marker}",
        r#"<c:marker><c:symbol val="none"/></c:marker>"#,
    ),
    (
        "{dot}",
        r#"<c:marker><c:symbol val="dot"/><c:size val="3"/></c:marker>"#,
    ),
    (
        "{top_view}",
        concat!(
            r#"<c:view3D><c:rotX val="90"/><c:rotY val="0"/><c:rAngAx val="false"/><c:perspec"#,
            r#"tive val="0"/></c:view3D>"#
        ),
    ),
    ("{one_color}", r#"<c:varyColors val="false"/>"#),
    (
        "{north_bubble}",
        concat!(
            r#"<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>North</c:v></c:tx><c:xVal>"#,
            r#"<c:numRef><c:f>Sheet1!$D$2:$D$4</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>"#,
            r#"Sheet1!$B$2:$B$4</c:f></c:numRef></c:yVal><c:bubbleSize><c:numRef><c:f>"#,
            r#"Sheet1!$E$2:$E$4</c:f></c:numRef></c:bubbleSize></c:ser>"#,
        ),
    ),
    (
        "{south_bubble}",
        concat!(
            r#"<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>Sheet1!$C$1</c:f>"#,
            r#"</c:strRef></c:tx><c:xVal><c:numRef><c:f>Sheet1!$D$2:$D$4</c:f></c:numRef></c:xVal>"#,
            r#"<c:yVal><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f></c:numRef></c:yVal><c:bubbleSize>"#,
            r#"<c:numRef><c:f>Sheet1!$E$2:$E$4</c:f></c:numRef></c:bubbleSize></c:ser>"#,
        ),
    ),
    (
        "{view3D}",
        concat!(
            r#"<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="true"/>"#,
            r#"<c:perspective val="30"/></c:view3D>"#,
        ),
    ),
    (
        "{cat_ax}",
        concat!(
            r#"<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling>"#,
            r#"<c:delete val="false"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>"#,
        ),
    ),
    (
        "{val_ax}",
        concat!(
            r#"<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling>"#,
            r#"<c:delete val="false"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>"#,
        ),
    ),
    (
        "{x_ax}",
        concat!(
            r#"<c:valAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling>"#,
            r#"<c:delete val="false"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx>"#
        ),
    ),
    (
        "{volume_ax}",
        concat!(
            r#"<c:valAx><c:axId val="3"/><c:scaling><c:orientation val="minMax"/></c:scaling>"#,
            r#"<c:delete val="false"/><c:axPos val="r"/><c:crossAx val="1"/></c:valAx>"#,
        ),
    ),
    (
        "{ser_ax}",
        concat!(
            r#"<c:serAx><c:axId val="3"/><c:scaling><c:orientation val="minMax"/></c:scaling>"#,
            r#"<c:delete val="false"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>"#,
        ),
    ),
];

/// Defines `ALL_TYPES` and `expected_body`. The generated match is exhaustive, so a new
/// `ChartType` does not compile until its output is listed here.
macro_rules! expected_bodies {
    ($($chart_type:ident => $body:literal,)*) => {
        const ALL_TYPES: &[ChartType] = &[$(ChartType::$chart_type),*];

        fn expected_body(chart_type: &ChartType) -> &'static str {
            match chart_type {
                $(ChartType::$chart_type => $body,)*
            }
        }
    };
}

expected_bodies! {
    Col => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:barChart>{cat_ax}{val_ax}</c:plotArea>"#,
    ColStacked => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>{one_color}{north}{south}<c:overlap val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart>{cat_ax}{val_ax}</c:plotArea>"#,
    ColPercentStacked => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:overlap val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Bar => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:barChart>{cat_ax}{val_ax}</c:plotArea>"#,
    BarStacked => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/>{one_color}{north}{south}<c:overlap val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart>{cat_ax}{val_ax}</c:plotArea>"#,
    BarPercentStacked => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="bar"/><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:overlap val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Line => r#"<c:plotArea><c:layout/><c:lineChart><c:grouping val="standard"/>{one_color}{north_line}{south_line}<c:axId val="1"/><c:axId val="2"/></c:lineChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Pie => r#"<c:plotArea><c:layout/><c:pieChart>{north}{south}</c:pieChart></c:plotArea>"#,
    Area => r#"<c:plotArea><c:layout/><c:areaChart><c:grouping val="standard"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:areaChart>{cat_ax}{val_ax}</c:plotArea>"#,
    AreaStacked => r#"<c:plotArea><c:layout/><c:areaChart><c:grouping val="stacked"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:areaChart>{cat_ax}{val_ax}</c:plotArea>"#,
    AreaPercentStacked => r#"<c:plotArea><c:layout/><c:areaChart><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:areaChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Area3D => r#"{view3D}<c:plotArea><c:layout/><c:area3DChart><c:grouping val="standard"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:area3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Area3DStacked => r#"{view3D}<c:plotArea><c:layout/><c:area3DChart><c:grouping val="stacked"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:area3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Area3DPercentStacked => r#"{view3D}<c:plotArea><c:layout/><c:area3DChart><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:area3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3D => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="stacked"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DPercentStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Bar3D => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="bar"/><c:grouping val="clustered"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Bar3DStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="bar"/><c:grouping val="stacked"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Bar3DPercentStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="bar"/><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    LineStacked => r#"<c:plotArea><c:layout/><c:lineChart><c:grouping val="stacked"/>{one_color}{north_line}{south_line}<c:axId val="1"/><c:axId val="2"/></c:lineChart>{cat_ax}{val_ax}</c:plotArea>"#,
    LinePercentStacked => r#"<c:plotArea><c:layout/><c:lineChart><c:grouping val="percentStacked"/>{one_color}{north_line}{south_line}<c:axId val="1"/><c:axId val="2"/></c:lineChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Line3D => r#"{view3D}<c:plotArea><c:layout/><c:line3DChart><c:grouping val="standard"/>{one_color}{north_line}{south_line}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:line3DChart>{cat_ax}{val_ax}{ser_ax}</c:plotArea>"#,
    Pie3D => r#"{view3D}<c:plotArea><c:layout/><c:pie3DChart>{north}{south}</c:pie3DChart></c:plotArea>"#,
    Doughnut => r#"<c:plotArea><c:layout/><c:doughnutChart>{north}{south}<c:holeSize val="50"/></c:doughnutChart></c:plotArea>"#,
    Scatter => r#"<c:plotArea><c:layout/><c:scatterChart><c:scatterStyle val="lineMarker"/>{one_color}{north_points}{south_points}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>{x_ax}{val_ax}</c:plotArea>"#,
    ScatterLine => r#"<c:plotArea><c:layout/><c:scatterChart><c:scatterStyle val="line"/>{one_color}{north_lines}{south_lines}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>{x_ax}{val_ax}</c:plotArea>"#,
    ScatterSmooth => r#"<c:plotArea><c:layout/><c:scatterChart><c:scatterStyle val="smoothMarker"/>{one_color}{north_smooth}{south_smooth}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>{x_ax}{val_ax}</c:plotArea>"#,
    Radar => r#"<c:plotArea><c:layout/><c:radarChart><c:radarStyle val="standard"/>{one_color}{north_radar}{south_radar}<c:axId val="1"/><c:axId val="2"/></c:radarChart>{cat_ax}{val_ax}</c:plotArea>"#,
    RadarFilled => r#"<c:plotArea><c:layout/><c:radarChart><c:radarStyle val="filled"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:radarChart>{cat_ax}{val_ax}</c:plotArea>"#,
    RadarMarker => r#"<c:plotArea><c:layout/><c:radarChart><c:radarStyle val="marker"/>{one_color}{north}{south}<c:axId val="1"/><c:axId val="2"/></c:radarChart>{cat_ax}{val_ax}</c:plotArea>"#,
    StockHLC => r#"<c:plotArea><c:layout/><c:stockChart>{north_price}{south_close}<c:hiLowLines/><c:axId val="1"/><c:axId val="2"/></c:stockChart>{cat_ax}{val_ax}</c:plotArea>"#,
    StockOHLC => r#"<c:plotArea><c:layout/><c:stockChart>{north_price}{south_price}<c:hiLowLines/><c:upDownBars/><c:axId val="1"/><c:axId val="2"/></c:stockChart>{cat_ax}{val_ax}</c:plotArea>"#,
    StockVHLC => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{one_color}{north}<c:axId val="1"/><c:axId val="3"/></c:barChart><c:stockChart>{south_close}<c:hiLowLines/><c:axId val="1"/><c:axId val="2"/></c:stockChart>{cat_ax}{val_ax}{volume_ax}</c:plotArea>"#,
    StockVOHLC => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{one_color}{north}<c:axId val="1"/><c:axId val="3"/></c:barChart><c:stockChart>{south_price}<c:hiLowLines/><c:upDownBars/><c:axId val="1"/><c:axId val="2"/></c:stockChart>{cat_ax}{val_ax}{volume_ax}</c:plotArea>"#,
    Bubble => r#"<c:plotArea><c:layout/><c:bubbleChart>{one_color}{north_bubble}{south_bubble}<c:axId val="1"/><c:axId val="2"/></c:bubbleChart>{x_ax}{val_ax}</c:plotArea>"#,
    Surface => r#"{view3D}<c:plotArea><c:layout/><c:surface3DChart><c:wireframe val="false"/>{north}{south}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surface3DChart>{cat_ax}{val_ax}{ser_ax}</c:plotArea>"#,
    Surface3D => r#"{view3D}<c:plotArea><c:layout/><c:surface3DChart><c:wireframe val="false"/>{north}{south}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surface3DChart>{cat_ax}{val_ax}{ser_ax}</c:plotArea>"#,
    SurfaceWireframe => r#"{view3D}<c:plotArea><c:layout/><c:surface3DChart><c:wireframe val="true"/>{north}{south}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surface3DChart>{cat_ax}{val_ax}{ser_ax}</c:plotArea>"#,
    SurfaceWireframe3D => r#"{view3D}<c:plotArea><c:layout/><c:surface3DChart><c:wireframe val="true"/>{north}{south}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surface3DChart>{cat_ax}{val_ax}{ser_ax}</c:plotArea>"#,
    ColLine => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{one_color}{north}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:lineChart><c:grouping val="standard"/>{one_color}{south_line}<c:axId val="1"/><c:axId val="2"/></c:lineChart>{cat_ax}{val_ax}</c:plotArea>"#,
    ColLineStacked => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>{one_color}{north}<c:overlap val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart><c:lineChart><c:grouping val="standard"/>{one_color}{south_line}<c:axId val="1"/><c:axId val="2"/></c:lineChart>{cat_ax}{val_ax}</c:plotArea>"#,
    ColLinePercentStacked => r#"<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="percentStacked"/>{one_color}{north}<c:overlap val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart><c:lineChart><c:grouping val="standard"/>{one_color}{south_line}<c:axId val="1"/><c:axId val="2"/></c:lineChart>{cat_ax}{val_ax}</c:plotArea>"#,
    PieOfPie => r#"<c:plotArea><c:layout/><c:ofPieChart><c:ofPieType val="pie"/>{north}{south}<c:serLines/></c:ofPieChart></c:plotArea>"#,
    BarOfPie => r#"<c:plotArea><c:layout/><c:ofPieChart><c:ofPieType val="bar"/>{north}{south}<c:serLines/></c:ofPieChart></c:plotArea>"#,
    Col3DCone => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>{one_color}{north}{south}<c:shape val="cone"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DConeStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="stacked"/>{one_color}{north}{south}<c:shape val="cone"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DConePercentStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:shape val="cone"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DPyramid => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>{one_color}{north}{south}<c:shape val="pyramid"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DPyramidStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="stacked"/>{one_color}{north}{south}<c:shape val="pyramid"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DPyramidPercentStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:shape val="pyramid"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DCylinder => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>{one_color}{north}{south}<c:shape val="cylinder"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DCylinderStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="stacked"/>{one_color}{north}{south}<c:shape val="cylinder"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Col3DCylinderPercentStacked => r#"{view3D}<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="percentStacked"/>{one_color}{north}{south}<c:shape val="cylinder"/><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>{cat_ax}{val_ax}</c:plotArea>"#,
    Contour => r#"{top_view}<c:plotArea><c:layout/><c:surfaceChart><c:wireframe val="false"/>{north}{south}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surfaceChart>{cat_ax}{val_ax}{ser_ax}</c:plotArea>"#,
    WireframeContour => r#"{top_view}<c:plotArea><c:layout/><c:surfaceChart><c:wireframe val="true"/>{north}{south}<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surfaceChart>{cat_ax}{val_ax}{ser_ax}</c:plotArea>"#,
    Bubble3D => r#"<c:plotArea><c:layout/><c:bubbleChart>{one_color}<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>North</c:v></c:tx><c:xVal><c:numRef><c:f>Sheet1!$D$2:$D$4</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f></c:numRef></c:yVal><c:bubbleSize><c:numRef><c:f>Sheet1!$E$2:$E$4</c:f></c:numRef></c:bubbleSize><c:bubble3D val="true"/></c:ser><c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>Sheet1!$C$1</c:f></c:strRef></c:tx><c:xVal><c:numRef><c:f>Sheet1!$D$2:$D$4</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>Sheet1!$C$2:$C$4</c:f></c:numRef></c:yVal><c:bubbleSize><c:numRef><c:f>Sheet1!$E$2:$E$4</c:f></c:numRef></c:bubbleSize><c:bubble3D val="true"/></c:ser><c:axId val="1"/><c:axId val="2"/></c:bubbleChart>{x_ax}{val_ax}</c:plotArea>"#,
}

fn series(name: &str, column: char) -> ChartSeries {
    ChartSeries {
        name: name.to_string(),
        categories: "Sheet1!$A$2:$A$4".to_string(),
        values: format!("Sheet1!${column}$2:${column}$4"),
        x_values: Some("Sheet1!$D$2:$D$4".to_string()),
        bubble_sizes: Some("Sheet1!$E$2:$E$4".to_string()),
    }
}

fn config(chart_type: &ChartType) -> ChartConfig {
    ChartConfig {
        chart_type: chart_type.clone(),
        title: Some("Totals".to_string()),
        series: vec![series("North", 'B'), series("Sheet1!$C$1", 'C')],
        show_legend: true,
        view_3d: None,
    }
}

fn expected_xml(chart_type: &ChartType) -> String {
    let body = FRAGMENTS.iter().fold(
        expected_body(chart_type).to_string(),
        |body, (name, xml)| body.replace(name, xml),
    );
    format!("{BEFORE}{body}{AFTER}")
}

#[test]
fn every_chart_type_writes_the_expected_xml() {
    let differences: Vec<String> = ALL_TYPES
        .iter()
        .filter_map(|chart_type| {
            let actual = quick_xml::se::to_string(&build_chart_xml(&config(chart_type))).unwrap();
            let expected = expected_xml(chart_type);
            (actual != expected)
                .then(|| format!("{chart_type:?}\n  expected: {expected}\n  actual:   {actual}"))
        })
        .collect();
    assert!(differences.is_empty(), "{}", differences.join("\n"));
}

#[test]
fn saved_stacked_columns_share_one_column() {
    let mut workbook = Workbook::new();
    let chart_type = ChartType::ColStacked;
    workbook
        .add_chart("Sheet1", "A1", "H10", &config(&chart_type))
        .unwrap();
    let package = workbook.save_to_buffer().unwrap();
    let chart = support::package::part_text(&package, "xl/charts/chart1.xml");
    assert!(chart.ends_with(&expected_xml(&chart_type)), "{chart}");
    assert!(chart.contains(r#"<c:overlap val="100"/>"#), "{chart}");
}
