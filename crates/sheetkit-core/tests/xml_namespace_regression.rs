//! Namespace checks for every XML part a saved workbook contains.
//!
//! Each part must resolve every element and prefixed attribute name to a
//! declared namespace, and its root must be the element and namespace that
//! the part's schema requires. Excel rejects a part whose root is in no
//! namespace.

use std::io::Read;

use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use sheetkit_core::cell::CellValue;
use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::conditional::{ConditionalFormatRule, ConditionalFormatType};
use sheetkit_core::control::FormControlConfig;
use sheetkit_core::doc_props::{AppProperties, CustomPropertyValue, DocProperties};
use sheetkit_core::hyperlink::HyperlinkType;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::protection::WorkbookProtectionConfig;
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::shape::{ShapeConfig, ShapeType};
use sheetkit_core::sheet::SheetProtectionConfig;
use sheetkit_core::slicer::SlicerConfig;
use sheetkit_core::sparkline::SparklineConfig;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::validation::DataValidationConfig;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const THREADED: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

/// The root element namespace and local name the schema requires for the
/// part at `path`, or `None` for a part type this check does not know.
/// The namespace of the legacy VML root is empty.
fn expected_root(path: &str) -> Option<(&'static str, &'static str)> {
    let file = path.rsplit('/').next().unwrap_or(path);
    let root = if path == "[Content_Types].xml" {
        (
            "http://schemas.openxmlformats.org/package/2006/content-types",
            "Types",
        )
    } else if path.ends_with(".rels") {
        (
            "http://schemas.openxmlformats.org/package/2006/relationships",
            "Relationships",
        )
    } else if path == "xl/workbook.xml" {
        (MAIN, "workbook")
    } else if path.starts_with("xl/worksheets/") {
        (MAIN, "worksheet")
    } else if path == "xl/styles.xml" {
        (MAIN, "styleSheet")
    } else if path == "xl/sharedStrings.xml" {
        (MAIN, "sst")
    } else if path.starts_with("xl/comments") {
        (MAIN, "comments")
    } else if path.starts_with("xl/tables/") {
        (MAIN, "table")
    } else if path.starts_with("xl/pivotTables/") {
        (MAIN, "pivotTableDefinition")
    } else if file.starts_with("pivotCacheDefinition") {
        (MAIN, "pivotCacheDefinition")
    } else if file.starts_with("pivotCacheRecords") {
        (MAIN, "pivotCacheRecords")
    } else if path.starts_with("xl/drawings/vmlDrawing") {
        ("", "xml")
    } else if path.starts_with("xl/drawings/") {
        (
            "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
            "wsDr",
        )
    } else if path.starts_with("xl/charts/") {
        (
            "http://schemas.openxmlformats.org/drawingml/2006/chart",
            "chartSpace",
        )
    } else if path.starts_with("xl/threadedComments/") {
        (THREADED, "ThreadedComments")
    } else if path.starts_with("xl/persons/") {
        (THREADED, "personList")
    } else if path.starts_with("xl/slicers/") {
        (X14, "slicers")
    } else if path.starts_with("xl/slicerCaches/") {
        (X14, "slicerCacheDefinition")
    } else if path.starts_with("xl/ctrlProps/") {
        (X14, "formControlPr")
    } else if path.starts_with("xl/theme/") {
        (
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "theme",
        )
    } else if path == "docProps/core.xml" {
        (
            "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
            "coreProperties",
        )
    } else if path == "docProps/app.xml" {
        (
            "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
            "Properties",
        )
    } else if path == "docProps/custom.xml" {
        (
            "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
            "Properties",
        )
    } else {
        return None;
    };
    Some(root)
}

/// Namespace problems found in one XML part.
#[derive(Debug, Default)]
pub(crate) struct PartReport {
    /// Root namespace (empty when unbound) and local name.
    pub(crate) root: Option<(String, String)>,
    /// Namespaces of all elements and prefixed attributes, sorted.
    pub(crate) namespaces: std::collections::BTreeSet<String>,
    /// Element or attribute names that do not resolve as the schema requires.
    pub(crate) defects: Vec<String>,
}

fn namespace_text(result: &ResolveResult<'_>) -> Result<String, String> {
    match result {
        ResolveResult::Bound(namespace) => Ok(namespace.as_ref().to_string()),
        ResolveResult::Unbound => Ok(String::new()),
        ResolveResult::Unknown(prefix) => Err(format!("undeclared prefix '{prefix}'")),
    }
}

/// Resolve every element and prefixed attribute name of `xml`.
pub(crate) fn check_part(path: &str, xml: &str) -> PartReport {
    let mut report = PartReport::default();
    let mut reader = quick_xml::NsReader::from_str(xml);
    let mut depth = 0usize;
    loop {
        let (namespace, event) = match reader.read_resolved_event() {
            Ok((namespace, event)) => (namespace_text(&namespace), event.into_owned()),
            Err(error) => {
                report.defects.push(format!("not well-formed: {error}"));
                break;
            }
        };
        let (element, is_start) = match &event {
            Event::Start(element) => (element, true),
            Event::Empty(element) => (element, false),
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let name = element.name().as_ref().to_string();
        match namespace {
            Ok(namespace) => {
                if depth == 0 {
                    let local = element.local_name().as_ref().to_string();
                    report.root = Some((namespace.clone(), local));
                } else if namespace.is_empty() && !path.ends_with(".vml") {
                    report
                        .defects
                        .push(format!("element <{name}> is in no namespace"));
                }
                if !namespace.is_empty() {
                    report.namespaces.insert(namespace);
                }
            }
            Err(error) => report.defects.push(format!("element <{name}>: {error}")),
        }
        for attribute in element.attributes() {
            let attribute = match attribute {
                Ok(attribute) => attribute,
                Err(error) => {
                    report.defects.push(format!("<{name}> attribute: {error}"));
                    continue;
                }
            };
            let key = attribute.key.as_ref();
            if key == "xmlns" || key.starts_with("xmlns:") || !key.contains(':') {
                continue;
            }
            let (resolved, _) = reader.resolver().resolve_attribute(attribute.key);
            match namespace_text(&resolved) {
                Ok(namespace) => {
                    report.namespaces.insert(namespace);
                }
                Err(error) => report
                    .defects
                    .push(format!("attribute {key} on <{name}>: {error}")),
            }
        }
        if is_start {
            depth += 1;
        }
    }
    match (&report.root, expected_root(path)) {
        (Some((namespace, local)), Some((want_namespace, want_local))) => {
            if namespace != want_namespace || local != want_local {
                report.defects.push(format!(
                    "root is {{{namespace}}}{local}, expected {{{want_namespace}}}{want_local}"
                ));
            }
        }
        (_, None) => report
            .defects
            .push("part type has no expected root".to_string()),
        (None, Some(_)) => report.defects.push("part has no root".to_string()),
    }
    report
}

/// Every XML part of a package with its namespace report, in archive order.
pub(crate) fn check_package(bytes: &[u8]) -> Vec<(String, PartReport)> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut reports = Vec::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().to_string();
        if !(name.ends_with(".xml") || name.ends_with(".rels") || name.ends_with(".vml")) {
            continue;
        }
        let mut xml = String::new();
        entry.read_to_string(&mut xml).unwrap();
        let report = check_part(&name, &xml);
        reports.push((name, report));
    }
    reports
}

fn series(name: &str, categories: &str, values: &str) -> ChartSeries {
    ChartSeries {
        name: name.into(),
        categories: categories.into(),
        values: values.into(),
        x_values: None,
        bubble_sizes: None,
    }
}

fn chart(chart_type: ChartType, series: Vec<ChartSeries>) -> ChartConfig {
    ChartConfig {
        chart_type,
        title: Some("Chart".into()),
        series,
        show_legend: true,
        view_3d: None,
    }
}

fn column(name: &str) -> TableColumn {
    TableColumn {
        name: name.into(),
        totals_row_function: None,
        totals_row_label: None,
    }
}

/// A workbook that makes SheetKit write every XML part type it serializes.
pub(crate) fn feature_workbook() -> Workbook {
    let mut wb = Workbook::new();
    let rows = [
        ("Name", "Region", "Sales"),
        ("Ann", "North", "10"),
        ("Bob", "South", "20"),
        ("Cy", "North", "30"),
        ("Di", "East", "40"),
    ];
    for (index, (name, region, sales)) in rows.iter().enumerate() {
        let row = index + 1;
        wb.set_cell_value("Sheet1", &format!("A{row}"), *name)
            .unwrap();
        wb.set_cell_value("Sheet1", &format!("B{row}"), *region)
            .unwrap();
        match sales.parse::<f64>() {
            Ok(number) => wb.set_cell_value("Sheet1", &format!("C{row}"), number),
            Err(_) => wb.set_cell_value("Sheet1", &format!("C{row}"), *sales),
        }
        .unwrap();
    }
    wb.set_cell_formula("Sheet1", "C6", "SUM(C2:C5)").unwrap();
    wb.set_cell_rich_text(
        "Sheet1",
        "E1",
        vec![RichTextRun {
            text: "Rich".into(),
            font: Some("Arial".into()),
            size: Some(12.0),
            bold: true,
            italic: false,
            color: Some("#FF0000".into()),
        }],
    )
    .unwrap();
    wb.set_cell_value("Sheet1", "E2", CellValue::Bool(true))
        .unwrap();
    let style = wb
        .add_style(&sheetkit_core::style::Style {
            font: Some(sheetkit_core::style::FontStyle {
                bold: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
    wb.set_cell_style("Sheet1", "A1", style).unwrap();
    wb.merge_cells("Sheet1", "E4", "F4").unwrap();
    wb.add_data_validation(
        "Sheet1",
        &DataValidationConfig::whole_number("C2:C5", 0, 100),
    )
    .unwrap();
    wb.set_conditional_format(
        "Sheet1",
        "C2:C5",
        &[ConditionalFormatRule {
            rule_type: ConditionalFormatType::DuplicateValues,
            format: None,
            priority: Some(1),
            stop_if_true: false,
        }],
    )
    .unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        "G1",
        HyperlinkType::External("https://example.com/".into()),
        Some("Link"),
        None,
    )
    .unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        "G2",
        HyperlinkType::Internal("Charts!A1".into()),
        None,
        None,
    )
    .unwrap();
    wb.set_panes("Sheet1", "A2").unwrap();
    wb.add_comment(
        "Sheet1",
        &CommentConfig {
            cell: "E5".into(),
            author: "Author".into(),
            text: "Legacy note".into(),
        },
    )
    .unwrap();
    wb.add_threaded_comment(
        "Sheet1",
        "E6",
        &ThreadedCommentInput {
            author: "Author".into(),
            text: "Thread".into(),
            parent_id: None,
        },
    )
    .unwrap();
    wb.add_form_control("Sheet1", FormControlConfig::button("H4", "Run"))
        .unwrap();
    wb.add_form_control("Sheet1", FormControlConfig::checkbox("H6", "Check"))
        .unwrap();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "Table1".into(),
            display_name: "Table1".into(),
            range: "A1:C5".into(),
            columns: vec![column("Name"), column("Region"), column("Sales")],
            show_header_row: true,
            style_name: Some("TableStyleMedium2".into()),
            auto_filter: true,
            show_first_column: false,
            show_last_column: false,
            show_row_stripes: true,
            show_column_stripes: false,
        },
    )
    .unwrap();
    wb.add_slicer(
        "Sheet1",
        &SlicerConfig {
            name: "RegionSlicer".into(),
            cell: "J1".into(),
            table_name: "Table1".into(),
            column_name: "Region".into(),
            caption: None,
            style: None,
            width: None,
            height: None,
            show_caption: None,
            column_count: None,
        },
    )
    .unwrap();
    wb.add_sparkline("Sheet1", &SparklineConfig::new("Sheet1!C2:C5", "D6"))
        .unwrap();
    wb.set_defined_name("SalesTotal", "Sheet1!$C$6", None, Some("Total"))
        .unwrap();

    wb.new_sheet("Pivot").unwrap();
    wb.add_pivot_table(&PivotTableConfig {
        name: "PivotTable1".into(),
        source_sheet: "Sheet1".into(),
        source_range: "A1:C5".into(),
        target_sheet: "Pivot".into(),
        target_cell: "A3".into(),
        rows: vec![PivotField {
            name: "Region".into(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".into(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    })
    .unwrap();

    wb.new_sheet("Charts").unwrap();
    for (index, (from, to, config)) in [
        (
            "A1",
            "F10",
            chart(
                ChartType::Col,
                vec![series(
                    "Sheet1!$C$1",
                    "Sheet1!$A$2:$A$5",
                    "Sheet1!$C$2:$C$5",
                )],
            ),
        ),
        (
            "H1",
            "M10",
            chart(
                ChartType::Line,
                vec![series(
                    "Sheet1!$C$1",
                    "Sheet1!$A$2:$A$5",
                    "Sheet1!$C$2:$C$5",
                )],
            ),
        ),
        (
            "A12",
            "F21",
            chart(
                ChartType::Pie,
                vec![series(
                    "Sheet1!$C$1",
                    "Sheet1!$A$2:$A$5",
                    "Sheet1!$C$2:$C$5",
                )],
            ),
        ),
        (
            "H12",
            "M21",
            chart(
                ChartType::Scatter,
                vec![series(
                    "Sheet1!$C$1",
                    "Sheet1!$C$2:$C$5",
                    "Sheet1!$C$2:$C$5",
                )],
            ),
        ),
        (
            "A23",
            "F32",
            chart(
                ChartType::ColLine,
                vec![
                    series("Sheet1!$C$1", "Sheet1!$A$2:$A$5", "Sheet1!$C$2:$C$5"),
                    series("Sheet1!$B$1", "Sheet1!$A$2:$A$5", "Sheet1!$C$2:$C$5"),
                ],
            ),
        ),
    ]
    .into_iter()
    .enumerate()
    {
        wb.add_chart("Charts", from, to, &config)
            .unwrap_or_else(|error| panic!("chart {index}: {error}"));
    }
    wb.add_image(
        "Charts",
        &ImageConfig {
            data: vec![0x89, 0x50, 0x4e, 0x47],
            format: ImageFormat::Png,
            from_cell: "H23".into(),
            width_px: 8,
            height_px: 8,
        },
    )
    .unwrap();
    wb.add_shape(
        "Charts",
        &ShapeConfig {
            shape_type: ShapeType::Rect,
            from_cell: "H25".into(),
            to_cell: "J27".into(),
            text: Some("Shape".into()),
            fill_color: None,
            line_color: None,
            line_width: None,
        },
    )
    .unwrap();

    wb.new_sheet("Protected").unwrap();
    wb.set_auto_filter("Protected", "A1:B3").unwrap();
    wb.protect_sheet("Protected", &SheetProtectionConfig::default())
        .unwrap();
    wb.protect_workbook(WorkbookProtectionConfig {
        password: Some("secret".into()),
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
    });
    wb.set_doc_props(DocProperties {
        title: Some("Title".into()),
        creator: Some("Creator".into()),
        created: Some("2024-01-01T00:00:00Z".into()),
        ..Default::default()
    });
    wb.set_app_props(AppProperties {
        application: Some("SheetKit".into()),
        ..Default::default()
    });
    wb.set_custom_property("Project", CustomPropertyValue::String("Ledger".into()));
    let mut writer = wb.new_stream_writer("Streamed").unwrap();
    writer
        .write_row(
            1,
            &[CellValue::String("Streamed".into()), CellValue::Number(1.0)],
        )
        .unwrap();
    wb.apply_stream_writer(writer).unwrap();
    wb
}

fn defects(reports: &[(String, PartReport)]) -> Vec<String> {
    reports
        .iter()
        .flat_map(|(path, report)| {
            report
                .defects
                .iter()
                .map(move |defect| format!("{path}: {defect}"))
        })
        .collect()
}

#[test]
fn saved_parts_resolve_to_their_schema_namespaces() {
    let saved = feature_workbook().save_to_buffer().unwrap();
    let reports = check_package(&saved);
    for (path, report) in &reports {
        println!("{path}\t{:?}\t{:?}", report.root, report.namespaces);
    }
    let expected_parts = [
        "xl/workbook.xml",
        "xl/styles.xml",
        "xl/sharedStrings.xml",
        "xl/comments1.xml",
        "xl/tables/table1.xml",
        "xl/charts/chart5.xml",
        "xl/drawings/drawing1.xml",
        "xl/threadedComments/threadedComment1.xml",
        "xl/persons/person.xml",
        "docProps/custom.xml",
    ];
    for expected in expected_parts {
        assert!(
            reports.iter().any(|(path, _)| path == expected),
            "{expected} missing from {:?}",
            reports.iter().map(|(path, _)| path).collect::<Vec<_>>()
        );
    }
    for prefix in [
        "xl/pivotTables/",
        "xl/pivotCache/",
        "xl/slicers/",
        "xl/slicerCaches/",
        "xl/ctrlProps/",
        "xl/drawings/vmlDrawing",
        "xl/theme/",
    ] {
        assert!(
            reports.iter().any(|(path, _)| path.starts_with(prefix)),
            "no part under {prefix}"
        );
    }
    let found = defects(&reports);
    assert!(found.is_empty(), "{found:#?}");
}

#[test]
fn reopened_and_resaved_parts_keep_their_namespaces() {
    let saved = feature_workbook().save_to_buffer().unwrap();
    for options in [
        OpenOptions::new(),
        OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad),
    ] {
        let mut wb = Workbook::open_from_buffer_with_options(&saved, &options).unwrap();
        wb.insert_rows("Sheet1", 1, 1).unwrap();
        wb.insert_cols("Sheet1", "A", 1).unwrap();
        let resaved = wb.save_to_buffer().unwrap();
        let found = defects(&check_package(&resaved));
        assert!(found.is_empty(), "{found:#?}");
    }
}

#[test]
fn check_rejects_roots_and_prefixes_that_do_not_resolve() {
    let chart = concat!(
        r#"<chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">"#,
        r#"<c:chart/></chartSpace>"#
    );
    assert_eq!(
        check_part("xl/charts/chart1.xml", chart).defects,
        ["root is {}chartSpace, expected {http://schemas.openxmlformats.org/drawingml/2006/chart}chartSpace"]
    );
    let undeclared = concat!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">"#,
        r#"<x:chart r:id="rId1"/></c:chartSpace>"#
    );
    assert_eq!(
        check_part("xl/charts/chart1.xml", undeclared).defects,
        [
            "element <x:chart>: undeclared prefix 'x'",
            "attribute r:id on <x:chart>: undeclared prefix 'r'"
        ]
    );
}
