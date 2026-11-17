//! Regression tests for super-linear bookkeeping in structural sheet
//! operations and bulk cell writes.
//!
//! The scaling tests run one operation on a small and a 16x larger hostile
//! input and require the cost to grow far below the quadratic 256x. Linear
//! work grows by about 16x; the bound leaves room for noise.

use std::io::{Read, Write};
use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::style::{FontStyle, Style};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};

const SCALE: u32 = 16;
const MAX_GROWTH: u32 = 64;
const HYPERLINK_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

/// Return a copy of the package in `base` with `parts` replaced or added.
fn with_parts(base: &[u8], parts: &[(&str, String)]) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(base)).unwrap();
    let mut out = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().to_string();
        if parts.iter().any(|(part, _)| *part == name) {
            continue;
        }
        let mut data = Vec::new();
        entry.read_to_end(&mut data).unwrap();
        out.start_file(name, options).unwrap();
        out.write_all(&data).unwrap();
    }
    for (name, data) in parts {
        out.start_file(*name, options).unwrap();
        out.write_all(data.as_bytes()).unwrap();
    }
    out.finish().unwrap().into_inner()
}

fn read_part(bytes: &[u8], name: &str) -> String {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut text = String::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

fn base_package(sheets: &[&str]) -> Vec<u8> {
    let mut wb = Workbook::new();
    for sheet in sheets.iter().skip(1) {
        wb.new_sheet(sheet).unwrap();
    }
    wb.save_to_buffer().unwrap()
}

fn worksheet(body: &str) -> String {
    format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            "{}</worksheet>"
        ),
        body
    )
}

fn relationships(body: &str) -> String {
    format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
            "{}</Relationships>"
        ),
        body
    )
}

fn external_hyperlink_rel(id: u32) -> String {
    format!(
        r#"<Relationship Id="rId{id}" Type="{HYPERLINK_TYPE}" Target="https://example.com/{id}" TargetMode="External"/>"#
    )
}

fn column_name(mut col: u32) -> String {
    let mut name = Vec::new();
    while col > 0 {
        let rem = (col - 1) % 26;
        name.push(b'A' + rem as u8);
        col = (col - 1) / 26;
    }
    name.reverse();
    String::from_utf8(name).unwrap()
}

/// Best of three timings of `operation` on a fresh workbook from `setup`.
fn best_time(setup: &dyn Fn() -> Workbook, operation: &dyn Fn(&mut Workbook)) -> Duration {
    (0..3)
        .map(|_| {
            let mut wb = setup();
            let start = Instant::now();
            operation(&mut wb);
            start.elapsed()
        })
        .min()
        .unwrap()
}

/// Assert that growing the input by SCALE grows the cost well below SCALE^2.
fn assert_near_linear(
    label: &str,
    setup: impl Fn(u32) -> Workbook,
    operation: impl Fn(&mut Workbook),
    small: u32,
) {
    let small_time = best_time(&|| setup(small), &operation);
    let large_time = best_time(&|| setup(small * SCALE), &operation);
    let floor = Duration::from_millis(2);
    assert!(
        large_time <= small_time.max(floor) * MAX_GROWTH,
        "{label}: {small} -> {small_time:?}, {} -> {large_time:?}",
        small * SCALE
    );
}

/// `count` hyperlinks in A1 and `count` in A2, each with its own
/// relationship.
fn hyperlink_rows_workbook(count: u32) -> Workbook {
    let mut links = String::new();
    let mut rels = String::new();
    for index in 1..=count * 2 {
        let row = if index <= count { 1 } else { 2 };
        links.push_str(&format!(r#"<hyperlink ref="A{row}" r:id="rId{index}"/>"#));
        rels.push_str(&external_hyperlink_rel(index));
    }
    let sheet = worksheet(&format!(
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData><hyperlinks>{links}</hyperlinks>"#
    ));
    let bytes = with_parts(
        &base_package(&["Sheet1"]),
        &[
            ("xl/worksheets/sheet1.xml", sheet),
            ("xl/worksheets/_rels/sheet1.xml.rels", relationships(&rels)),
        ],
    );
    Workbook::open_from_buffer(&bytes).unwrap()
}

#[test]
fn remove_row_hyperlink_bookkeeping_scales_linearly() {
    assert_near_linear(
        "remove_row",
        hyperlink_rows_workbook,
        |wb| wb.remove_row("Sheet1", 1).unwrap(),
        1000,
    );
}

#[test]
fn remove_row_drops_only_relationships_of_removed_hyperlinks() {
    let mut wb = hyperlink_rows_workbook(3);
    wb.remove_row("Sheet1", 1).unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let rels = read_part(&saved, "xl/worksheets/_rels/sheet1.xml.rels");
    for removed in 1..=3 {
        assert!(!rels.contains(&format!(r#"Id="rId{removed}""#)), "{rels}");
    }
    for kept in 4..=6 {
        assert!(rels.contains(&format!(r#"Id="rId{kept}""#)), "{rels}");
    }
    let sheet = read_part(&saved, "xl/worksheets/sheet1.xml");
    assert_eq!(sheet.matches("<hyperlink ").count(), 3, "{sheet}");
    assert!(!sheet.contains(r#"ref="A2""#), "{sheet}");
}

/// Row 1 holds `count` shared-formula children whose master is missing;
/// rows 2..=count+1 hold one plain value each.
fn shared_children_workbook(count: u32) -> Workbook {
    let mut cells = String::new();
    for col in 1..=count {
        cells.push_str(&format!(
            r#"<c r="{}1"><f t="shared" si="{col}"/></c>"#,
            column_name(col)
        ));
    }
    let mut rows = format!(r#"<row r="1">{cells}</row>"#);
    for row in 2..=count + 1 {
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}"><v>1</v></c></row>"#
        ));
    }
    let sheet = worksheet(&format!("<sheetData>{rows}</sheetData>"));
    let bytes = with_parts(
        &base_package(&["Sheet1"]),
        &[("xl/worksheets/sheet1.xml", sheet)],
    );
    Workbook::open_from_buffer(&bytes).unwrap()
}

#[test]
fn duplicate_row_shared_formula_lookup_scales_linearly() {
    assert_near_linear(
        "duplicate_row",
        shared_children_workbook,
        |wb| wb.duplicate_row("Sheet1", 1).unwrap(),
        500,
    );
}

#[test]
fn duplicate_row_expands_shared_children_from_first_master() {
    let sheet = worksheet(concat!(
        "<sheetData>",
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f></c></row>"#,
        r#"<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/></c></row>"#,
        r#"<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/></c></row>"#,
        "</sheetData>"
    ));
    let bytes = with_parts(
        &base_package(&["Sheet1"]),
        &[("xl/worksheets/sheet1.xml", sheet)],
    );
    let mut wb = Workbook::open_from_buffer(&bytes).unwrap();
    wb.duplicate_row("Sheet1", 2).unwrap();
    match wb.get_cell_value("Sheet1", "B3").unwrap() {
        CellValue::Formula { expr, .. } => assert_eq!(expr, "A3*2"),
        other => panic!("expected formula, got {other:?}"),
    }
}

/// `count` hyperlinks that all reference the last of `count` relationships.
fn hyperlinks_to_last_rel_workbook(count: u32) -> Workbook {
    let links: String = (1..=count)
        .map(|row| format!(r#"<hyperlink ref="A{row}" r:id="rId{count}"/>"#))
        .collect();
    let rels: String = (1..=count).map(external_hyperlink_rel).collect();
    let sheet = worksheet(&format!("<sheetData/><hyperlinks>{links}</hyperlinks>"));
    let bytes = with_parts(
        &base_package(&["Sheet1"]),
        &[
            ("xl/worksheets/sheet1.xml", sheet),
            ("xl/worksheets/_rels/sheet1.xml.rels", relationships(&rels)),
        ],
    );
    Workbook::open_from_buffer(&bytes).unwrap()
}

#[test]
fn copy_sheet_relationship_validation_scales_linearly() {
    assert_near_linear(
        "copy_sheet",
        hyperlinks_to_last_rel_workbook,
        |wb| {
            wb.copy_sheet("Sheet1", "Copy").unwrap();
        },
        1000,
    );
}

/// Two sheets whose relationship parts each hold `count` internal
/// relationships of an unknown type to distinct missing targets.
fn internal_rels_workbook(count: u32) -> Workbook {
    let rels = |prefix: &str| {
        relationships(
            &(1..=count)
                .map(|id| {
                    format!(
                        r#"<Relationship Id="rId{id}" Type="http://example.com/unknown" Target="../custom/{prefix}{id}.bin"/>"#
                    )
                })
                .collect::<String>(),
        )
    };
    let bytes = with_parts(
        &base_package(&["Sheet1", "Sheet2"]),
        &[
            ("xl/worksheets/_rels/sheet1.xml.rels", rels("deleted")),
            ("xl/worksheets/_rels/sheet2.xml.rels", rels("kept")),
        ],
    );
    Workbook::open_from_buffer(&bytes).unwrap()
}

#[test]
fn delete_sheet_unknown_target_bookkeeping_scales_linearly() {
    assert_near_linear(
        "delete_sheet",
        internal_rels_workbook,
        |wb| wb.delete_sheet("Sheet1").unwrap(),
        125,
    );
}

#[test]
fn delete_sheet_keeps_unknown_parts_still_referenced_elsewhere() {
    let unknown_rel = |id: u32, target: &str| {
        format!(
            r#"<Relationship Id="rId{id}" Type="http://example.com/unknown" Target="../custom/{target}"/>"#
        )
    };
    let bytes = with_parts(
        &base_package(&["Sheet1", "Sheet2"]),
        &[
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                relationships(&(unknown_rel(1, "shared.bin") + &unknown_rel(2, "own.bin"))),
            ),
            (
                "xl/worksheets/_rels/sheet2.xml.rels",
                relationships(&unknown_rel(1, "shared.bin")),
            ),
            ("xl/custom/shared.bin", "shared".to_string()),
            ("xl/custom/own.bin", "own".to_string()),
        ],
    );
    let mut wb = Workbook::open_from_buffer(&bytes).unwrap();
    wb.delete_sheet("Sheet1").unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(saved)).unwrap();
    assert!(archive.by_name("xl/custom/shared.bin").is_ok());
    assert!(archive.by_name("xl/custom/own.bin").is_err());
}

/// A sheet with values in rows `count+1..=2*count`, below the written range.
fn rows_below_workbook(count: u32) -> Workbook {
    let mut wb = Workbook::new();
    for row in count + 1..=count * 2 {
        wb.set_cell_value("Sheet1", &format!("A{row}"), f64::from(row))
            .unwrap();
    }
    wb
}

#[test]
fn set_cell_values_above_existing_rows_scales_linearly() {
    assert_near_linear(
        "set_cell_values",
        rows_below_workbook,
        |wb| {
            let rows = wb.get_rows("Sheet1").unwrap().len() as u32;
            let entries = (1..=rows)
                .map(|row| (format!("A{row}"), CellValue::Number(f64::from(row))))
                .collect();
            wb.set_cell_values("Sheet1", entries).unwrap();
        },
        1000,
    );
}

#[test]
fn set_sheet_data_above_existing_rows_scales_linearly() {
    assert_near_linear(
        "set_sheet_data",
        rows_below_workbook,
        |wb| {
            let rows = wb.get_rows("Sheet1").unwrap().len() as u32;
            let data = (1..=rows)
                .map(|row| vec![CellValue::Number(f64::from(row))])
                .collect();
            wb.set_sheet_data("Sheet1", data, 1, 1).unwrap();
        },
        1000,
    );
}

#[test]
fn set_cell_values_applies_unsorted_entries_in_input_order() {
    let mut wb = Workbook::new();
    let bold = wb
        .add_style(&Style {
            font: Some(FontStyle {
                bold: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
    wb.set_cell_value("Sheet1", "C3", 1.0).unwrap();
    wb.set_cell_style("Sheet1", "C3", bold).unwrap();
    wb.set_cell_value("Sheet1", "D3", 1.0).unwrap();
    wb.set_cell_style("Sheet1", "D3", bold).unwrap();
    wb.set_cell_value("Sheet1", "E3", 1.0).unwrap();

    wb.set_cell_values(
        "Sheet1",
        vec![
            ("B2".into(), CellValue::String("second".into())),
            ("A1".into(), CellValue::String("first".into())),
            ("B2".into(), CellValue::Empty),
            ("B2".into(), CellValue::Number(2.0)),
            ("A1".into(), CellValue::Number(1.0)),
            ("A1".into(), CellValue::Empty),
            ("C3".into(), CellValue::Empty),
            ("C3".into(), CellValue::Number(3.0)),
            ("D3".into(), CellValue::Number(4.0)),
            ("E3".into(), CellValue::Empty),
            ("F5".into(), CellValue::Empty),
        ],
    )
    .unwrap();

    assert_eq!(wb.get_cell_value("Sheet1", "A1").unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("Sheet1", "B2").unwrap(),
        CellValue::Number(2.0)
    );
    // A removed cell that is written again is recreated without its style;
    // an overwritten cell keeps it.
    assert_eq!(
        wb.get_cell_value("Sheet1", "C3").unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(wb.get_cell_style("Sheet1", "C3").unwrap(), None);
    assert_eq!(wb.get_cell_style("Sheet1", "D3").unwrap(), Some(bold));
    assert_eq!(wb.get_cell_value("Sheet1", "E3").unwrap(), CellValue::Empty);

    let rows = wb.get_rows("Sheet1").unwrap();
    let cells: Vec<(u32, Vec<u32>)> = rows
        .iter()
        .map(|(row, cells)| (*row, cells.iter().map(|(col, _)| *col).collect()))
        .collect();
    assert_eq!(cells, vec![(2, vec![2]), (3, vec![3, 4])]);

    // Shared strings are added in input order, as before.
    let saved = wb.save_to_buffer().unwrap();
    let sst = read_part(&saved, "xl/sharedStrings.xml");
    let second = sst.find("second").unwrap();
    let first = sst.find("first").unwrap();
    assert!(second < first, "{sst}");

    // Rows touched only by Empty entries are still created, as before.
    let sheet = read_part(&saved, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<row r="1""#), "{sheet}");
    assert!(sheet.contains(r#"<row r="5""#), "{sheet}");
}

#[test]
fn set_sheet_data_merges_with_rows_and_cells_around_the_range() {
    let mut wb = Workbook::new();
    for cell in ["A1", "C2", "E2", "B4", "A6"] {
        wb.set_cell_value("Sheet1", cell, cell).unwrap();
    }
    wb.set_sheet_data(
        "Sheet1",
        vec![
            vec![CellValue::Number(1.0), CellValue::Number(2.0)],
            vec![],
            vec![CellValue::Empty, CellValue::Number(3.0)],
        ],
        2,
        2,
    )
    .unwrap();
    let rows: Vec<(u32, Vec<(u32, CellValue)>)> = wb.get_rows("Sheet1").unwrap();
    let layout: Vec<(u32, Vec<u32>)> = rows
        .iter()
        .map(|(row, cells)| (*row, cells.iter().map(|(col, _)| *col).collect()))
        .collect();
    assert_eq!(
        layout,
        vec![(1, vec![1]), (2, vec![2, 3, 5]), (4, vec![3]), (6, vec![1]),]
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", "C2").unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(wb.get_cell_value("Sheet1", "B4").unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("Sheet1", "E2").unwrap(),
        CellValue::String("E2".into())
    );
    let saved = wb.save_to_buffer().unwrap();
    let sheet = read_part(&saved, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<row r="3""#), "{sheet}");
}
/// Sheet1 with `count` column charts over A1:B3, all in one drawing.
fn many_charts_workbook(count: u32) -> Workbook {
    let mut wb = Workbook::new();
    for row in 1..=3 {
        wb.set_cell_value("Sheet1", &format!("A{row}"), f64::from(row))
            .unwrap();
        wb.set_cell_value("Sheet1", &format!("B{row}"), f64::from(row))
            .unwrap();
    }
    let config = ChartConfig {
        chart_type: ChartType::Col,
        title: None,
        series: vec![ChartSeries {
            name: "Sheet1!$B$1".into(),
            categories: "Sheet1!$A$2:$A$3".into(),
            values: "Sheet1!$B$2:$B$3".into(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: false,
        view_3d: None,
    };
    for index in 0..count {
        let row = index * 2 + 1;
        wb.add_chart(
            "Sheet1",
            &format!("D{row}"),
            &format!("F{}", row + 1),
            &config,
        )
        .unwrap();
    }
    wb
}

#[test]
fn structural_edit_chart_owner_lookup_scales_linearly() {
    // Each chart's owner sheet was found by rescanning every chart
    // relationship of every drawing, for charts created in the session and
    // for charts read from a package.
    const SMALL: u32 = 40;
    let small = many_charts_workbook(SMALL).save_to_buffer().unwrap();
    let large = many_charts_workbook(SMALL * SCALE)
        .save_to_buffer()
        .unwrap();
    let package = |count: u32| if count == SMALL { &small } else { &large };
    // Auxiliary parts load at open, so the timing covers only the edit.
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let insert_row = |wb: &mut Workbook| wb.insert_rows("Sheet1", 1, 1).unwrap();

    assert_near_linear(
        "insert_rows with charts read from a package",
        |count| Workbook::open_from_buffer_with_options(package(count), &options).unwrap(),
        insert_row,
        SMALL,
    );
    assert_near_linear(
        "insert_rows with charts created in the session",
        many_charts_workbook,
        insert_row,
        SMALL,
    );

    let mut wb = Workbook::open_from_buffer(&large).unwrap();
    insert_row(&mut wb);
    let saved = wb.save_to_buffer().unwrap();
    for number in [1, SMALL * SCALE] {
        let chart = read_part(&saved, &format!("xl/charts/chart{number}.xml"));
        assert!(chart.contains("<c:f>Sheet1!$A$3:$A$4</c:f>"), "{chart}");
    }
}
