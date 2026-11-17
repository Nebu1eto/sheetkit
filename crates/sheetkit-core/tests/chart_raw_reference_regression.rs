//! Structural edits on workbooks whose charts were read from a package.
//!
//! Chart parts read from a file stay as raw XML. Row and column edits
//! rewrite only the text of their series formulas, with the reference
//! shifting that charts created in the session get, and keep every other
//! byte of the part.

use std::io::{Read, Write};

use quick_xml::events::Event;
use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};

const CHART_PATH: &str = "xl/charts/chart1.xml";
/// A chart part written by Microsoft Excel; see fixtures/excel/README.md.
const EXCEL_CHART: &str = include_str!("fixtures/excel/column-chart.xml");

fn series(name: &str, categories: &str, values: &str) -> ChartSeries {
    ChartSeries {
        name: name.into(),
        categories: categories.into(),
        values: values.into(),
        x_values: None,
        bubble_sizes: None,
    }
}

fn config(chart_type: ChartType, series: Vec<ChartSeries>) -> ChartConfig {
    ChartConfig {
        chart_type,
        title: None,
        series,
        show_legend: false,
        view_3d: None,
    }
}

fn read_part(bytes: &[u8], name: &str) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut data = Vec::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_end(&mut data)
        .unwrap();
    data
}

/// Return a copy of the package in `base` with `name` replaced by `data`.
fn with_part(base: &[u8], name: &str, data: &[u8]) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(base)).unwrap();
    let mut out = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let entry_name = entry.name().to_string();
        let mut entry_data = Vec::new();
        entry.read_to_end(&mut entry_data).unwrap();
        out.start_file(entry_name.as_str(), options).unwrap();
        if entry_name == name {
            out.write_all(data).unwrap();
        } else {
            out.write_all(&entry_data).unwrap();
        }
    }
    out.finish().unwrap().into_inner()
}

/// Decoded text of every `c:f` element of a chart part, in document order.
fn chart_formulas(part: &[u8]) -> Vec<String> {
    let mut reader = quick_xml::Reader::from_str(std::str::from_utf8(part).unwrap());
    let mut formulas = Vec::new();
    let mut open: Option<String> = None;
    loop {
        match reader.read_event().unwrap() {
            Event::Start(start) if start.name().as_ref() == "c:f" => open = Some(String::new()),
            Event::Text(text) => {
                if let Some(formula) = &mut open {
                    formula.push_str(&text.xml10_content());
                }
            }
            Event::GeneralRef(reference) => {
                if let Some(formula) = &mut open {
                    match reference.resolve_char_ref().unwrap() {
                        Some(ch) => formula.push(ch),
                        None => formula.push_str(
                            quick_xml::escape::resolve_predefined_entity(&reference).unwrap(),
                        ),
                    }
                }
            }
            Event::End(end) if end.name().as_ref() == "c:f" => {
                formulas.extend(open.take());
            }
            Event::Eof => break,
            _ => {}
        }
    }
    formulas
}

/// The open modes a chart read from a package can arrive through.
fn open_modes() -> Vec<(&'static str, OpenOptions)> {
    vec![
        ("lazy", OpenOptions::new()),
        ("eager", OpenOptions::new().read_mode(ReadMode::Eager)),
        (
            "eager with auxiliary parts",
            OpenOptions::new()
                .read_mode(ReadMode::Eager)
                .aux_parts(AuxParts::EagerLoad),
        ),
    ]
}

/// Sheet1 holds a column chart over A1:B5 and the sheet Other has no chart.
fn chart_package() -> Vec<u8> {
    let mut wb = Workbook::new();
    for row in 1..=5 {
        wb.set_cell_value("Sheet1", &format!("A{row}"), format!("x{row}"))
            .unwrap();
        wb.set_cell_value("Sheet1", &format!("B{row}"), f64::from(row))
            .unwrap();
    }
    wb.add_chart(
        "Sheet1",
        "D2",
        "J15",
        &config(
            ChartType::Col,
            vec![series(
                "Sheet1!$B$1",
                "Sheet1!$A$2:$A$5",
                "Sheet1!$B$2:$B$5",
            )],
        ),
    )
    .unwrap();
    wb.new_sheet("Other").unwrap();
    wb.set_cell_value("Other", "A1", 1.0).unwrap();
    wb.save_to_buffer().unwrap()
}

#[test]
fn structural_edits_update_a_chart_read_from_a_package() {
    let base = chart_package();
    for (mode, options) in open_modes() {
        let mut wb = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
        wb.insert_rows("Sheet1", 1, 1)
            .unwrap_or_else(|error| panic!("{mode}: {error}"));
        let saved = wb.save_to_buffer().unwrap();
        assert_eq!(
            chart_formulas(&read_part(&saved, CHART_PATH)),
            ["Sheet1!$B$2", "Sheet1!$A$3:$A$6", "Sheet1!$B$3:$B$6"],
            "{mode}"
        );

        let mut wb = Workbook::open_from_buffer_with_options(&saved, &options).unwrap();
        wb.remove_row("Sheet1", 1).unwrap();
        wb.insert_cols("Sheet1", "A", 2).unwrap();
        wb.remove_col("Sheet1", "B").unwrap();
        wb.duplicate_row("Sheet1", 3).unwrap();
        let saved = wb.save_to_buffer().unwrap();
        assert_eq!(
            chart_formulas(&read_part(&saved, CHART_PATH)),
            ["Sheet1!$C$1", "Sheet1!$B$2:$B$6", "Sheet1!$C$2:$C$6"],
            "{mode}"
        );
        Workbook::open_from_buffer(&saved).unwrap();
    }
}

/// A labeled structural edit.
type Edit = (&'static str, fn(&mut Workbook));

#[test]
fn chart_with_an_unprefixed_root_is_updated_in_place() {
    // SheetKit 1.0 wrote the chart root as `<chartSpace>` in no namespace.
    let base = chart_package();
    let written = String::from_utf8(read_part(&base, CHART_PATH)).unwrap();
    assert!(written.contains("<c:chartSpace "), "{written}");
    let legacy = written
        .replacen("<c:chartSpace ", "<chartSpace ", 1)
        .replacen("</c:chartSpace>", "</chartSpace>", 1);
    let package = with_part(&base, CHART_PATH, legacy.as_bytes());
    let expected = legacy
        .replacen("<c:f>Sheet1!$B$1</c:f>", "<c:f>Sheet1!$B$2</c:f>", 1)
        .replacen(
            "<c:f>Sheet1!$A$2:$A$5</c:f>",
            "<c:f>Sheet1!$A$3:$A$6</c:f>",
            1,
        )
        .replacen(
            "<c:f>Sheet1!$B$2:$B$5</c:f>",
            "<c:f>Sheet1!$B$3:$B$6</c:f>",
            1,
        );
    assert_ne!(expected, legacy);
    for (mode, options) in open_modes() {
        let mut wb = Workbook::open_from_buffer_with_options(&package, &options).unwrap();
        wb.insert_rows("Sheet1", 1, 1).unwrap();
        let saved = wb.save_to_buffer().unwrap();
        let chart = String::from_utf8(read_part(&saved, CHART_PATH)).unwrap();
        assert_eq!(chart, expected, "{mode}");
    }
}

#[test]
fn edits_that_change_no_chart_formula_keep_chart_bytes() {
    let base = chart_package();
    let original = read_part(&base, CHART_PATH);
    let edits: [Edit; 4] = [
        ("insert rows on Other", |wb| {
            wb.insert_rows("Other", 1, 3).unwrap()
        }),
        ("remove column on Other", |wb| {
            wb.remove_col("Other", "A").unwrap()
        }),
        ("insert rows below the chart data", |wb| {
            wb.insert_rows("Sheet1", 100, 1).unwrap()
        }),
        ("duplicate row on Other", |wb| {
            wb.duplicate_row("Other", 1).unwrap()
        }),
    ];
    for (mode, options) in open_modes() {
        for (label, edit) in edits {
            let mut wb = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
            edit(&mut wb);
            let saved = wb.save_to_buffer().unwrap();
            assert_eq!(read_part(&saved, CHART_PATH), original, "{mode}: {label}");
        }
    }
}

#[test]
fn excel_chart_keeps_every_byte_except_series_formula_texts() {
    // An element in a foreign namespace with an `f` child must stay as is.
    let fixture = EXCEL_CHART.replacen(
        "<c:extLst><c:ext uri=\"{C3380CC4",
        "<x:opaque xmlns:x=\"urn:example:opaque\"><x:f>Sheet1!$B$2</x:f></x:opaque><c:extLst><c:ext uri=\"{C3380CC4",
        1,
    );
    assert_ne!(fixture, EXCEL_CHART);
    assert_eq!(
        chart_formulas(fixture.as_bytes()),
        ["Sheet1!$B$1", "Sheet1!$A$2:$A$5", "Sheet1!$B$2:$B$5"]
    );
    let package = with_part(&chart_package(), CHART_PATH, fixture.as_bytes());
    let expected = fixture
        .replacen("<c:f>Sheet1!$B$1</c:f>", "<c:f>Sheet1!$A$2</c:f>", 1)
        .replacen("<c:f>Sheet1!$A$2:$A$5</c:f>", "<c:f>Sheet1!#REF!</c:f>", 1)
        .replacen(
            "<c:f>Sheet1!$B$2:$B$5</c:f>",
            "<c:f>Sheet1!$A$3:$A$6</c:f>",
            1,
        );
    for (mode, options) in open_modes() {
        let mut wb = Workbook::open_from_buffer_with_options(&package, &options).unwrap();
        wb.insert_rows("Sheet1", 1, 1).unwrap();
        wb.remove_col("Sheet1", "A").unwrap();
        let saved = wb.save_to_buffer().unwrap();
        let chart = String::from_utf8(read_part(&saved, CHART_PATH)).unwrap();
        assert_eq!(chart, expected, "{mode}");
    }
}

/// Charts of several groups, sheet-name quoting, and a chart that reads
/// another sheet's data.
fn differential_workbook() -> Workbook {
    let mut wb = Workbook::new();
    wb.new_sheet("Data Sheet").unwrap();
    wb.new_sheet("It's").unwrap();
    for sheet in ["Sheet1", "Data Sheet", "It's"] {
        for row in 1..=10 {
            wb.set_cell_value(sheet, &format!("A{row}"), f64::from(row))
                .unwrap();
        }
    }
    wb.add_chart(
        "Sheet1",
        "H1",
        "N10",
        &config(
            ChartType::ColLine,
            vec![
                series("Sheet1!$B$1", "Sheet1!$A$2:$A$9", "Sheet1!$B$2:$B$9"),
                series("Sheet1!$C$1", "Sheet1!$A$2:$A$9", "Sheet1!$C$2:$C$9"),
            ],
        ),
    )
    .unwrap();
    let mut scatter = series(
        "'Data Sheet'!$B$1",
        "'Data Sheet'!$A$2:$A$6",
        "'Data Sheet'!$B$2:$B$6",
    );
    scatter.x_values = Some("'Data Sheet'!$A$2:$A$6".into());
    wb.add_chart(
        "Data Sheet",
        "D1",
        "J10",
        &config(ChartType::Scatter, vec![scatter]),
    )
    .unwrap();
    let mut bubble = series("Sheet1!$D$1", "", "Sheet1!$E$2:$E$4");
    bubble.x_values = Some("'It''s'!$A$1:$A$3".into());
    bubble.bubble_sizes = Some("Sheet1!$F$2:$F$4".into());
    wb.add_chart(
        "It's",
        "D1",
        "J10",
        &config(ChartType::Bubble, vec![bubble]),
    )
    .unwrap();
    wb.add_chart(
        "It's",
        "D12",
        "J20",
        &config(
            ChartType::Pie,
            vec![series(
                "Sheet1!$B$1",
                "Sheet1!$A$2:$A$9",
                "Sheet1!$B$2:$B$9",
            )],
        ),
    )
    .unwrap();
    wb
}

fn differential_edits(wb: &mut Workbook) {
    wb.insert_rows("Sheet1", 2, 2).unwrap();
    wb.remove_row("Sheet1", 1).unwrap();
    wb.insert_cols("Sheet1", "B", 1).unwrap();
    wb.remove_col("Sheet1", "A").unwrap();
    wb.duplicate_row("Sheet1", 4).unwrap();
    wb.insert_rows("Data Sheet", 1, 1).unwrap();
    wb.remove_col("Data Sheet", "A").unwrap();
    wb.insert_cols("It's", "A", 1).unwrap();
}

fn all_chart_formulas(package: &[u8]) -> Vec<(String, Vec<String>)> {
    (1..=4)
        .map(|number| {
            let path = format!("xl/charts/chart{number}.xml");
            let formulas = chart_formulas(&read_part(package, &path));
            (path, formulas)
        })
        .collect()
}

#[test]
fn raw_charts_shift_formulas_like_typed_charts() {
    let mut typed = differential_workbook();
    let original = all_chart_formulas(&typed.save_to_buffer().unwrap());
    differential_edits(&mut typed);
    let typed_formulas = all_chart_formulas(&typed.save_to_buffer().unwrap());
    assert_ne!(typed_formulas, original);
    assert!(
        typed_formulas
            .iter()
            .any(|(_, formulas)| formulas.iter().any(|formula| formula.contains("#REF!"))),
        "{typed_formulas:?}"
    );

    let package = differential_workbook().save_to_buffer().unwrap();
    for (mode, options) in open_modes() {
        let mut raw = Workbook::open_from_buffer_with_options(&package, &options).unwrap();
        differential_edits(&mut raw);
        let raw_formulas = all_chart_formulas(&raw.save_to_buffer().unwrap());
        assert_eq!(raw_formulas, typed_formulas, "{mode}");
    }
}

#[test]
fn malformed_chart_rejects_the_edit_without_mutation() {
    let package = with_part(
        &chart_package(),
        CHART_PATH,
        b"<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart>",
    );
    for (mode, options) in open_modes() {
        let mut wb = Workbook::open_from_buffer_with_options(&package, &options).unwrap();
        let before = wb.save_to_buffer().unwrap();
        let error = wb.insert_rows("Other", 1, 1).unwrap_err();
        assert!(
            matches!(&error, sheetkit_core::error::Error::XmlDeserialize(message) if message.starts_with(CHART_PATH)),
            "{mode}: {error:?}"
        );
        assert_eq!(wb.save_to_buffer().unwrap(), before, "{mode}");
    }
}
