//! What the setters accept as a color, what they write for it, how the errors
//! repeat text of the caller, and which formulas no setter stores.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::formula::parser::parse_formula;
use sheetkit_core::raw_transfer_write::cells_to_raw_buffer;
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::shape::{ShapeConfig, ShapeType};
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};
use support::package::{assert_package_consistent, part_text, replaced_once};

const STRINGS: &str = "xl/sharedStrings.xml";
const DRAWING: &str = "xl/drawings/drawing1.xml";

fn run(text: &str, color: Option<&str>) -> RichTextRun {
    RichTextRun {
        text: text.to_string(),
        font: None,
        size: None,
        bold: true,
        italic: false,
        color: color.map(String::from),
    }
}

fn rich(color: &str) -> CellValue {
    CellValue::RichString(vec![run("plain", None), run("colored", Some(color))])
}

fn shape(fill: Option<&str>, line: Option<&str>) -> ShapeConfig {
    ShapeConfig {
        shape_type: ShapeType::Rect,
        from_cell: "B2".to_string(),
        to_cell: "D4".to_string(),
        text: None,
        fill_color: fill.map(String::from),
        line_color: line.map(String::from),
        line_width: None,
    }
}

/// The message of an `InvalidArgument` error.
fn invalid_argument(result: Result<()>) -> String {
    match result.unwrap_err() {
        Error::InvalidArgument(message) => message,
        error => panic!("{error}"),
    }
}

fn saved(wb: &Workbook) -> Vec<u8> {
    let bytes = wb.save_to_buffer().unwrap();
    assert_package_consistent(&bytes);
    bytes
}

/// A workbook with colored rich text in A1 whose stored color is `stored`.
fn workbook_with_stored_color(stored: &str) -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", rich("FFFF0000")).unwrap();
    let old = r#"rgb="FFFF0000""#;
    replaced_once(&saved(&wb), STRINGS, old, &format!("rgb=\"{stored}\""))
}

#[test]
fn rich_text_colors_are_written_as_eight_digits() {
    for (color, stored) in [
        ("#FF0000", "FFFF0000"),
        ("ff8000", "FFFF8000"),
        ("#804472c4", "804472C4"),
    ] {
        let mut wb = Workbook::new();
        let runs = vec![run("x", Some(color))];
        wb.set_cell_rich_text("Sheet1", "A1", runs).unwrap();
        let strings = part_text(&saved(&wb), STRINGS);
        assert!(strings.contains(&format!("rgb=\"{stored}\"")), "{strings}");
        let read = wb.get_cell_rich_text("Sheet1", "A1").unwrap().unwrap();
        assert_eq!(read[0].color.as_deref(), Some(stored));
    }
}

#[test]
fn an_invalid_rich_text_color_names_its_cell_and_changes_nothing() {
    type Edit = fn(&mut Workbook, CellValue) -> Result<()>;
    let edits: [(&str, Edit); 4] = [
        ("B7", |wb, value| wb.set_cell_value("Sheet1", "B7", value)),
        ("C3", |wb, value| {
            let entries = vec![("A1".to_string(), "new".into()), ("C3".to_string(), value)];
            wb.set_cell_values("Sheet1", entries)
        }),
        ("B3", |wb, value| {
            let rows = vec![vec!["new".into()], vec!["new".into(), value]];
            wb.set_sheet_data("Sheet1", rows, 2, 1)
        }),
        ("D4", |wb, value| {
            wb.set_row_values("Sheet1", 4, 3, vec!["new".into(), value])
        }),
    ];
    let long = "z".repeat(1_000);
    for (cell, edit) in edits {
        for color in ["red", "", "#FFF", "FFFF00000", "\u{e9}\u{e9}\u{e9}", &long] {
            let mut wb = Workbook::new();
            wb.set_cell_value("Sheet1", "A1", "old").unwrap();
            let before = saved(&wb);
            let message = invalid_argument(edit(&mut wb, rich(color)));
            let shown: String = color.chars().take(64).collect();
            assert!(
                message.starts_with(&format!("cell {cell}: invalid colour '{shown}")),
                "{message}"
            );
            assert!(message.len() < 200, "{message}");
            assert_eq!(saved(&wb), before, "{cell} {shown}");
        }
    }
}

/// SheetKit 1.2 wrote the documented example "#FF0000" as it was given.
#[test]
fn text_with_a_color_of_an_older_version_can_be_changed() {
    let mut wb = Workbook::open_from_buffer(&workbook_with_stored_color("#FF0000")).unwrap();
    let mut runs = wb.get_cell_rich_text("Sheet1", "A1").unwrap().unwrap();
    assert_eq!(runs[1].color.as_deref(), Some("#FF0000"));
    runs[1].text = "changed".to_string();
    wb.set_cell_rich_text("Sheet1", "A1", runs).unwrap();

    let wb = Workbook::open_from_buffer(&saved(&wb)).unwrap();
    let runs = wb.get_cell_rich_text("Sheet1", "A1").unwrap().unwrap();
    assert_eq!(runs[1], run("changed", Some("FFFF0000")));
}

#[test]
fn a_stored_text_that_is_no_color_stays_and_stops_only_its_own_setter() {
    let input = workbook_with_stored_color("red");
    for mode in [ReadMode::Lazy, ReadMode::Eager, ReadMode::Stream] {
        let options = OpenOptions::new().read_mode(mode);
        let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        let mut runs = wb.get_cell_rich_text("Sheet1", "A1").unwrap().unwrap();
        assert_eq!(runs[1].color.as_deref(), Some("red"));

        // Edits that do not write the text again, and a new shared string.
        wb.set_cell_value("Sheet1", "B1", "new").unwrap();
        wb.duplicate_row("Sheet1", 1).unwrap();
        wb.copy_sheet("Sheet1", "Copy").unwrap();
        let output = saved(&wb);
        let strings = part_text(&output, STRINGS);
        assert_eq!(strings.matches(r#"rgb="red""#).count(), 1, "{strings}");
        let reopened = Workbook::open_from_buffer(&output).unwrap();
        for (sheet, cell) in [("Sheet1", "A1"), ("Sheet1", "A2"), ("Copy", "A1")] {
            let read = reopened.get_cell_rich_text(sheet, cell).unwrap();
            assert_eq!(read.as_ref(), Some(&runs), "{sheet}!{cell}");
        }

        let message = invalid_argument(wb.set_cell_rich_text("Sheet1", "A1", runs.clone()));
        assert!(
            message.starts_with("cell A1: invalid colour 'red'"),
            "{message}"
        );
        assert_eq!(saved(&wb), output);
        runs[1].color = None;
        wb.set_cell_rich_text("Sheet1", "A1", runs).unwrap();
        wb.set_cell_value("Sheet1", "A2", "over the old text")
            .unwrap();
    }
}

#[test]
fn shape_colors_are_written_as_six_digits_and_an_alpha() {
    let mut wb = Workbook::new();
    wb.add_shape("Sheet1", &shape(Some("#804472c4"), Some("2f528f")))
        .unwrap();
    let drawing = part_text(&saved(&wb), DRAWING);
    for expected in [
        r#"<a:solidFill><a:srgbClr val="4472C4"><a:alpha val="50196"/></a:srgbClr></a:solidFill>"#,
        r#"<a:ln><a:solidFill><a:srgbClr val="2F528F"/></a:solidFill></a:ln>"#,
    ] {
        assert!(drawing.contains(expected), "{expected} in {drawing}");
    }
}

#[test]
fn an_invalid_shape_color_changes_nothing() {
    let mut wb = Workbook::new();
    let before = saved(&wb);
    for (config, expected) in [
        (shape(Some("red"), None), "shape fill: invalid colour 'red'"),
        (
            shape(Some("4472C4"), Some("#4472C")),
            "shape line: invalid colour '#4472C'",
        ),
    ] {
        let message = invalid_argument(wb.add_shape("Sheet1", &config));
        assert!(message.starts_with(expected), "{message}");
        assert_eq!(saved(&wb), before);
    }
}

#[test]
fn a_stored_shape_color_that_is_none_survives_an_edit_of_the_drawing() {
    let mut wb = Workbook::new();
    wb.add_shape("Sheet1", &shape(Some("4472C4"), None))
        .unwrap();
    let input = replaced_once(&saved(&wb), DRAWING, r#"val="4472C4""#, r#"val="red""#);
    let mut wb = Workbook::open_from_buffer(&input).unwrap();
    assert_eq!(part_text(&saved(&wb), DRAWING), part_text(&input, DRAWING));
    wb.add_shape("Sheet1", &shape(None, Some("00FF00")))
        .unwrap();
    let drawing = part_text(&saved(&wb), DRAWING);
    assert!(drawing.contains(r#"<a:srgbClr val="red"/>"#), "{drawing}");
    assert!(
        drawing.contains(r#"<a:srgbClr val="00FF00"/>"#),
        "{drawing}"
    );
}

#[test]
fn errors_repeat_a_bounded_part_of_the_text() {
    let column = |name: &str, function: Option<&str>| TableColumn {
        name: name.to_string(),
        totals_row_function: function.map(String::from),
        totals_row_label: None,
    };
    let long = format!("\u{1b}{}", "n".repeat(30_000));
    let table = |range: &str, columns: Vec<TableColumn>| TableConfig {
        name: "Table1".to_string(),
        display_name: "Table1".to_string(),
        range: range.to_string(),
        columns,
        ..TableConfig::default()
    };
    let tables = [
        table("A1:B3", vec![column(&long, None), column(&long, None)]),
        table(&format!("A1:B3:{long}"), vec![column("Name", None)]),
        table("A1:A3", vec![column("Name", Some(&long))]),
        table("A1:A3", vec![column(&long, Some("median"))]),
    ];
    // A range may be long without being invalid.
    let zeros = "0".repeat(30_000);
    let short = table(&format!("A1:A{zeros}2"), vec![column("Name", Some("sum"))]);
    let mut wb = Workbook::new();
    let message = invalid_argument(wb.add_table("Sheet1", &short));
    assert!(message.contains("000... must include"), "{message}");
    assert!(message.len() < 200, "{} bytes", message.len());
    let tables = tables.map(|table| wb.add_table("Sheet1", &table).unwrap_err());
    let shape_type = ShapeType::parse(&long).unwrap_err();
    // The first is read up to the second number, the other not at all.
    let formulas = [
        format!("1 \u{1b}{}", "2".repeat(5_000)),
        format!(")\u{1b}{}", "x".repeat(5_000)),
    ];
    let errors = formulas.map(|formula| parse_formula(&formula).unwrap_err());
    for error in errors.iter().chain(&tables).chain([&shape_type]) {
        let message = error.to_string();
        assert!(message.len() < 200, "{} bytes", message.len());
        assert!(message.contains("\\u{1b}"), "{message}");
        assert!(
            !message.contains('\u{1b}') && message.contains("..."),
            "{message}"
        );
    }
}

/// The message for a formula with the number `1E308`.
const REFUSED_NUMBER: &str = "Excel cannot open a formula with the number 1E308: \
    its decimal exponent must be from -309 to 307";

#[test]
fn a_formula_with_a_number_that_excel_cannot_read_is_not_stored() {
    let formula = |text: &str| CellValue::Formula {
        expr: text.to_string(),
        result: None,
    };
    let write_everywhere = |text: &str| {
        let value = || formula(text);
        let mut wb = Workbook::new();
        let mut writer = wb.new_stream_writer("Streamed").unwrap();
        let buffer = cells_to_raw_buffer(&[(1, vec![(6, value())])]).unwrap();
        let results = [
            wb.set_cell_formula("Sheet1", "A1", text),
            wb.fill_formula("Sheet1", "B1:B3", text),
            wb.set_cell_value("Sheet1", "C1", value()),
            wb.set_cell_values("Sheet1", vec![("D1".to_string(), value())]),
            wb.set_sheet_data("Sheet1", vec![vec![value()]], 1, 5),
            wb.set_row_values("Sheet1", 2, 5, vec![value()]),
            wb.set_sheet_data_buffer("Sheet1", &buffer, "A1"),
            writer.write_row(1, &[value()]),
            writer.write_rows(2, &[vec![value()]]),
        ];
        (wb, results)
    };

    let (wb, results) = write_everywhere("IF(A9>1E308,1,0)");
    for result in results {
        assert_eq!(invalid_argument(result), REFUSED_NUMBER);
    }
    assert!(wb.get_rows("Sheet1").unwrap().is_empty());

    let (_, results) = write_everywhere("IF(A9>9.99999999999999E307,1,0)");
    for result in results {
        result.unwrap();
    }
    // Nothing is stored here.
    assert_eq!(
        wb.evaluate_formula("Sheet1", "1E308/1E308").unwrap(),
        CellValue::Number(1.0)
    );
}

#[test]
fn a_stored_formula_with_a_number_that_excel_cannot_read_stays() {
    const SHEET: &str = "xl/worksheets/sheet1.xml";
    let mut wb = Workbook::new();
    wb.set_cell_formula("Sheet1", "A1", "1E307/1E307").unwrap();
    let input = replaced_once(&saved(&wb), SHEET, "1E307/1E307", "1E308/1E308");
    let mut wb = Workbook::open_from_buffer(&input).unwrap();
    wb.calculate_all().unwrap();
    wb.set_cell_value("Sheet1", "B1", 1.0).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Formula {
            expr: "1E308/1E308".to_string(),
            result: Some(Box::new(CellValue::Number(1.0))),
        }
    );
    let xml = part_text(&saved(&wb), SHEET);
    assert!(xml.contains("<f>1E308/1E308</f>"), "{xml}");
}
