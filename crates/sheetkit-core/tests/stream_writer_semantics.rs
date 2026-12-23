//! Streamed sheets keep every column setting, text and date they are given,
//! apply Excel's cell text limit, and open without selecting extra tabs.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::stream::StreamWriter;
use sheetkit_core::style::{NumFmtStyle, Style};
use sheetkit_core::workbook::Workbook;

use support::package::part_text;

const SHEET: &str = "Streamed";
const SHEET_PATH: &str = "xl/worksheets/sheet2.xml";

/// Save a new workbook whose second sheet is streamed by `write`.
fn save_streamed(write: impl FnOnce(&mut StreamWriter)) -> Vec<u8> {
    let mut workbook = Workbook::new();
    let mut writer = workbook.new_stream_writer(SHEET).unwrap();
    write(&mut writer);
    workbook.apply_stream_writer(writer).unwrap();
    workbook.save_to_buffer().unwrap()
}

/// The `min` and `max` of every `<col>` element, in document order.
fn col_spans(xml: &str) -> Vec<(u32, u32)> {
    let attribute = |element: &str, name: &str| -> u32 {
        let value = element.split(&format!(" {name}=\"")).nth(1).unwrap();
        value.split('"').next().unwrap().parse().unwrap()
    };
    xml.split("<col ")
        .skip(1)
        .map(|rest| {
            let element = format!(" {}", rest.split('>').next().unwrap());
            (attribute(&element, "min"), attribute(&element, "max"))
        })
        .collect()
}

fn text_run(text: &str) -> RichTextRun {
    RichTextRun {
        text: text.to_string(),
        font: None,
        size: None,
        bold: false,
        italic: false,
        color: None,
    }
}

fn formula(result: CellValue) -> CellValue {
    CellValue::Formula {
        expr: "A1".to_string(),
        result: Some(Box::new(result)),
    }
}

#[test]
fn settings_of_one_column_are_combined() {
    let mut workbook = Workbook::new();
    let style = workbook
        .add_style(&Style {
            num_fmt: Some(NumFmtStyle::Builtin(4)),
            ..Style::default()
        })
        .unwrap();
    let mut writer = workbook.new_stream_writer(SHEET).unwrap();
    writer.set_col_style(3, style).unwrap();
    writer.set_col_visible(3, false).unwrap();
    writer.set_col_outline_level(3, 2).unwrap();
    writer.set_col_width_range(1, 5, 20.0).unwrap();
    writer.write_row(1, &[CellValue::from("a")]).unwrap();
    workbook.apply_stream_writer(writer).unwrap();
    let saved = workbook.save_to_buffer().unwrap();

    let xml = part_text(&saved, SHEET_PATH);
    assert_eq!(col_spans(&xml), [(1, 2), (3, 3), (4, 5)], "{xml}");
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    for col in ["A", "B", "C", "D", "E"] {
        let configured = col == "C";
        assert_eq!(reopened.get_col_width(SHEET, col).unwrap(), Some(20.0));
        assert_eq!(
            reopened.get_col_style(SHEET, col).unwrap(),
            if configured { style } else { 0 }
        );
        assert_eq!(reopened.get_col_visible(SHEET, col).unwrap(), !configured);
        assert_eq!(
            reopened.get_col_outline_level(SHEET, col).unwrap(),
            if configured { 2 } else { 0 }
        );
    }
}

#[test]
fn the_last_width_set_for_a_column_applies() {
    let saved = save_streamed(|writer| {
        writer.set_col_width_range(8, 9, 40.0).unwrap();
        writer.set_col_width_range(1, 4, 10.0).unwrap();
        writer.set_col_width_range(3, 6, 20.0).unwrap();
        writer.set_col_width(2, 30.0).unwrap();
        // Setting a range again also overrides what was set in between.
        writer.set_col_width_range(1, 4, 15.0).unwrap();
        writer.set_col_width(6, 25.0).unwrap();
    });
    let xml = part_text(&saved, SHEET_PATH);
    assert_eq!(col_spans(&xml), [(1, 4), (5, 5), (6, 6), (8, 9)], "{xml}");
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    let widths = ["A", "B", "C", "D", "E", "F", "G", "H", "I"]
        .map(|col| reopened.get_col_width(SHEET, col).unwrap());
    let set = |width| Some(width);
    assert_eq!(
        widths,
        [
            set(15.0),
            set(15.0),
            set(15.0),
            set(15.0),
            set(20.0),
            set(25.0),
            None,
            set(40.0),
            set(40.0)
        ]
    );
}

#[test]
fn a_reversed_column_range_is_rejected() {
    let mut writer = StreamWriter::new(SHEET);
    let error = writer.set_col_width_range(9, 7, 10.0).unwrap_err();
    assert!(matches!(error, Error::InvalidArgument(_)), "{error}");
}

/// Sheet names are compared in any letter case, before a row is written.
#[test]
fn a_writer_for_a_sheet_name_in_use_is_refused() {
    let workbook = Workbook::new();
    for name in ["Sheet1", "sheet1", "SHEET1"] {
        let result = workbook.new_stream_writer(name).map(|_| ());
        assert!(
            matches!(&result, Err(Error::SheetAlreadyExists { name: used }) if used == name),
            "{name}: {result:?}"
        );
    }
}

#[test]
fn frozen_panes_do_not_select_the_sheet() {
    let saved = save_streamed(|writer| {
        writer.set_freeze_panes("B2").unwrap();
        writer.write_row(1, &[CellValue::from("a")]).unwrap();
    });
    let xml = part_text(&saved, SHEET_PATH);
    assert!(xml.contains("<pane "), "{xml}");
    assert!(!xml.contains("tabSelected"), "{xml}");
}

#[test]
fn text_with_significant_space_is_marked() {
    let texts = [
        "  lead",
        "trail ",
        "two  spaces",
        "line\nbreak",
        "tab\there",
    ];
    let saved = save_streamed(|writer| {
        let mut row: Vec<CellValue> = texts.map(CellValue::from).to_vec();
        row.push(CellValue::RichString(vec![
            text_run(" rich"),
            text_run(" x"),
        ]));
        writer.write_row(1, &row).unwrap();
        writer
            .write_row(2, &[CellValue::from("plain text")])
            .unwrap();
    });
    let xml = part_text(&saved, SHEET_PATH);
    for text in texts.iter().chain(&[" rich x"]) {
        let expected = format!("<t xml:space=\"preserve\">{text}</t>");
        assert!(xml.contains(&expected), "{text:?}: {xml}");
    }
    assert!(xml.contains("<t>plain text</t>"), "{xml}");
}

#[test]
fn cell_text_is_limited_to_excels_length() {
    let long = "x".repeat(40_000);
    let half = "x".repeat(20_000);
    for value in [
        CellValue::from(long.as_str()),
        CellValue::RichString(vec![text_run(&half), text_run(&half)]),
        formula(CellValue::from(long.as_str())),
    ] {
        let mut writer = StreamWriter::new(SHEET);
        for result in [
            writer.write_row(1, std::slice::from_ref(&value)),
            writer.write_rows(1, &[vec![value.clone()]]),
        ] {
            assert!(
                matches!(
                    result,
                    Err(Error::CellValueTooLong {
                        length: 40_000,
                        max: 32_767
                    })
                ),
                "{result:?}"
            );
        }
        // A refused row leaves the writer usable.
        writer.write_row(1, &[CellValue::from("short")]).unwrap();
    }
}

#[test]
fn the_text_limit_counts_utf16_code_units() {
    let hangul = "\u{d55c}".repeat(11_000);
    let row = [
        CellValue::from(hangul.as_str()),
        formula(CellValue::from(hangul.as_str())),
    ];
    let saved = save_streamed(|writer| writer.write_row(1, &row).unwrap());
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(reopened.get_cell_value(SHEET, "A1").unwrap(), row[0]);
    assert_eq!(reopened.get_cell_value(SHEET, "B1").unwrap(), row[1]);

    // A character outside the Basic Multilingual Plane is two code units.
    let mut writer = StreamWriter::new(SHEET);
    let error = writer
        .write_row(1, &[CellValue::from("\u{1f600}".repeat(16_384))])
        .unwrap_err();
    assert!(
        matches!(error, Error::CellValueTooLong { length: 32_768, .. }),
        "{error}"
    );
}

#[test]
fn dates_around_the_nonexistent_leap_day_keep_their_serial() {
    let mut workbook = Workbook::new();
    let date_style = workbook
        .add_style(&Style {
            num_fmt: Some(NumFmtStyle::Builtin(14)),
            ..Style::default()
        })
        .unwrap();
    // The last value of each day rounds up to midnight as a time of day.
    let serials = [
        0.0,
        0.25,
        0.999_999_999_9,
        1.0,
        59.0,
        59.999_999_999_9,
        60.0,
        60.5,
        60.999_999_999_9,
        61.0,
    ];
    let mut writer = workbook.new_stream_writer(SHEET).unwrap();
    for (row, serial) in (1..).zip(serials) {
        let date = CellValue::Date(serial);
        let values = [date.clone(), formula(date)];
        writer
            .write_row_with_style(row, &values, date_style)
            .unwrap();
    }
    workbook.apply_stream_writer(writer).unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    assert!(!part_text(&saved, SHEET_PATH).contains("1900-02-29"));

    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    for (row, serial) in (1..).zip(serials) {
        assert_eq!(
            reopened.get_cell_value(SHEET, &format!("A{row}")).unwrap(),
            CellValue::Date(serial)
        );
        let CellValue::Formula { result, .. } =
            reopened.get_cell_value(SHEET, &format!("B{row}")).unwrap()
        else {
            panic!("B{row} is not a formula");
        };
        let cached = match result.as_deref() {
            Some(CellValue::Date(value) | CellValue::Number(value)) => *value,
            other => panic!("B{row}: {other:?}"),
        };
        assert_eq!(cached, serial);
    }
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_trusted_stream_exceeds_default_formula_text() {
    support::heavy::require_heavy();
    const DEFAULT_FORMULA_TEXT: usize = 256 * 1024 * 1024;
    let text = format!("LEN(\"{}\")", "x".repeat(8_000));
    let rows = u32::try_from(DEFAULT_FORMULA_TEXT / text.len() + 2).unwrap();
    let value = [CellValue::Formula {
        expr: text,
        result: None,
    }];
    let mut workbook = Workbook::new();
    let mut writer = workbook.new_stream_writer(SHEET).unwrap();
    for row in 1..=rows {
        writer.write_row(row, &value).unwrap();
    }
    workbook.apply_stream_writer(writer).unwrap();
}
