//! Lenient `xsd:boolean` reads: packages whose producers write `True`,
//! `yes`, `t` and similar spellings still open in every read mode, and
//! values that are not booleans are still rejected.

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::style::{FontStyle, Style};
use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;

const WORKBOOK: &str = "xl/workbook.xml";
const SHEET: &str = "xl/worksheets/sheet1.xml";
const STYLES: &str = "xl/styles.xml";
const SST: &str = "xl/sharedStrings.xml";
const MODES: [ReadMode; 3] = [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream];

fn parts(buffer: &[u8]) -> Vec<(String, Vec<u8>)> {
    let mut archive = zip::ZipArchive::new(Cursor::new(buffer)).unwrap();
    let mut output = Vec::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        output.push((entry.name().to_string(), bytes));
    }
    output
}

fn part_text(buffer: &[u8], name: &str) -> String {
    let (_, bytes) = parts(buffer)
        .into_iter()
        .find(|(part_name, _)| part_name == name)
        .unwrap_or_else(|| panic!("missing part {name}"));
    String::from_utf8(bytes).unwrap()
}

fn rezip(parts: &[(String, Vec<u8>)]) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in parts {
        writer
            .start_file(
                name,
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated),
            )
            .unwrap();
        writer.write_all(bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// Apply each `(part, from, to)` replacement once; every `from` must occur.
fn rewrite(buffer: &[u8], edits: &[(&str, &str, &str)]) -> Vec<u8> {
    let mut parts = parts(buffer);
    for (name, from, to) in edits {
        let part = parts
            .iter_mut()
            .find(|(part_name, _)| part_name == name)
            .unwrap_or_else(|| panic!("missing part {name}"));
        let text = String::from_utf8(part.1.clone()).unwrap();
        assert!(text.contains(from), "{from} not found in {name}: {text}");
        part.1 = text.replacen(from, to, 1).into_bytes();
    }
    rezip(&parts)
}

/// A1 is a bold-styled number, C1 a bold rich-text shared string, row 2 has
/// a custom height, and column B a custom width.
fn base_workbook() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::Number(1.0))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "A2", CellValue::Number(2.0))
        .unwrap();
    workbook.set_row_height("Sheet1", 2, 30.0).unwrap();
    workbook.set_col_width("Sheet1", "B", 20.0).unwrap();
    let style = workbook
        .add_style(&Style {
            font: Some(FontStyle {
                bold: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
    workbook.set_cell_style("Sheet1", "A1", style).unwrap();
    workbook
        .set_cell_rich_text(
            "Sheet1",
            "C1",
            vec![RichTextRun {
                text: "Bold".to_string(),
                font: None,
                size: None,
                bold: true,
                italic: false,
                color: None,
            }],
        )
        .unwrap();
    workbook.save_to_buffer().unwrap()
}

fn lenient_package(custom_height: &str) -> Vec<u8> {
    let sheet_format =
        format!(r#"<sheetFormatPr defaultRowHeight="15" customHeight="{custom_height}"/><cols>"#);
    rewrite(
        &base_workbook(),
        &[
            (SHEET, "<cols>", &sheet_format),
            (
                SHEET,
                r#"<row r="2" ht="30" customHeight="true">"#,
                r#"<row r="2" ht="30" customHeight="true" hidden="True">"#,
            ),
            (
                SHEET,
                r#"customWidth="true""#,
                r#"customWidth="true" hidden=" 1 ""#,
            ),
            (
                WORKBOOK,
                r#"<workbookPr "#,
                r#"<workbookPr date1904="TRUE" "#,
            ),
            (STYLES, r#"applyFont="true""#, r#"applyFont="Yes""#),
            (SST, "<rPr><b/></rPr>", r#"<rPr><b val="t"/></rPr>"#),
        ],
    )
}

fn open(buffer: &[u8], mode: ReadMode) -> sheetkit_core::error::Result<Workbook> {
    Workbook::open_from_buffer_with_options(buffer, &OpenOptions::new().read_mode(mode))
}

/// Make edits that mark the workbook, first sheet, styles and shared-string
/// parts as modified, so a save serializes them from the parsed model
/// instead of copying the original bytes.
fn touch_every_part(workbook: &mut Workbook) {
    workbook.new_sheet("Sheet2").unwrap();
    workbook
        .set_cell_value("Sheet1", "D1", CellValue::String("New".to_string()))
        .unwrap();
    workbook
        .add_style(&Style {
            font: Some(FontStyle {
                italic: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
}

fn stream_row_count(workbook: &Workbook) -> sheetkit_core::error::Result<usize> {
    let mut reader = workbook.open_sheet_reader("Sheet1")?;
    let mut count = 0;
    loop {
        let batch = reader.next_batch(1000)?;
        if batch.is_empty() {
            return Ok(count);
        }
        count += batch.len();
    }
}

#[test]
fn lenient_boolean_spellings_open_and_read_in_every_mode() {
    let buffer = lenient_package("yes");
    for mode in MODES {
        let workbook = open(&buffer, mode).unwrap_or_else(|error| panic!("{mode:?}: {error}"));
        let rows = workbook.get_rows("Sheet1").unwrap();
        assert_eq!(rows.len(), 2, "{mode:?}");
        assert_eq!(
            workbook.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::Number(1.0),
            "{mode:?}"
        );
        assert_eq!(
            workbook.get_cell_value("Sheet1", "C1").unwrap(),
            CellValue::String("Bold".to_string()),
            "{mode:?}"
        );
        assert_eq!(stream_row_count(&workbook).unwrap(), 2, "{mode:?}");
        assert!(workbook.get_row_visible("Sheet1", 1).unwrap(), "{mode:?}");
        assert!(!workbook.get_row_visible("Sheet1", 2).unwrap(), "{mode:?}");
        assert!(workbook.get_col_visible("Sheet1", "A").unwrap(), "{mode:?}");
        assert!(
            !workbook.get_col_visible("Sheet1", "B").unwrap(),
            "{mode:?}"
        );
        let runs = workbook
            .get_cell_rich_text("Sheet1", "C1")
            .unwrap()
            .unwrap();
        assert!(runs[0].bold, "{mode:?}");
        assert_eq!(workbook.get_cell_style("Sheet1", "A1").unwrap(), Some(1));

        // Edits force the workbook, sheet, styles and shared-string parts to
        // be serialized again. The parsed values come back in canonical
        // form, which shows each spelling was read as true, not dropped.
        let mut workbook = workbook;
        touch_every_part(&mut workbook);
        let saved = workbook.save_to_buffer().unwrap();
        let workbook_xml = part_text(&saved, WORKBOOK);
        assert!(
            workbook_xml.contains(r#"date1904="true""#),
            "{mode:?}: {workbook_xml}"
        );
        let styles_xml = part_text(&saved, STYLES);
        assert!(
            styles_xml.contains(r#"applyFont="true""#),
            "{mode:?}: {styles_xml}"
        );
        assert!(!styles_xml.contains("Yes"), "{mode:?}: {styles_xml}");
        let sheet_xml = part_text(&saved, SHEET);
        assert!(
            sheet_xml.contains(r#"customHeight="true"/>"#),
            "{mode:?}: {sheet_xml}"
        );
        assert!(
            sheet_xml.contains(r#"hidden="true" customWidth="true""#),
            "{mode:?}: {sheet_xml}"
        );
        assert!(
            sheet_xml.contains(r#"hidden="true" customHeight="true""#),
            "{mode:?}: {sheet_xml}"
        );
        let sst_xml = part_text(&saved, SST);
        assert!(
            sst_xml.contains(r#"<b val="true"/>"#),
            "{mode:?}: {sst_xml}"
        );
        let reopened = open(&saved, mode).unwrap();
        assert!(!reopened.get_row_visible("Sheet1", 2).unwrap(), "{mode:?}");
        assert!(
            !reopened.get_col_visible("Sheet1", "B").unwrap(),
            "{mode:?}"
        );
    }
}

#[test]
fn values_that_are_not_booleans_are_still_rejected() {
    let buffer = lenient_package("maybe");
    for mode in MODES {
        let error = open(&buffer, mode)
            .and_then(|workbook| workbook.get_rows("Sheet1").map(|_| ()))
            .expect_err("customHeight=\"maybe\" must not open");
        assert!(
            matches!(&error, Error::XmlDeserialize(message) if message.contains("maybe")),
            "{mode:?}: {error:?}"
        );
    }
}

#[test]
fn an_empty_optional_boolean_reads_as_unset() {
    let buffer = lenient_package("");
    for mode in MODES {
        let mut workbook = open(&buffer, mode).unwrap_or_else(|error| panic!("{mode:?}: {error}"));
        assert_eq!(workbook.get_rows("Sheet1").unwrap().len(), 2, "{mode:?}");
        touch_every_part(&mut workbook);
        let saved = workbook.save_to_buffer().unwrap();
        let sheet_xml = part_text(&saved, SHEET);
        assert!(
            sheet_xml.contains(r#"<sheetFormatPr defaultRowHeight="15"/>"#),
            "{mode:?}: {sheet_xml}"
        );
    }
}
