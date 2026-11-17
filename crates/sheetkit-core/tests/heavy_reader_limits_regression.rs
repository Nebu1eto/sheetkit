//! The skipped-event limit at its production value, on every worksheet
//! reading path, through the public API.

#[path = "support/heavy.rs"]
mod heavy;

use std::io::{Cursor, Read, Write};

use sheetkit_core::workbook::Workbook;
use zip::write::SimpleFileOptions;

/// The production skipped-event limit.
const LIMIT: usize = 1 << 22;
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CF: &str = r#"<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>1</formula></cfRule></conditionalFormatting>"#;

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

/// A package whose first worksheet is `sheet`.
fn package(sheet: &str) -> Vec<u8> {
    let base = Workbook::new().save_to_buffer().unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in parts(&base) {
        writer
            .start_file(
                &name,
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated),
            )
            .unwrap();
        if name == "xl/worksheets/sheet1.xml" {
            writer.write_all(sheet.as_bytes()).unwrap();
        } else {
            writer.write_all(&bytes).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}

/// Exactly `count` (at least 2) set-aside events from elements whose
/// attribute values vary, so the part stays within the compression-ratio
/// limit.
fn set_aside(count: usize) -> String {
    let mut state = 0x9e37_79b9_7f4a_7c15_u64;
    let mut element = |closing: &str| {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        format!(r#"<u a="{state:016x}"{closing}"#)
    };
    let mut xml = String::with_capacity(count * 14);
    let mut left = count;
    if !left.is_multiple_of(2) {
        xml.push_str(&element("> </u>"));
        left -= 3;
    }
    for _ in 0..left / 2 {
        xml.push_str(&element("/>"));
    }
    xml
}

/// The worksheet around `sheet_data` on the direct path, the XML 1.1 serde
/// path and the conditionalFormatting-first serde path.
fn documents(sheet_data: &str) -> [(&'static str, String); 3] {
    let plain =
        format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{sheet_data}</sheetData></worksheet>"#);
    [
        ("direct", plain.clone()),
        ("xml 1.1", format!(r#"<?xml version="1.1"?>{plain}"#)),
        (
            "conditional formatting first",
            format!(
                r#"<worksheet xmlns="{MAIN}">{CF}<sheetData>{sheet_data}</sheetData></worksheet>"#
            ),
        ),
    ]
}

fn read(sheet: &str) -> sheetkit_core::error::Result<usize> {
    let workbook = Workbook::open_from_buffer(&package(sheet))?;
    Ok(workbook.get_rows("Sheet1")?.len())
}

fn check(name: &str, sheet_data: &str, reads: bool) {
    for (path, sheet) in documents(sheet_data) {
        let outcome = read(&sheet);
        if reads {
            assert!(outcome.is_ok(), "{name} on {path}: {outcome:?}");
        } else {
            let message = outcome.expect_err(name).to_string();
            assert!(
                message.contains(&format!(
                    "deserializer buffered {LIMIT} events, limit exceeded"
                )),
                "{name} on {path}: {message}"
            );
        }
    }
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_reader_event_limit_matrix() {
    heavy::require_heavy();
    for (count, reads) in [(LIMIT, true), (LIMIT + 1, false)] {
        let aside = set_aside(count);
        check(
            "sheetData level",
            &format!(r#"<row r="1"/>{aside}<row r="2"/>"#),
            reads,
        );
        check(
            "row level",
            &format!(r#"<row r="1"><c r="A1"/>{aside}<c r="B1"/></row>"#),
            reads,
        );
        for outer in [2, count - 2] {
            check(
                "both levels",
                &format!(
                    r#"<row r="1"/>{}<row r="2"><c r="A2"/>{}</row>"#,
                    set_aside(outer),
                    set_aside(count - outer)
                ),
                reads,
            );
        }
        // Inline string with room: the levels hold LIMIT - 2, the cell 2 or 3.
        check(
            "inline string with room",
            &format!(
                r#"<row r="1"/>{}<row r="2"><c r="A2"/><c r="B2" t="inlineStr"><is><r><t>x</t></r>{}</is></c></row>"#,
                set_aside(LIMIT - 2),
                set_aside(count - (LIMIT - 2))
            ),
            reads,
        );
    }
    let full = set_aside(LIMIT);
    check(
        "inline string without room, pushing",
        &format!(
            r#"<row r="1"/>{full}<row r="2"><c r="B2" t="inlineStr"><is><r><t>x</t></r><u/></is></c></row>"#
        ),
        false,
    );
    check(
        "inline string without room, quiet",
        &format!(
            r#"<row r="1"/>{full}<row r="2"><c r="B2" t="inlineStr"><is><r><t>x</t></r></is></c></row>"#
        ),
        true,
    );
    for (count, reads) in [(LIMIT, true), (LIMIT + 1, false)] {
        let sheet = format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"/></sheetData>{CF}{}</worksheet>"#,
            set_aside(count)
        );
        assert_eq!(
            read(&sheet).is_ok(),
            reads,
            "rest of the worksheet, {count} events"
        );
    }
    // conditionalFormatting before a sheetData of more than LIMIT events, none
    // of them set aside, reads on both serde paths.
    let rows: String = (1..=500_000u32)
        .map(|row| format!(r#"<row r="{row}"><c r="A{row}"/><c r="B{row}"/><c r="C{row}"/></row>"#))
        .collect();
    for (path, sheet) in [
        (
            "xml 1.0",
            format!(r#"<worksheet xmlns="{MAIN}">{CF}<sheetData>{rows}</sheetData></worksheet>"#),
        ),
        (
            "xml 1.1",
            format!(
                r#"<?xml version="1.1"?><worksheet xmlns="{MAIN}">{CF}<sheetData>{rows}</sheetData></worksheet>"#
            ),
        ),
    ] {
        assert_eq!(read(&sheet).unwrap(), 500_000, "{path}");
    }
}
