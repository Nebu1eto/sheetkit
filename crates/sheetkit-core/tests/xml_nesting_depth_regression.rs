//! Regression tests for deep and namespace-heavy XML nesting in table parts,
//! worksheets with table relationships, and their readers.

use std::io::{Cursor, Read, Write};
use std::time::{Duration, Instant};

use sheetkit_core::error::Error;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

const TABLE_PATH: &str = "xl/tables/table1.xml";
const SHEET_PATH: &str = "xl/worksheets/sheet1.xml";

fn read_part(package: &[u8], path: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(package)).unwrap();
    let mut part = archive.by_name(path).unwrap();
    let mut xml = String::new();
    part.read_to_string(&mut xml).unwrap();
    xml
}

fn replace_part(package: &[u8], path: &str, data: &str) -> Vec<u8> {
    let mut archive = ZipArchive::new(Cursor::new(package)).unwrap();
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        writer.start_file(name.as_str(), options).unwrap();
        if name == path {
            writer.write_all(data.as_bytes()).unwrap();
        } else {
            writer.write_all(&bytes).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}

/// A workbook with one table `T` over `A1:B3` on Sheet1.
fn table_package() -> Vec<u8> {
    let mut wb = Workbook::new();
    for (cell, value) in [("A1", "Name"), ("B1", "Value"), ("A2", "a"), ("B2", "b")] {
        wb.set_cell_value("Sheet1", cell, value).unwrap();
    }
    let column = |name: &str| TableColumn {
        name: name.to_string(),
        totals_row_function: None,
        totals_row_label: None,
    };
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "T".to_string(),
            display_name: "T".to_string(),
            range: "A1:B3".to_string(),
            columns: vec![column("Name"), column("Value")],
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.save_to_buffer().unwrap()
}

/// Insert `content` into the table part right before `</table>`.
fn with_table_content(content: &str) -> Vec<u8> {
    let package = table_package();
    let xml = read_part(&package, TABLE_PATH);
    let xml = xml.replace("</table>", &format!("{content}</table>"));
    replace_part(&package, TABLE_PATH, &xml)
}

/// An `extLst` whose innermost element sits `depth` levels deep (root = 1).
fn ext_nesting(depth: usize) -> String {
    let chain = depth - 3;
    format!(
        r#"<extLst><ext uri="{{00000000-0000-0000-0000-000000000000}}">{}{}</ext></extLst>"#,
        "<a>".repeat(chain),
        "</a>".repeat(chain)
    )
}

#[test]
fn deep_table_extension_fails_edits_without_aborting() {
    let package = with_table_content(&ext_nesting(20_000));

    let mut wb = Workbook::open_from_buffer(&package).unwrap();
    let error = wb.insert_rows("Sheet1", 2, 1).unwrap_err();
    assert!(matches!(error, Error::XmlDeserialize(_)), "{error}");

    let mut wb = Workbook::open_from_buffer(&package).unwrap();
    assert!(wb.copy_sheet("Sheet1", "Copy").is_err());

    let eager = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    Workbook::open_from_buffer_with_options(&package, &eager).unwrap();
}

#[test]
fn table_extension_at_depth_cap_survives_edit_and_save() {
    let package = with_table_content(&ext_nesting(128));
    let mut wb = Workbook::open_from_buffer(&package).unwrap();
    wb.insert_rows("Sheet1", 1, 1).unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let table = read_part(&saved, TABLE_PATH);
    assert!(table.contains(r#"ref="A2:B4""#), "{table}");
    assert_eq!(
        table.matches("<a>").count() + table.matches("<a/>").count(),
        125
    );

    let package = with_table_content(&ext_nesting(129));
    let mut wb = Workbook::open_from_buffer(&package).unwrap();
    assert!(matches!(
        wb.insert_rows("Sheet1", 1, 1),
        Err(Error::XmlDeserialize(_))
    ));
}

#[test]
fn deep_unknown_table_nesting_is_rejected() {
    let depth = 200_000;
    let package = with_table_content(&format!("{}{}", "<u>".repeat(depth), "</u>".repeat(depth)));
    let mut wb = Workbook::open_from_buffer(&package).unwrap();
    let error = wb.insert_rows("Sheet1", 2, 1).unwrap_err();
    assert!(matches!(error, Error::XmlDeserialize(_)), "{error}");
}

/// Insert `content` right after the worksheet root start tag of Sheet1.
fn with_sheet_prefix(package: &[u8], content: &str) -> Vec<u8> {
    let xml = read_part(package, SHEET_PATH);
    let root = xml.find("<worksheet").unwrap();
    let end = root + xml[root..].find('>').unwrap() + 1;
    let xml = format!("{}{content}{}", &xml[..end], &xml[end..]);
    replace_part(package, SHEET_PATH, &xml)
}

#[test]
fn namespace_declarations_do_not_slow_table_part_validation() {
    let package = table_package();
    assert!(read_part(&package, SHEET_PATH).contains("<tableParts"));
    let levels = 100_000;
    let deep = with_sheet_prefix(
        &package,
        &format!(
            "{}{}{}",
            r#"<p:x xmlns:p="urn:p">"#.repeat(levels),
            "<a/>".repeat(levels),
            "</p:x>".repeat(levels)
        ),
    );
    let declarations: String = (0..20_000)
        .map(|i| format!(r#" xmlns:p{i}="urn:p""#))
        .collect();
    let wide = with_sheet_prefix(
        &package,
        &format!(
            r#"<w:x xmlns:w="urn:w"{declarations}>{}</w:x>"#,
            "<a/>".repeat(100_000)
        ),
    );
    let control = with_sheet_prefix(
        &package,
        &format!(
            "{}{}{}",
            "<x>".repeat(levels),
            "<a/>".repeat(levels),
            "</x>".repeat(levels)
        ),
    );
    let timed = |package: &[u8]| {
        let started = Instant::now();
        let wb = Workbook::open_from_buffer(package).unwrap();
        assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 1);
        started.elapsed()
    };
    let control_time = timed(&control);
    let bound = control_time * 20 + Duration::from_secs(2);
    for (name, package) in [("deep", deep), ("wide", wide)] {
        let elapsed = timed(&package);
        assert!(
            elapsed < bound,
            "{name}: {elapsed:?} exceeds {bound:?} (control {control_time:?})"
        );
    }
}
