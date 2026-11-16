//! Auxiliary parts that cannot be decoded or parsed must not disappear:
//! the feature getter reports a typed error, the outcome is the same in
//! every read mode, and save writes the original bytes back unchanged.

use sheetkit_core::comment::CommentConfig;
use sheetkit_core::error::Error;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;

fn modes() -> [(&'static str, OpenOptions); 3] {
    [
        ("lazy", OpenOptions::new().read_mode(ReadMode::Lazy)),
        ("eager", OpenOptions::new().read_mode(ReadMode::Eager)),
        (
            "eager-load",
            OpenOptions::new()
                .read_mode(ReadMode::Eager)
                .aux_parts(AuxParts::EagerLoad),
        ),
    ]
}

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

fn rezip(parts: &[(String, Vec<u8>)]) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in parts {
        writer
            .start_file(name, SimpleFileOptions::default())
            .unwrap();
        writer.write_all(bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

fn part_bytes(buffer: &[u8], name: &str) -> Option<Vec<u8>> {
    parts(buffer)
        .into_iter()
        .find(|(part_name, _)| part_name == name)
        .map(|(_, bytes)| bytes)
}

/// Replace one part and return the new package and the replacement bytes.
fn rewrite_part(
    buffer: &[u8],
    name: &str,
    rewrite: impl Fn(&str) -> Vec<u8>,
) -> (Vec<u8>, Vec<u8>) {
    let mut parts = parts(buffer);
    let part = parts
        .iter_mut()
        .find(|(part_name, _)| part_name == name)
        .unwrap();
    part.1 = rewrite(std::str::from_utf8(&part.1).unwrap());
    let replacement = part.1.clone();
    (rezip(&parts), replacement)
}

/// A workbook with a note, a table, a threaded comment, and a title.
fn base_workbook() -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Visible note".to_string(),
        },
    )
    .unwrap();
    wb.set_cell_value("Sheet1", "C1", "Name").unwrap();
    wb.set_cell_value("Sheet1", "D1", "Amount").unwrap();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "Ledger".to_string(),
            display_name: "Ledger".to_string(),
            range: "C1:D3".to_string(),
            columns: vec![
                TableColumn {
                    name: "Name".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Amount".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.add_threaded_comment(
        "Sheet1",
        "F1",
        &ThreadedCommentInput {
            author: "Bob".to_string(),
            text: "Visible thread".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    let mut props = wb.get_doc_props();
    props.title = Some("Quarterly".to_string());
    wb.set_doc_props(props);
    wb.save_to_buffer().unwrap()
}

fn part_name(buffer: &[u8], prefix: &str) -> String {
    parts(buffer)
        .into_iter()
        .map(|(name, _)| name)
        .find(|name| name.starts_with(prefix) && name.ends_with(".xml"))
        .unwrap()
}

/// Well-formed UTF-16LE with a byte order mark.
fn utf16le(xml: &str, _marker: &str) -> Vec<u8> {
    let xml = xml.replacen("encoding=\"UTF-8\"", "encoding=\"UTF-16\"", 1);
    let mut out = vec![0xFF, 0xFE];
    for unit in xml.encode_utf16() {
        out.extend_from_slice(&unit.to_le_bytes());
    }
    out
}

/// An undeclared entity reference inside the visible text.
fn undeclared_entity(xml: &str, marker: &str) -> Vec<u8> {
    let out = xml.replacen(marker, &format!("{marker}&foo;"), 1);
    assert_ne!(out, xml);
    out.into_bytes()
}

/// Two bytes that are not valid UTF-8 inside the visible text.
fn invalid_utf8(xml: &str, marker: &str) -> Vec<u8> {
    let at = xml.find(marker).unwrap();
    let mut out = xml.as_bytes()[..at].to_vec();
    out.extend_from_slice(&[0xFF, 0xFE]);
    out.extend_from_slice(&xml.as_bytes()[at..]);
    out
}

type Transform = fn(&str, &str) -> Vec<u8>;

const TRANSFORMS: [(&str, Transform); 3] = [
    ("utf16le", utf16le),
    ("undeclared_entity", undeclared_entity),
    ("invalid_utf8", invalid_utf8),
];

/// Run `touch` on every mode and transform, then check that the part was
/// reported and written back byte for byte.
fn check_part(prefix: &str, marker: &str, touch: impl Fn(&mut Workbook, &str) -> Vec<String>) {
    let base = base_workbook();
    let name = part_name(&base, prefix);
    for (label, transform) in TRANSFORMS {
        let (hostile, replacement) = rewrite_part(&base, &name, |xml| transform(xml, marker));
        for (mode, options) in modes() {
            let context = format!("{name} {label} {mode}");
            let mut wb = Workbook::open_from_buffer_with_options(&hostile, &options)
                .unwrap_or_else(|error| panic!("{context}: open failed: {error}"));
            let failures = touch(&mut wb, &name);
            assert!(failures.is_empty(), "{context}: {failures:#?}");
            let saved = wb.save_to_buffer().unwrap();
            assert_eq!(
                part_bytes(&saved, &name).as_deref(),
                Some(replacement.as_slice()),
                "{context}: part must be written back unchanged"
            );
        }
    }
}

fn expect_error<T: std::fmt::Debug>(
    result: Result<T, Error>,
    part: &str,
    what: &str,
    failures: &mut Vec<String>,
) {
    match result {
        Err(Error::XmlDeserialize(message)) if message.contains(part) => {}
        other => failures.push(format!(
            "{what}: expected a typed XML error naming {part}, got {other:?}"
        )),
    }
}

#[test]
fn unparseable_comments_part_is_reported_and_preserved() {
    check_part("xl/comments", "Visible", |wb, part| {
        let mut failures = Vec::new();
        expect_error(
            wb.get_comments("Sheet1"),
            part,
            "get_comments",
            &mut failures,
        );
        let added = wb.add_comment(
            "Sheet1",
            &CommentConfig {
                cell: "B2".to_string(),
                author: "Carol".to_string(),
                text: "new".to_string(),
            },
        );
        expect_error(added, part, "add_comment", &mut failures);
        expect_error(
            wb.get_comments("Sheet1"),
            part,
            "get_comments again",
            &mut failures,
        );
        failures
    });
}

#[test]
fn unparseable_table_part_is_reported_and_preserved() {
    check_part("xl/tables/", "Amount", |wb, part| {
        let mut failures = Vec::new();
        expect_error(wb.get_tables("Sheet1"), part, "get_tables", &mut failures);
        expect_error(
            wb.delete_table("Sheet1", "Ledger"),
            part,
            "delete_table",
            &mut failures,
        );
        failures
    });
}

#[test]
fn unparseable_threaded_comments_part_is_reported_and_preserved() {
    check_part("xl/threadedComments/", "Visible", |wb, part| {
        let mut failures = Vec::new();
        expect_error(
            wb.get_threaded_comments("Sheet1"),
            part,
            "get_threaded_comments",
            &mut failures,
        );
        let added = wb.add_threaded_comment(
            "Sheet1",
            "G1",
            &ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "reply".to_string(),
                parent_id: None,
            },
        );
        expect_error(added, part, "add_threaded_comment", &mut failures);
        failures
    });
}

#[test]
fn unparseable_person_list_is_reported_and_preserved() {
    check_part("xl/persons/", "Bob", |wb, part| {
        let mut failures = Vec::new();
        expect_error(
            wb.get_threaded_comments("Sheet1"),
            part,
            "get_threaded_comments",
            &mut failures,
        );
        failures
    });
}

#[test]
fn invalid_utf8_doc_props_decode_the_same_in_every_mode() {
    let base = base_workbook();
    let (hostile, replacement) = rewrite_part(&base, "docProps/core.xml", |xml| {
        let at = xml.find("Quarterly").unwrap();
        let mut out = xml.as_bytes()[..at].to_vec();
        out.extend_from_slice(&[0xFF, 0xFE]);
        out.extend_from_slice(&xml.as_bytes()[at..]);
        out
    });
    for (mode, options) in modes() {
        let wb = Workbook::open_from_buffer_with_options(&hostile, &options).unwrap();
        let title = wb.get_doc_props().title;
        assert_eq!(title, None, "{mode}: strict decoding must not invent text");
        let saved = wb.save_to_buffer().unwrap();
        assert_eq!(
            part_bytes(&saved, "docProps/core.xml").as_deref(),
            Some(replacement.as_slice())
        );
    }
}

#[test]
fn well_formed_utf8_parts_with_bom_still_parse() {
    let base = base_workbook();
    let name = part_name(&base, "xl/comments");
    let (with_bom, _) = rewrite_part(&base, &name, |xml| {
        let mut out = vec![0xEF, 0xBB, 0xBF];
        out.extend_from_slice(xml.as_bytes());
        out
    });
    for (mode, options) in modes() {
        let mut wb = Workbook::open_from_buffer_with_options(&with_bom, &options).unwrap();
        let comments = wb.get_comments("Sheet1").unwrap();
        assert!(
            comments.iter().any(|c| c.text == "Visible note"),
            "{mode}: {comments:?}"
        );
    }
}
