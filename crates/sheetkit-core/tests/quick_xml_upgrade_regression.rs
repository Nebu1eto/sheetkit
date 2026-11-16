//! Regression tests for the quick-xml 0.42 upgrade and for the entity,
//! character-reference, CDATA, and DOCTYPE behavior that the port must keep.

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::{OpenOptions, Workbook};
use std::io::{Cursor, Read, Write};
use std::time::{Duration, Instant};
use zip::write::SimpleFileOptions;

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
            .start_file(
                name,
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated),
            )
            .unwrap();
        writer.write_all(bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// A workbook with a shared string in A1, a number in B1, and a row 1.
fn base_workbook() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("Name".to_string()))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "B1", CellValue::Number(10.0))
        .unwrap();
    workbook.save_to_buffer().unwrap()
}

fn rewrite(buffer: &[u8], name: &str, rewrite: impl Fn(&str) -> String) -> Vec<u8> {
    let mut parts = parts(buffer);
    let part = parts
        .iter_mut()
        .find(|(part_name, _)| part_name == name)
        .unwrap_or_else(|| panic!("missing part {name}"));
    let text = String::from_utf8(part.1.clone()).unwrap();
    let rewritten = rewrite(&text);
    assert_ne!(rewritten, text, "rewrite of {name} changed nothing");
    part.1 = rewritten.into_bytes();
    rezip(&parts)
}

fn replace_once(text: &str, from: &str, to: &str) -> String {
    assert!(text.contains(from), "{from} not found in {text}");
    text.replacen(from, to, 1)
}

const SST: &str = "xl/sharedStrings.xml";
const SHEET: &str = "xl/worksheets/sheet1.xml";

fn attributes(count: usize) -> String {
    (0..count).map(|index| format!(" x{index}=\"\"")).collect()
}

fn stream_rows(workbook: &Workbook) -> sheetkit_core::error::Result<Vec<String>> {
    let mut reader = workbook.open_sheet_reader("Sheet1")?;
    let mut rows = Vec::new();
    loop {
        let batch = reader.next_batch(1000)?;
        if batch.is_empty() {
            return Ok(rows);
        }
        rows.extend(batch.into_iter().map(|row| format!("{:?}", row.cells)));
    }
}

/// quick-xml 0.36 compared each attribute name with
/// every earlier one, so one wide start tag cost quadratic CPU (about 29 s
/// per 200,000-attribute tag in a release build). 0.41+ is linear. The serde
/// path (workbook and SST roots) and the manual stream reader (row) are both
/// covered. The time bound is generous for linear parsing in a debug build;
/// the old code needs well over a minute here even in a release build.
#[test]
fn wide_start_tags_parse_in_linear_time() {
    const ATTRIBUTES: usize = 200_000;
    let wide = attributes(ATTRIBUTES);
    let base = base_workbook();
    let buffer = rewrite(&base, "xl/workbook.xml", |xml| {
        replace_once(xml, "<workbook ", &format!("<workbook{wide} "))
    });
    let buffer = rewrite(&buffer, SST, |xml| {
        replace_once(xml, "<sst ", &format!("<sst{wide} "))
    });
    let buffer = rewrite(&buffer, SHEET, |xml| {
        replace_once(xml, "<row r=\"1\"", &format!("<row{wide} r=\"1\""))
    });

    let start = Instant::now();
    let workbook = Workbook::open_from_buffer(&buffer).unwrap();
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Name".to_string())
    );
    assert_eq!(stream_rows(&workbook).unwrap().len(), 1);
    let elapsed = start.elapsed();
    assert!(
        elapsed < Duration::from_secs(30),
        "three {ATTRIBUTES}-attribute tags took {elapsed:?}"
    );
}

/// The duplicate-attribute check stays on after the algorithm change,
/// including above the size where 0.41+ switches to a hashed pre-filter.
#[test]
fn duplicate_attribute_is_still_rejected() {
    let base = base_workbook();
    let buffer = rewrite(&base, SST, |xml| {
        let wide = attributes(1_000);
        replace_once(xml, "<sst ", &format!("<sst{wide} x500=\"\" "))
    });
    let error = Workbook::open_from_buffer(&buffer)
        .err()
        .expect("open must fail")
        .to_string();
    assert!(error.contains("duplicated attribute"), "{error}");
}

/// With overlapped-lists, every sibling after the first list item
/// was buffered until the parent closed, without a bound (about 25 times the
/// part size in memory). The buffer now stops at 4,194,304 events: the
/// shared-string list below needs 4,200,000 and is rejected, which bounds
/// the transient memory regardless of part size. The compression-ratio
/// floor is raised so that the ZIP guard does not reject the repetitive
/// part first.
#[test]
fn skipped_sibling_buffer_is_bounded() {
    let base = base_workbook();
    let buffer = rewrite(&base, SST, |xml| {
        let siblings = "<x/>".repeat(2_100_000);
        replace_once(xml, "</si>", &format!("</si>{siblings}"))
    });
    let options = OpenOptions::new().compression_ratio_floor_bytes(64 << 20);
    let error = Workbook::open_from_buffer_with_options(&buffer, &options)
        .err()
        .expect("open must fail")
        .to_string();
    assert!(error.contains("events, limit exceeded"), "{error}");
}

/// Legitimate interleaving below the bound still parses: a worksheet whose
/// conditional formatting precedes Excel's maximum of 66,530 hyperlinks makes
/// the deserializer buffer every hyperlink while it looks for more
/// conditionalFormatting elements.
#[test]
fn interleaved_list_siblings_below_bound_still_parse() {
    const LINKS: usize = 66_530;
    let base = base_workbook();
    let buffer = rewrite(&base, SHEET, |xml| {
        let links: String = (1..=LINKS)
            .map(|row| format!("<hyperlink ref=\"C{row}\" location=\"Sheet1!A1\"/>"))
            .collect();
        replace_once(
            xml,
            "</sheetData>",
            &format!(
                "</sheetData><conditionalFormatting sqref=\"B1\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>1</formula></cfRule></conditionalFormatting><hyperlinks>{links}</hyperlinks>"
            ),
        )
    });
    let workbook = Workbook::open_from_buffer(&buffer).unwrap();
    assert_eq!(workbook.get_conditional_formats("Sheet1").unwrap().len(), 1);
    assert!(workbook
        .get_cell_hyperlink("Sheet1", "C66530")
        .unwrap()
        .is_some());
}

fn open_with_sst_text(t: &str) -> Workbook {
    let buffer = rewrite(&base_workbook(), SST, |xml| {
        replace_once(xml, "<t>Name</t>", t)
    });
    Workbook::open_from_buffer(&buffer).unwrap()
}

/// Predefined entities and character references are resolved, CDATA is
/// verbatim, and surrounding whitespace is kept when xml:space preserves it.
#[test]
fn shared_string_references_and_cdata_are_resolved() {
    for (t, expected) in [
        (
            "<t>N&amp;a&#109;e &lt;x&gt; &#x41;&quot;&apos;</t>",
            "N&ame <x> A\"'",
        ),
        ("<t>x <![CDATA[a<b]]> &amp; y</t>", "x a<b & y"),
        (
            "<t xml:space=\"preserve\">  lead &amp; trail  </t>",
            "  lead & trail  ",
        ),
        ("<t>a&#13;&#10;b</t>", "a\r\nb"),
    ] {
        let workbook = open_with_sst_text(t);
        assert_eq!(
            workbook.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String(expected.to_string()),
            "{t}"
        );
    }
}

/// Unknown entities, invalid character references, and entities declared in
/// an internal DTD subset are errors, as before; a DOCTYPE alone is ignored.
#[test]
fn unknown_entities_and_doctype_keep_their_outcome() {
    let base = base_workbook();
    for t in ["<t>a&nbsp;b</t>", "<t>a&#0;b</t>", "<t>a & b</t>"] {
        let buffer = rewrite(&base, SST, |xml| replace_once(xml, "<t>Name</t>", t));
        assert!(Workbook::open_from_buffer(&buffer).is_err(), "{t}");
    }
    let declared = rewrite(&base, SST, |xml| {
        let xml = replace_once(xml, "<sst ", "<!DOCTYPE sst [<!ENTITY e \"EXP\">]><sst ");
        replace_once(&xml, "<t>Name</t>", "<t>a&e;b</t>")
    });
    assert!(Workbook::open_from_buffer(&declared).is_err());
    let doctype = rewrite(&base, SST, |xml| {
        replace_once(xml, "<sst ", "<!DOCTYPE sst><sst ")
    });
    let workbook = Workbook::open_from_buffer(&doctype).unwrap();
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Name".to_string())
    );
}

/// The typed worksheet path and the manual stream reader agree on inline
/// strings with references, on padded numbers, and on line-end handling.
#[test]
fn worksheet_text_matches_between_typed_and_stream_readers() {
    let base = base_workbook();
    let buffer = rewrite(&base, SHEET, |xml| {
        let xml = replace_once(
            xml,
            "<c r=\"A1\" t=\"s\"><v>0</v></c>",
            "<c r=\"A1\" t=\"inlineStr\"><is><t xml:space=\"preserve\"> in &amp; line&#33; </t></is></c>",
        );
        let xml = replace_once(&xml, "<v>10</v>", "<v> 10 </v>");
        replace_once(
            &xml,
            "</row>",
            "<c r=\"C1\" t=\"str\"><f>\"x\"</f><v>x\r\ny&#13;z</v></c></row>",
        )
    });
    let workbook = Workbook::open_from_buffer(&buffer).unwrap();
    let typed = workbook.get_rows("Sheet1").unwrap();
    let expected = vec![
        (1, CellValue::String(" in & line! ".to_string())),
        (2, CellValue::Number(10.0)),
        (
            3,
            CellValue::Formula {
                expr: "\"x\"".to_string(),
                result: Some(Box::new(CellValue::String("x\ny\rz".to_string()))),
            },
        ),
    ];
    assert_eq!(typed, vec![(1, expected)]);

    let streamed = rewrite(&buffer, SHEET, |xml| {
        replace_once(xml, "<v> 10 </v>", "<v>10</v>")
    });
    let workbook = Workbook::open_from_buffer(&streamed).unwrap();
    let typed = workbook.get_rows("Sheet1").unwrap();
    let stream = stream_rows(&workbook).unwrap();
    assert_eq!(stream, vec![format!("{:?}", typed[0].1)]);
}
