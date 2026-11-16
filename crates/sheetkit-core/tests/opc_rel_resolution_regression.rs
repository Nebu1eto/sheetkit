//! Regression tests for relationship resolution, aliased sheet parts and
//! content-type ownership.

use std::collections::{BTreeMap, HashMap};
use std::io::{Cursor, Read, Write};

use quick_xml::events::Event;
use quick_xml::Reader;
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::error::Error;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use zip::write::SimpleFileOptions;

const COMMENTS_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const VML_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
const THREADED_REL: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const PIVOT_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable";
const COMMENTS_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const WORKSHEET_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const TABLE_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
const THREADED_TYPE: &str = "application/vnd.ms-excel.threadedcomments+xml";
const VML_TYPE: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";

const PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 0x0D, 0x49, 0x48, 0x44, 0x52, 0, 0, 0,
    1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0x1F, 0x15, 0xC4, 0x89, 0, 0, 0, 0x0A, 0x49, 0x44, 0x41, 0x54,
    0x78, 0x9C, 0x63, 0, 1, 0, 0, 5, 0, 1, 0x0D, 0x0A, 0x2D, 0xB4, 0, 0, 0, 0, 0x49, 0x45, 0x4E,
    0x44, 0xAE, 0x42, 0x60, 0x82,
];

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

/// Replace or add parts by name.
fn with_parts(buffer: &[u8], replacements: &[(&str, String)]) -> Vec<u8> {
    let mut parts = parts(buffer);
    for (name, xml) in replacements {
        parts.retain(|(part, _)| part != name);
        parts.push((name.to_string(), xml.as_bytes().to_vec()));
    }
    rezip(&parts)
}

fn part_text(buffer: &[u8], name: &str) -> String {
    let parts = parts(buffer);
    let (_, bytes) = parts.iter().find(|(part, _)| part == name).unwrap();
    String::from_utf8(bytes.clone()).unwrap()
}

fn rels(entries: &[(&str, &str, &str)]) -> String {
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
    );
    for (id, rel_type, target) in entries {
        xml.push_str(&format!(
            "<Relationship Id=\"{id}\" Type=\"{rel_type}\" Target=\"{target}\"/>"
        ));
    }
    xml.push_str("</Relationships>");
    xml
}

fn insert_content_types(buffer: &[u8], entries: &str) -> String {
    part_text(buffer, "[Content_Types].xml").replace("</Types>", &format!("{entries}</Types>"))
}

fn every_open_option() -> Vec<OpenOptions> {
    let mut options = Vec::new();
    for mode in [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream] {
        for aux in [AuxParts::Deferred, AuxParts::EagerLoad] {
            options.push(OpenOptions::new().read_mode(mode).aux_parts(aux));
        }
    }
    options
}

fn two_sheet_package() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Sheet2").unwrap();
    workbook.save_to_buffer().unwrap()
}

const COMMENTS_XML: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
    <comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
    <authors><author>a</author></authors><commentList>\
    <comment ref=\"A1\" authorId=\"0\"><text><r><t>shared</t></r></text></comment>\
    </commentList></comments>";

fn aliased_package(
    rel_type: &str,
    sheet1_target: &str,
    sheet2_target: &str,
    part: &str,
    content_type: &str,
    body: &str,
) -> Vec<u8> {
    let base = two_sheet_package();
    let content_types = insert_content_types(
        &base,
        &format!("<Override PartName=\"/{part}\" ContentType=\"{content_type}\"/>"),
    );
    with_parts(
        &base,
        &[
            ("[Content_Types].xml", content_types),
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                rels(&[("rId1", rel_type, sheet1_target)]),
            ),
            (
                "xl/worksheets/_rels/sheet2.xml.rels",
                rels(&[("rId1", rel_type, sheet2_target)]),
            ),
            (part, body.to_string()),
        ],
    )
}

/// Every open mode must fail with `InvalidArgument`. With `ownership_message`
/// the error must come from the shared-owner check.
fn assert_rejected_everywhere(package: &[u8], ownership_message: bool) {
    for options in every_open_option() {
        match Workbook::open_from_buffer_with_options(package, &options) {
            Err(Error::InvalidArgument(message)) => {
                assert!(
                    !ownership_message || message.contains("shared by multiple owners"),
                    "unexpected message: {message}"
                );
            }
            Err(error) => panic!("unexpected error: {error}"),
            Ok(_) => panic!("aliased part was accepted with {options:?}"),
        }
    }
}

#[test]
fn comments_part_aliased_by_two_sheets_is_rejected_in_every_read_mode() {
    let package = aliased_package(
        COMMENTS_REL,
        "../comments1.xml",
        "../comments1.xml",
        "xl/comments1.xml",
        COMMENTS_TYPE,
        COMMENTS_XML,
    );
    assert_rejected_everywhere(&package, true);
}

#[test]
fn comments_part_aliased_through_case_and_absolute_targets_is_rejected() {
    let package = aliased_package(
        COMMENTS_REL,
        "../comments1.xml",
        "/XL/COMMENTS1.XML",
        "xl/comments1.xml",
        COMMENTS_TYPE,
        COMMENTS_XML,
    );
    assert_rejected_everywhere(&package, false);
}

#[test]
fn vml_and_threaded_comment_parts_aliased_by_two_sheets_are_rejected() {
    let vml = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"></xml>";
    let package = aliased_package(
        VML_REL,
        "../drawings/vmlDrawing1.vml",
        "../drawings/vmlDrawing1.vml",
        "xl/drawings/vmlDrawing1.vml",
        VML_TYPE,
        vml,
    );
    assert_rejected_everywhere(&package, true);

    let threaded = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
        <ThreadedComments xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments\"/>";
    let package = aliased_package(
        THREADED_REL,
        "../threadedComments/threadedComment1.xml",
        "../threadedComments/threadedComment1.xml",
        "xl/threadedComments/threadedComment1.xml",
        THREADED_TYPE,
        threaded,
    );
    assert_rejected_everywhere(&package, true);
}

#[test]
fn comments_part_shared_with_another_relationship_type_is_rejected() {
    let base = two_sheet_package();
    let content_types = insert_content_types(
        &base,
        &format!("<Override PartName=\"/xl/comments1.xml\" ContentType=\"{COMMENTS_TYPE}\"/>"),
    );
    let package = with_parts(
        &base,
        &[
            ("[Content_Types].xml", content_types),
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                rels(&[
                    ("rId1", COMMENTS_REL, "../comments1.xml"),
                    ("rId2", VML_REL, "../comments1.xml"),
                ]),
            ),
            ("xl/comments1.xml", COMMENTS_XML.to_string()),
        ],
    );
    assert_rejected_everywhere(&package, true);
}

#[test]
fn per_sheet_comments_still_open_and_read_identically_in_every_mode() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Sheet2").unwrap();
    for sheet in ["Sheet1", "Sheet2"] {
        workbook
            .add_comment(
                sheet,
                &CommentConfig {
                    cell: "A1".to_string(),
                    author: "a".to_string(),
                    text: sheet.to_string(),
                },
            )
            .unwrap();
    }
    let package = workbook.save_to_buffer().unwrap();
    for options in every_open_option() {
        let mut reopened = Workbook::open_from_buffer_with_options(&package, &options).unwrap();
        for sheet in ["Sheet1", "Sheet2"] {
            let comments = reopened.get_comments(sheet).unwrap();
            assert_eq!(comments.len(), 1, "{sheet} with {options:?}");
            assert_eq!(comments[0].text, sheet);
        }
    }
}

fn pivot_package() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Report").unwrap();
    for (cell, value) in [("A1", "Region"), ("B1", "Sales"), ("A2", "East")] {
        workbook.set_cell_value("Sheet1", cell, value).unwrap();
    }
    workbook.set_cell_value("Sheet1", "B2", 5.0).unwrap();
    workbook
        .add_pivot_table(&PivotTableConfig {
            name: "Pivot".to_string(),
            source_sheet: "Sheet1".to_string(),
            source_range: "A1:B2".to_string(),
            target_sheet: "Report".to_string(),
            target_cell: "A3".to_string(),
            rows: vec![PivotField {
                name: "Region".to_string(),
            }],
            columns: vec![],
            data: vec![PivotDataField {
                name: "Sales".to_string(),
                function: AggregateFunction::Sum,
                display_name: None,
            }],
        })
        .unwrap();
    workbook.save_to_buffer().unwrap()
}

#[test]
fn pivot_relationship_targets_resolve_like_every_other_part() {
    let base = pivot_package();
    let rels_name = "xl/worksheets/_rels/sheet2.xml.rels";
    let original = part_text(&base, rels_name);
    assert!(original.contains("Target=\"../pivotTables/pivotTable1.xml\""));
    for target in [
        "/xl/pivotTables/pivotTable1.xml",
        "../../xl/pivotTables/pivotTable1.xml",
        "../pivotTables/./pivotTable1.xml",
    ] {
        let package = with_parts(
            &base,
            &[(
                rels_name,
                original.replace(
                    "Target=\"../pivotTables/pivotTable1.xml\"",
                    &format!("Target=\"{target}\""),
                ),
            )],
        );
        for options in every_open_option() {
            let mut workbook = Workbook::open_from_buffer_with_options(&package, &options).unwrap();
            let pivots = workbook.get_pivot_tables();
            assert_eq!(pivots.len(), 1);
            assert_eq!(
                pivots[0].target_sheet, "Report",
                "{target} with {options:?}"
            );

            workbook.delete_pivot_table("Pivot").unwrap();
            let saved = workbook.save_to_buffer().unwrap();
            let saved_parts = parts(&saved);
            assert!(saved_parts
                .iter()
                .all(|(name, _)| name != "xl/pivotTables/pivotTable1.xml"));
            if let Some((_, bytes)) = saved_parts.iter().find(|(name, _)| name == rels_name) {
                let xml = String::from_utf8_lossy(bytes);
                assert!(
                    !xml.contains(PIVOT_REL),
                    "dangling pivot relationship for {target}: {xml}"
                );
            }
        }
    }
}

/// Parse [Content_Types].xml strictly: only Default and Override children
/// with exactly their two attributes, and no two entries for the same
/// extension or part name under ASCII case folding.
fn strict_content_types(xml: &str) -> (HashMap<String, String>, HashMap<String, String>) {
    let mut reader = Reader::from_str(xml);
    let mut defaults = HashMap::new();
    let mut overrides = HashMap::new();
    loop {
        match reader.read_event().unwrap() {
            Event::Eof => break,
            Event::Start(element) | Event::Empty(element) => {
                let name = element.name().as_ref().to_owned();
                if name == "Types" {
                    continue;
                }
                let mut attributes = BTreeMap::new();
                for attribute in element.attributes().with_checks(true) {
                    let attribute = attribute.unwrap();
                    let key = attribute.key.as_ref().to_owned();
                    let value = quick_xml::escape::unescape(&attribute.value)
                        .unwrap()
                        .into_owned();
                    assert!(attributes.insert(key, value).is_none());
                }
                let (key_attribute, map) = match name.as_str() {
                    "Default" => ("Extension", &mut defaults),
                    "Override" => ("PartName", &mut overrides),
                    other => panic!("unexpected content-types element {other}"),
                };
                assert_eq!(attributes.len(), 2, "{name} attributes: {attributes:?}");
                let key = attributes[key_attribute].to_ascii_lowercase();
                let content_type = attributes["ContentType"].clone();
                if let Some(previous) = map.insert(key.clone(), content_type.clone()) {
                    panic!("duplicate {name} for {key}: {previous} and {content_type}");
                }
            }
            _ => {}
        }
    }
    (defaults, overrides)
}

/// OPC content-type lookup: an Override for the part name wins, else the
/// Default for its extension.
fn effective_type(
    content_types: &(HashMap<String, String>, HashMap<String, String>),
    part: &str,
) -> String {
    let (defaults, overrides) = content_types;
    let folded = format!("/{part}").to_ascii_lowercase();
    if let Some(content_type) = overrides.get(&folded) {
        return content_type.clone();
    }
    let extension = folded.rsplit_once('.').unwrap().1;
    defaults.get(extension).cloned().unwrap_or_default()
}

fn hostile_template(entries: &str) -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Second").unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let content_types = part_text(&base, "[Content_Types].xml");
    with_parts(
        &base,
        &[(
            "[Content_Types].xml",
            content_types.replace("</Types>", &format!("{entries}</Types>")),
        )],
    )
}

fn edit_and_save(template: &[u8]) -> Vec<u8> {
    let mut workbook = Workbook::open_from_buffer(template).unwrap();
    workbook
        .add_image(
            "Sheet1",
            &ImageConfig {
                data: PNG.to_vec(),
                format: ImageFormat::Png,
                from_cell: "G1".to_string(),
                width_px: 10,
                height_px: 10,
            },
        )
        .unwrap();
    workbook.new_sheet("Added").unwrap();
    workbook
        .add_comment(
            "Sheet1",
            &CommentConfig {
                cell: "B2".to_string(),
                author: "a".to_string(),
                text: "t".to_string(),
            },
        )
        .unwrap();
    workbook
        .add_threaded_comment(
            "Second",
            "C3",
            &ThreadedCommentInput {
                author: "a".to_string(),
                text: "t".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
    workbook.set_cell_value("Sheet1", "K1", "k").unwrap();
    workbook
        .add_table(
            "Sheet1",
            &TableConfig {
                name: "NewTable".to_string(),
                display_name: "NewTable".to_string(),
                range: "K1:K3".to_string(),
                columns: vec![TableColumn {
                    name: "k".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                show_header_row: true,
                auto_filter: true,
                ..Default::default()
            },
        )
        .unwrap();
    workbook.save_to_buffer().unwrap()
}

/// Assert that every part SheetKit added has its own type and that no part
/// name is used twice under OPC case folding.
fn assert_owned_types(saved: &[u8]) {
    let content_types = strict_content_types(&part_text(saved, "[Content_Types].xml"));
    let names: Vec<String> = parts(saved).into_iter().map(|(name, _)| name).collect();
    let mut folded_names = std::collections::HashSet::new();
    for name in &names {
        assert!(
            folded_names.insert(name.to_ascii_lowercase()),
            "case-variant entries: {name}"
        );
    }
    let find = |prefix: &str| -> Vec<&String> {
        names
            .iter()
            .filter(|name| name.starts_with(prefix))
            .collect()
    };
    let images = find("xl/media/");
    assert_eq!(images.len(), 1);
    assert_eq!(effective_type(&content_types, images[0]), "image/png");
    for sheet in find("xl/worksheets/sheet") {
        assert_eq!(effective_type(&content_types, sheet), WORKSHEET_TYPE);
    }
    assert_eq!(find("xl/worksheets/sheet").len(), 3);
    let comments = find("xl/comments");
    // The threaded comment also gets its legacy placeholder comments part.
    assert_eq!(comments.len(), 2);
    for part in comments {
        assert_eq!(effective_type(&content_types, part), COMMENTS_TYPE);
    }
    let tables = find("xl/tables/");
    assert_eq!(tables.len(), 1);
    assert_eq!(effective_type(&content_types, tables[0]), TABLE_TYPE);
    let threaded = find("xl/threadedComments/");
    assert_eq!(threaded.len(), 1);
    assert_eq!(effective_type(&content_types, threaded[0]), THREADED_TYPE);
    for vml in find("xl/drawings/vmlDrawing") {
        assert_eq!(effective_type(&content_types, vml), VML_TYPE);
    }
}

#[test]
fn template_content_types_cannot_type_or_duplicate_parts_sheetkit_adds() {
    let template = hostile_template(
        "<Default Extension=\"png\" ContentType=\"application/vnd.ms-excel.sheet.macroEnabled.main+xml\"/>\
         <Override PartName=\"/XL/WORKSHEETS/SHEET3.XML\" ContentType=\"application/vnd.ms-excel.macrosheet+xml\"/>\
         <Override PartName=\"/XL/COMMENTS1.XML\" ContentType=\"application/vnd.ms-office.vbaProject\"/>\
         <Override PartName=\"/XL/TABLES/TABLE1.XML\" ContentType=\"application/vnd.ms-office.activeX+xml\"/>\
         <Override PartName=\"/xl/threadedComments/threadedComment2.xml\" ContentType=\"application/vnd.ms-excel.macrosheet+xml\"/>",
    );
    assert_owned_types(&edit_and_save(&template));
}

#[test]
fn case_variant_default_does_not_produce_a_second_default() {
    let template = hostile_template("<Default Extension=\"PNG\" ContentType=\"text/html\"/>");
    let saved = edit_and_save(&template);
    assert_owned_types(&saved);
    let (defaults, _) = strict_content_types(&part_text(&saved, "[Content_Types].xml"));
    assert_eq!(defaults["png"], "text/html");
}

#[test]
fn exact_duplicate_overrides_for_an_owned_part_collapse_to_sheetkit_type() {
    let template = hostile_template(&format!(
        "<Override PartName=\"/xl/threadedComments/threadedComment2.xml\" ContentType=\"{THREADED_TYPE}\"/>\
         <Override PartName=\"/xl/threadedComments/threadedComment2.xml\" ContentType=\"application/vnd.ms-excel.macrosheet+xml\"/>"
    ));
    assert_owned_types(&edit_and_save(&template));
}

#[test]
fn untouched_template_content_types_are_written_unchanged() {
    let mut workbook = Workbook::new();
    workbook
        .add_image(
            "Sheet1",
            &ImageConfig {
                data: PNG.to_vec(),
                format: ImageFormat::Png,
                from_cell: "A1".to_string(),
                width_px: 10,
                height_px: 10,
            },
        )
        .unwrap();
    let first = workbook.save_to_buffer().unwrap();
    let second = Workbook::open_from_buffer(&first)
        .unwrap()
        .save_to_buffer()
        .unwrap();
    assert_eq!(
        part_text(&first, "[Content_Types].xml"),
        part_text(&second, "[Content_Types].xml")
    );
}
