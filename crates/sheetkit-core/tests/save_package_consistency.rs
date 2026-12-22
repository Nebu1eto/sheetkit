//! A saved package contains exactly the parts that its relationships and content
//! types describe, in a fixed order.

mod support;

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::doc_props::{CustomPropertyValue, DocProperties};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook, WorkbookFormat};
use support::package::{
    assert_package_consistent, content_type, part_text, parts, relationships, rezip,
};
use support::rich_fixture::{rich_workbook, DATA_SHEET, DRAWING_SHEET, NOTES_SHEET};

const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const OFFICE_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CORE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const VBA_RELATIONSHIP: &str = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
const SPREADSHEET_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const THEME: &str = "xl/theme/theme1.xml";
const CALC_CHAIN: &str = "xl/calcChain.xml";

type Parts = BTreeMap<String, Vec<u8>>;

/// Adds an XML part, with a content type override unless `content_type` is "".
fn add_part(parts: &mut Parts, path: &str, content_type: &str, xml: &str) {
    parts.insert(path.to_string(), xml.as_bytes().to_vec());
    if !content_type.is_empty() {
        insert_before(
            parts,
            "[Content_Types].xml",
            "</Types>",
            &format!("<Override PartName=\"/{path}\" ContentType=\"{content_type}\"/>"),
        );
    }
}

fn insert_before(parts: &mut Parts, path: &str, marker: &str, xml: &str) {
    let part = parts.get_mut(path).expect("part to edit");
    let text = std::str::from_utf8(part).expect("UTF-8 part");
    assert!(text.contains(marker), "{path} has no {marker}");
    *part = text
        .replacen(marker, &format!("{xml}{marker}"), 1)
        .into_bytes();
}

/// Adds a relationship to an existing relationship part.
fn relate(parts: &mut Parts, rels_path: &str, id: &str, rel_type: &str, target: &str) {
    let xml = format!("<Relationship Id=\"{id}\" Type=\"{rel_type}\" Target=\"{target}\"/>");
    insert_before(parts, rels_path, "</Relationships>", &xml);
}

fn relationship_list(entries: &[(&str, &str, &str)]) -> String {
    let entries: String = entries
        .iter()
        .map(|(id, kind, target)| {
            format!("<Relationship Id=\"{id}\" Type=\"{OFFICE_RELS}/{kind}\" Target=\"{target}\"/>")
        })
        .collect();
    format!(
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{entries}</Relationships>"
    )
}

/// A package with `count` empty sheets and no optional part: no theme, no
/// document properties and no shared strings.
fn plain_parts(count: usize) -> Parts {
    let mut parts = Parts::new();
    parts.insert(
        "[Content_Types].xml".to_string(),
        concat!(
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">",
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>",
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/>",
            "<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>",
            "</Types>",
        )
        .as_bytes()
        .to_vec(),
    );
    let mut sheets = String::new();
    let mut workbook_rels = relationship_list(&[("rId90", "styles", "styles.xml")]);
    for number in 1..=count {
        sheets.push_str(&format!(
            "<sheet name=\"Sheet{number}\" sheetId=\"{number}\" r:id=\"rId{number}\"/>"
        ));
        add_part(
            &mut parts,
            &format!("xl/worksheets/sheet{number}.xml"),
            &format!("{SPREADSHEET_TYPE}.worksheet+xml"),
            &format!("<worksheet xmlns=\"{MAIN_NS}\"><sheetData/></worksheet>"),
        );
        workbook_rels = workbook_rels.replace(
            "</Relationships>",
            &format!(
                "<Relationship Id=\"rId{number}\" Type=\"{OFFICE_RELS}/worksheet\" Target=\"worksheets/sheet{number}.xml\"/></Relationships>"
            ),
        );
    }
    add_part(
        &mut parts,
        "xl/workbook.xml",
        &format!("{SPREADSHEET_TYPE}.sheet.main+xml"),
        &format!("<workbook xmlns=\"{MAIN_NS}\" xmlns:r=\"{OFFICE_RELS}\"><sheets>{sheets}</sheets></workbook>"),
    );
    add_part(&mut parts, "xl/_rels/workbook.xml.rels", "", &workbook_rels);
    add_part(
        &mut parts,
        "xl/styles.xml",
        &format!("{SPREADSHEET_TYPE}.styles+xml"),
        &format!(
            "<styleSheet xmlns=\"{MAIN_NS}\"><fonts count=\"1\"><font/></fonts><fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills><borders count=\"1\"><border/></borders><cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellXfs></styleSheet>"
        ),
    );
    add_part(
        &mut parts,
        "_rels/.rels",
        "",
        &relationship_list(&[("rId1", "officeDocument", "xl/workbook.xml")]),
    );
    parts
}

/// Three sheets. The notes of Sheet2 are in `comments1.xml` and those of Sheet3
/// in `comments2.xml`, numbered as Excel does: by the sheets that have notes.
fn shifted_notes() -> Vec<u8> {
    let mut parts = plain_parts(3);
    for (sheet, number) in [(2, 1), (3, 2)] {
        add_part(
            &mut parts,
            &format!("xl/comments{number}.xml"),
            &format!("{SPREADSHEET_TYPE}.comments+xml"),
            &format!(
                "<comments xmlns=\"{MAIN_NS}\"><authors><author>Ann</author></authors><commentList><comment ref=\"A1\" authorId=\"0\"><text><t>note of Sheet{sheet}</t></text></comment></commentList></comments>"
            ),
        );
        add_part(
            &mut parts,
            &format!("xl/drawings/vmlDrawing{number}.vml"),
            "",
            "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><v:shape id=\"_x0000_s1025\"><x:ClientData ObjectType=\"Note\"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>",
        );
        add_part(
            &mut parts,
            &format!("xl/worksheets/_rels/sheet{sheet}.xml.rels"),
            "",
            &relationship_list(&[
                (
                    "rId1",
                    "vmlDrawing",
                    &format!("../drawings/vmlDrawing{number}.vml"),
                ),
                ("rId2", "comments", &format!("../comments{number}.xml")),
            ]),
        );
        add_part(
            &mut parts,
            &format!("xl/worksheets/sheet{sheet}.xml"),
            "",
            &format!(
                "<worksheet xmlns=\"{MAIN_NS}\" xmlns:r=\"{OFFICE_RELS}\"><sheetData/><legacyDrawing r:id=\"rId1\"/></worksheet>"
            ),
        );
    }
    let bytes = rezip(&parts);
    assert_package_consistent(&bytes);
    bytes
}

fn open(bytes: &[u8], mode: ReadMode) -> Workbook {
    let options = OpenOptions::new().read_mode(mode);
    Workbook::open_from_buffer_with_options(bytes, &options).expect("readable workbook")
}

fn open_eager_aux(bytes: &[u8]) -> Workbook {
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    Workbook::open_from_buffer_with_options(bytes, &options).expect("readable workbook")
}

fn note(cell: &str) -> CommentConfig {
    CommentConfig {
        cell: cell.to_string(),
        author: "Bob".to_string(),
        text: "added note".to_string(),
    }
}

fn notes_of(workbook: &mut Workbook, sheet: &str) -> Vec<String> {
    let notes = workbook.get_comments(sheet).expect("readable notes");
    notes.into_iter().map(|note| note.text).collect()
}

fn entry_names(bytes: &[u8]) -> Vec<String> {
    let archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("readable ZIP");
    (0..archive.len())
        .map(|index| archive.name_for_index(index).expect("entry").to_string())
        .collect()
}

#[test]
fn notes_of_every_sheet_survive_when_part_numbers_are_shifted() {
    let source = shifted_notes();
    for mode in [ReadMode::Lazy, ReadMode::Stream] {
        for edited in [None, Some("Sheet1"), Some("Sheet2"), Some("Sheet3")] {
            let context = format!("{mode:?}, note added to {edited:?}");
            let mut workbook = open(&source, mode);
            match edited {
                Some(sheet) => workbook.add_comment(sheet, &note("C3")).unwrap(),
                None => assert_eq!(notes_of(&mut workbook, "Sheet2"), ["note of Sheet2"]),
            }
            let saved = workbook.save_to_buffer().unwrap();
            assert_package_consistent(&saved);

            let mut reopened = open(&saved, ReadMode::Lazy);
            for sheet in ["Sheet1", "Sheet2", "Sheet3"] {
                let mut expected = Vec::new();
                if sheet != "Sheet1" {
                    expected.push(format!("note of {sheet}"));
                }
                if edited == Some(sheet) {
                    expected.push("added note".to_string());
                }
                assert_eq!(
                    notes_of(&mut reopened, sheet),
                    expected,
                    "{context}: {sheet}"
                );
            }
        }
    }
}

#[test]
fn removing_the_last_note_removes_its_parts_and_links() {
    let mut workbook = open(&shifted_notes(), ReadMode::Lazy);
    workbook.remove_comment("Sheet2", "A1").unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    assert_package_consistent(&saved);
    let saved_parts = parts(&saved);
    assert!(!saved_parts.contains_key("xl/comments1.xml"));
    assert!(!part_text(&saved, "xl/worksheets/sheet2.xml").contains("legacyDrawing"));
    let mut reopened = open(&saved, ReadMode::Lazy);
    assert_eq!(notes_of(&mut reopened, "Sheet3"), ["note of Sheet3"]);
}

#[test]
fn saves_of_one_workbook_are_byte_identical() {
    let source = rich_workbook();
    let edit = |workbook: &mut Workbook| {
        workbook.set_cell_value(DATA_SHEET, "Z9", "text").unwrap();
        for sheet in [NOTES_SHEET, DRAWING_SHEET] {
            workbook.add_comment(sheet, &note("H9")).unwrap();
        }
    };
    // Every workbook has maps with their own hash seeds, so an order taken
    // from a map differs between these workbooks as it does between processes.
    let mut expected = Vec::new();
    for round in 0..6 {
        for (index, mut workbook) in [open(&source, ReadMode::Lazy), open_eager_aux(&source)]
            .into_iter()
            .enumerate()
        {
            edit(&mut workbook);
            let saved = workbook.save_to_buffer().unwrap();
            assert!(saved == workbook.save_to_buffer().unwrap(), "second save");
            if round == 0 {
                expected.push(saved);
            } else {
                assert!(saved == expected[index], "round {round}, workbook {index}");
            }
        }
    }
}

#[test]
fn parts_are_written_in_the_documented_order() {
    let source = rich_workbook();
    let fixed = [
        "[Content_Types].xml",
        "_rels/.rels",
        "docProps/app.xml",
        "docProps/core.xml",
        "docProps/custom.xml",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
        "xl/worksheets/sheet1.xml",
        "xl/worksheets/_rels/sheet1.xml.rels",
        "xl/worksheets/sheet2.xml",
        "xl/worksheets/_rels/sheet2.xml.rels",
        "xl/worksheets/sheet3.xml",
        "xl/worksheets/_rels/sheet3.xml.rels",
        "xl/worksheets/sheet4.xml",
        "xl/worksheets/_rels/sheet4.xml.rels",
        "xl/styles.xml",
        "xl/sharedStrings.xml",
        THEME,
    ];

    let lazy = open(&source, ReadMode::Lazy).save_to_buffer().unwrap();
    let names = entry_names(&lazy);
    let (head, preserved) = names.split_at(fixed.len());
    assert_eq!(head, fixed);
    assert!(preserved.is_sorted(), "{preserved:?}");

    let eager = open_eager_aux(&source).save_to_buffer().unwrap();
    let names = entry_names(&eager);
    let (head, rest) = names.split_at(fixed.len());
    assert_eq!(head, fixed);
    // The calculation chain is the first part in path order that EagerLoad
    // does not interpret.
    let chain = rest.iter().position(|name| name == CALC_CHAIN).unwrap();
    let (families, preserved) = rest.split_at(chain);
    assert!(preserved.is_sorted(), "{preserved:?}");
    let family = |name: &str| {
        let prefixes: [&[&str]; 4] = [
            &[
                "xl/comments",
                "xl/drawings/vmlDrawing",
                "xl/persons/",
                "xl/threadedComments/",
            ],
            &["xl/tables/"],
            &["xl/pivotTables/", "xl/pivotCache/", "xl/slicer"],
            &["xl/drawings/", "xl/charts/", "xl/media/"],
        ];
        prefixes
            .iter()
            .position(|family| family.iter().any(|prefix| name.starts_with(prefix)))
            .unwrap_or_else(|| panic!("{name} belongs to no family"))
    };
    let keys: Vec<(usize, &String)> = families.iter().map(|name| (family(name), name)).collect();
    assert!(keys.is_sorted(), "{keys:?}");
    assert!((0..4).all(|index| keys.iter().any(|(family, _)| *family == index)));
}

#[test]
fn new_workbook_describes_exactly_its_parts() {
    let mut workbook = Workbook::new();
    let saved = workbook.save_to_buffer().unwrap();
    assert_package_consistent(&saved);
    assert!(parts(&saved).contains_key(THEME));

    let properties = DocProperties {
        title: Some("Report".to_string()),
        ..DocProperties::default()
    };
    workbook.set_doc_props(properties);
    let saved = workbook.save_to_buffer().unwrap();
    assert_package_consistent(&saved);
    let saved_parts = parts(&saved);
    assert!(saved_parts.contains_key("docProps/core.xml"));
    assert!(!saved_parts.contains_key("docProps/app.xml"));

    workbook.set_custom_property("Client", CustomPropertyValue::String("ACME".to_string()));
    workbook.add_comment("Sheet1", &note("B2")).unwrap();
    assert_package_consistent(&workbook.save_to_buffer().unwrap());
}

#[test]
fn new_properties_replace_the_link_to_a_core_part_with_another_name() {
    let mut source = plain_parts(1);
    let path = "package/services/metadata/core-properties/1.psmdcp";
    add_part(
        &mut source,
        path,
        "application/vnd.openxmlformats-package.core-properties+xml",
        "<coreProperties xmlns=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"/>",
    );
    relate(&mut source, "_rels/.rels", "rId2", CORE_RELATIONSHIP, path);
    let source = rezip(&source);
    let core_targets = |bytes: &[u8]| -> Vec<String> {
        relationships(&parts(bytes), "")
            .into_iter()
            .filter(|relationship| relationship.rel_type == CORE_RELATIONSHIP)
            .map(|relationship| relationship.target)
            .collect()
    };

    let mut workbook = open(&source, ReadMode::Lazy);
    let unchanged = workbook.save_to_buffer().unwrap();
    assert_eq!(core_targets(&unchanged), [path]);
    assert_package_consistent(&unchanged);

    workbook.set_doc_props(DocProperties {
        title: Some("Report".to_string()),
        ..DocProperties::default()
    });
    let changed = workbook.save_to_buffer().unwrap();
    assert_eq!(core_targets(&changed), ["docProps/core.xml"]);
}

#[test]
fn default_theme_is_written_only_when_something_refers_to_it() {
    let mut source = plain_parts(1);
    let bytes = rezip(&source);
    for workbook in [open(&bytes, ReadMode::Lazy), open_eager_aux(&bytes)] {
        let saved = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&saved);
        assert!(!parts(&saved).contains_key(THEME));
    }

    let rel_type = format!("{OFFICE_RELS}/theme");
    let rels = "xl/_rels/workbook.xml.rels";
    relate(&mut source, rels, "rId91", &rel_type, "theme/theme1.xml");
    let workbook = open(&rezip(&source), ReadMode::Lazy);
    let saved = workbook.save_to_buffer().unwrap();
    assert_package_consistent(&saved);
    assert!(parts(&saved).contains_key(THEME));
}

#[test]
fn vba_parts_are_left_out_of_a_format_without_macros() {
    const PROJECT: &str = "xl/vbaProject.bin";
    const PROJECT_RELS: &str = "xl/_rels/vbaProject.bin.rels";
    const SIGNATURES: [&str; 2] = [
        "xl/vbaProjectSignature.bin",
        "xl/vbaProjectSignatureAgile.bin",
    ];

    let mut source = plain_parts(1);
    let types = source.get_mut("[Content_Types].xml").unwrap();
    *types = String::from_utf8(types.clone())
        .unwrap()
        .replace(
            &format!("{SPREADSHEET_TYPE}.sheet.main+xml"),
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        )
        .into_bytes();
    let project_type = "application/vnd.ms-office.vbaProject";
    add_part(&mut source, PROJECT, project_type, "project");
    for path in SIGNATURES {
        let signature_type = "application/vnd.ms-office.vbaProjectSignature";
        add_part(&mut source, path, signature_type, "signature");
    }
    let empty = relationship_list(&[]);
    add_part(&mut source, PROJECT_RELS, "", &empty);
    for (id, path) in ["rId1", "rId2"].into_iter().zip(SIGNATURES) {
        let rel_type = "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature";
        let target = path.trim_start_matches("xl/");
        relate(&mut source, PROJECT_RELS, id, rel_type, target);
    }
    let workbook_rels = "xl/_rels/workbook.xml.rels";
    relate(
        &mut source,
        workbook_rels,
        "rId92",
        VBA_RELATIONSHIP,
        "vbaProject.bin",
    );
    let source = rezip(&source);
    assert_package_consistent(&source);

    for mut workbook in [open(&source, ReadMode::Lazy), open_eager_aux(&source)] {
        let macro_enabled = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&macro_enabled);
        for path in [PROJECT, PROJECT_RELS].into_iter().chain(SIGNATURES) {
            let expected = &parts(&source)[path];
            let saved = &parts(&macro_enabled)[path];
            if path != PROJECT_RELS {
                assert_eq!(saved, expected, "{path}");
            }
        }

        workbook.set_format(WorkbookFormat::Xlsx);
        let plain = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&plain);
        for (path, content) in parts(&plain) {
            assert!(!path.to_ascii_lowercase().contains("vba"), "{path}");
            let text = String::from_utf8_lossy(&content);
            assert!(!text.contains("vba"), "{path}: {text}");
        }
    }
}

#[test]
fn calculation_chain_is_dropped_once_a_sheet_changes() {
    let mut source = plain_parts(2);
    add_part(
        &mut source,
        CALC_CHAIN,
        &format!("{SPREADSHEET_TYPE}.calcChain+xml"),
        &format!("<calcChain xmlns=\"{MAIN_NS}\"><c r=\"A1\" i=\"2\"/></calcChain>"),
    );
    let rel_type = format!("{OFFICE_RELS}/calcChain");
    let rels = "xl/_rels/workbook.xml.rels";
    relate(&mut source, rels, "rId93", &rel_type, "calcChain.xml");
    let source = rezip(&source);

    let unchanged = open(&source, ReadMode::Lazy);
    unchanged.get_cell_value("Sheet1", "A1").unwrap();
    let saved = unchanged.save_to_buffer().unwrap();
    assert_package_consistent(&saved);
    assert_eq!(parts(&saved)[CALC_CHAIN], parts(&source)[CALC_CHAIN]);

    type Edit = fn(&mut Workbook);
    let edits: [(&str, Edit); 3] = [
        ("formula", |workbook| {
            let formula = CellValue::Formula {
                expr: "1+1".to_string(),
                result: None,
            };
            workbook.set_cell_value("Sheet1", "A1", formula).unwrap();
        }),
        ("streamed sheet", |workbook| {
            let mut writer = workbook.new_stream_writer("Streamed").unwrap();
            writer.write_row(1, &[CellValue::from(1.0)]).unwrap();
            workbook.apply_stream_writer(writer).unwrap();
        }),
        // The chain lists a cell of the deleted sheet; Sheet1 stays clean.
        ("deleted sheet", |workbook| {
            workbook.delete_sheet("Sheet2").unwrap();
        }),
    ];
    for (name, edit) in edits {
        for mut workbook in [open(&source, ReadMode::Lazy), open_eager_aux(&source)] {
            edit(&mut workbook);
            let saved = workbook.save_to_buffer().unwrap();
            assert_package_consistent(&saved);
            let saved = parts(&saved);
            assert!(!saved.contains_key(CALC_CHAIN), "{name}");
            let related = relationships(&saved, "xl/workbook.xml")
                .iter()
                .any(|relationship| relationship.target == CALC_CHAIN);
            assert!(!related, "{name}");
            let default_type = Some("application/xml".to_string());
            assert_eq!(content_type(&saved, CALC_CHAIN), default_type, "{name}");
        }
    }
}
