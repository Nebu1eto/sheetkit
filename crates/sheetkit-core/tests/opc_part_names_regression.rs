//! Regressions for OPC part-name validation and relationship-derived output
//! paths.

use sheetkit_core::cell::CellValue;
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::doc_props::DocProperties;
use sheetkit_core::error::Error;
use sheetkit_core::style::{FontStyle, Style};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;

const ALL_MODES: [ReadMode; 3] = [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream];
const SHEET1_RELS: &str = "xl/worksheets/_rels/sheet1.xml.rels";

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

fn part<'a>(parts: &'a [(String, Vec<u8>)], name: &str) -> &'a [u8] {
    &parts
        .iter()
        .find(|(part_name, _)| part_name == name)
        .unwrap()
        .1
}

fn replace_in_part(parts: &mut [(String, Vec<u8>)], name: &str, from: &str, to: &str) {
    let entry = parts
        .iter_mut()
        .find(|(part_name, _)| part_name == name)
        .unwrap();
    let text = String::from_utf8(entry.1.clone()).unwrap();
    assert!(text.contains(from), "{name} does not contain {from}");
    entry.1 = text.replace(from, to).into_bytes();
}

fn open(buffer: &[u8], mode: ReadMode) -> sheetkit_core::error::Result<Workbook> {
    Workbook::open_from_buffer_with_options(buffer, &OpenOptions::new().read_mode(mode))
}

fn assert_invalid_argument(result: sheetkit_core::error::Result<Workbook>, context: &str) {
    match result {
        Err(Error::InvalidArgument(_)) => {}
        Err(other) => panic!("{context}: unexpected error {other}"),
        Ok(_) => panic!("{context}: open accepted the package"),
    }
}

fn comment(cell: &str) -> CommentConfig {
    CommentConfig {
        cell: cell.to_string(),
        author: "Author".to_string(),
        text: "Text".to_string(),
    }
}

/// A two-sheet workbook whose first sheet carries one comment.
fn commented_workbook() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", "value").unwrap();
    workbook.add_comment("Sheet1", &comment("A1")).unwrap();
    workbook.new_sheet("Sheet2").unwrap();
    workbook.set_cell_value("Sheet2", "B2", 2.0).unwrap();
    workbook.save_to_buffer().unwrap()
}

fn entry_names(buffer: &[u8]) -> Vec<String> {
    parts(buffer).into_iter().map(|(name, _)| name).collect()
}

fn comment_cells(workbook: &mut Workbook) -> Vec<String> {
    let mut cells: Vec<String> = workbook
        .get_comments("Sheet1")
        .unwrap()
        .into_iter()
        .map(|comment| comment.cell)
        .collect();
    cells.sort();
    cells
}

#[test]
fn non_part_entry_names_fail_open() {
    let base = parts(&Workbook::new().save_to_buffer().unwrap());
    for name in [
        "../../../../tmp/evil.txt",
        "/etc/cron.d/evil",
        "C:\\Windows\\evil.dll",
        "xl\\media\\evil.bin",
        "xl/a\0b.bin",
        "xl/a\u{1}b.bin",
        "xl/./evil.bin",
        "xl//evil.bin",
        "xl/media/../evil.bin",
        "",
    ] {
        let mut parts = base.clone();
        parts.push((name.to_string(), b"payload".to_vec()));
        let buffer = rezip(&parts);
        for mode in ALL_MODES {
            assert_invalid_argument(open(&buffer, mode), &format!("{name:?} {mode:?}"));
        }
    }
}

#[test]
fn ordinary_unknown_entry_names_still_round_trip() {
    let mut parts = parts(&Workbook::new().save_to_buffer().unwrap());
    let kept = [
        "xl/",
        "xl/media/",
        "xl/caf\u{e9}.bin",
        "customXml/item 1.xml",
    ];
    for name in kept {
        parts.push((name.to_string(), Vec::new()));
    }
    let buffer = rezip(&parts);
    for mode in ALL_MODES {
        let saved = open(&buffer, mode).unwrap().save_to_buffer().unwrap();
        let names = entry_names(&saved);
        for name in kept {
            assert!(names.iter().any(|entry| entry == name), "{name} {mode:?}");
        }
    }
}

#[test]
fn office_document_relationship_to_another_workbook_fails_open() {
    let base = parts(&Workbook::new().save_to_buffer().unwrap());
    let mut decoy = base.clone();
    decoy.push((
        "real/workbook.xml".to_string(),
        part(&base, "xl/workbook.xml").to_vec(),
    ));
    replace_in_part(
        &mut decoy,
        "_rels/.rels",
        "Target=\"xl/workbook.xml\"",
        "Target=\"real/workbook.xml\"",
    );
    let decoy = rezip(&decoy);
    for mode in ALL_MODES {
        assert_invalid_argument(open(&decoy, mode), &format!("{mode:?}"));
    }

    // An absolute target naming the fixed part, and a dangling target that
    // names no alternative content, keep opening.
    for target in ["/xl/workbook.xml", "missing/workbook.xml"] {
        let mut parts = base.clone();
        replace_in_part(
            &mut parts,
            "_rels/.rels",
            "Target=\"xl/workbook.xml\"",
            &format!("Target=\"{target}\""),
        );
        let buffer = rezip(&parts);
        for mode in ALL_MODES {
            open(&buffer, mode).unwrap_or_else(|error| panic!("{target} {mode:?}: {error}"));
        }
    }
}

#[test]
fn styles_shared_strings_and_theme_relationships_must_name_fixed_parts() {
    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", "shared").unwrap();
    let base = parts(&workbook.save_to_buffer().unwrap());
    let theme_relationship = "<Relationship Id=\"rId90\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/></Relationships>";
    for (from, to, copied_from, alternative) in [
        (
            "Target=\"styles.xml\"",
            "Target=\"other/styles.xml\"",
            "xl/styles.xml",
            "xl/other/styles.xml",
        ),
        (
            "Target=\"sharedStrings.xml\"",
            "Target=\"/xl/strings2.xml\"",
            "xl/sharedStrings.xml",
            "xl/strings2.xml",
        ),
        (
            "Target=\"theme/theme1.xml\"",
            "Target=\"theme/theme2.xml\"",
            "xl/theme/theme1.xml",
            "xl/theme/theme2.xml",
        ),
    ] {
        let mut parts = base.clone();
        replace_in_part(
            &mut parts,
            "xl/_rels/workbook.xml.rels",
            "</Relationships>",
            theme_relationship,
        );
        // The unmodified package, with an explicit theme relationship, opens.
        let accepted = rezip(&parts);
        open(&accepted, ReadMode::Lazy).unwrap();

        replace_in_part(&mut parts, "xl/_rels/workbook.xml.rels", from, to);
        let copy = part(&parts, copied_from).to_vec();
        parts.push((alternative.to_string(), copy));
        let buffer = rezip(&parts);
        for mode in ALL_MODES {
            assert_invalid_argument(open(&buffer, mode), &format!("{alternative} {mode:?}"));
        }
    }
}

/// Canonical fixed part names and the case variants the tests store them under.
const FIXED_PART_VARIANTS: [(&str, &str); 7] = [
    ("xl/sharedStrings.xml", "xl/SharedStrings.xml"),
    ("xl/styles.xml", "xl/Styles.xml"),
    ("xl/theme/theme1.xml", "xl/theme/Theme1.xml"),
    ("xl/workbook.xml", "xl/Workbook.xml"),
    ("xl/_rels/workbook.xml.rels", "xl/_rels/Workbook.xml.rels"),
    ("docProps/core.xml", "docProps/Core.xml"),
    ("[Content_Types].xml", "[content_types].xml"),
];
const ACCENT1: &str = "123456";

fn bold() -> Style {
    Style {
        font: Some(FontStyle {
            bold: true,
            ..FontStyle::default()
        }),
        ..Style::default()
    }
}

/// A workbook with a shared string, a bold cell, a title, a custom accent
/// color, and a second sheet, saved under canonical part names.
fn case_source_parts() -> Vec<(String, Vec<u8>)> {
    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", "shared").unwrap();
    let style = workbook.add_style(&bold()).unwrap();
    workbook.set_cell_style("Sheet1", "A1", style).unwrap();
    workbook.new_sheet("Second").unwrap();
    workbook.set_cell_value("Second", "B2", "other").unwrap();
    workbook.set_doc_props(DocProperties {
        title: Some("Case title".to_string()),
        ..DocProperties::default()
    });
    let mut parts = parts(&workbook.save_to_buffer().unwrap());
    replace_in_part(
        &mut parts,
        "xl/theme/theme1.xml",
        "<a:accent1><a:srgbClr val=\"4472C4\"/>",
        &format!("<a:accent1><a:srgbClr val=\"{ACCENT1}\"/>"),
    );
    parts
}

/// Store every fixed part under a case variant, with content types and
/// relationships naming the variants as a consistent producer would.
fn case_variant_package() -> Vec<u8> {
    let mut parts = case_source_parts();
    for (from, to) in [
        ("/xl/workbook.xml\"", "/xl/Workbook.xml\""),
        ("/xl/styles.xml\"", "/xl/Styles.xml\""),
        ("/xl/sharedStrings.xml\"", "/xl/SharedStrings.xml\""),
        ("/docProps/core.xml\"", "/docProps/Core.xml\""),
    ] {
        replace_in_part(&mut parts, "[Content_Types].xml", from, to);
    }
    replace_in_part(
        &mut parts,
        "_rels/.rels",
        "Target=\"xl/workbook.xml\"",
        "Target=\"xl/Workbook.xml\"",
    );
    replace_in_part(
        &mut parts,
        "_rels/.rels",
        "Target=\"docProps/core.xml\"",
        "Target=\"docProps/Core.xml\"",
    );
    for (from, to) in [
        ("Target=\"styles.xml\"", "Target=\"Styles.xml\""),
        (
            "Target=\"sharedStrings.xml\"",
            "Target=\"SharedStrings.xml\"",
        ),
        (
            "</Relationships>",
            "<Relationship Id=\"rId90\" \
             Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" \
             Target=\"/xl/theme/Theme1.xml\"/></Relationships>",
        ),
    ] {
        replace_in_part(&mut parts, "xl/_rels/workbook.xml.rels", from, to);
    }
    replace_in_part(
        &mut parts,
        "[Content_Types].xml",
        "</Types>",
        "<Override PartName=\"/xl/theme/Theme1.xml\" \
         ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/></Types>",
    );
    for (name, _) in &mut parts {
        if let Some((_, variant)) = FIXED_PART_VARIANTS
            .iter()
            .find(|(canonical, _)| name == canonical)
        {
            *name = variant.to_string();
        }
    }
    rezip(&parts)
}

fn assert_case_workbook_values(workbook: &mut Workbook, context: &str) {
    assert_eq!(
        workbook.sheet_names(),
        vec!["Sheet1", "Second"],
        "{context}"
    );
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("shared".to_string()),
        "{context}"
    );
    assert_eq!(
        workbook.get_cell_value("Second", "B2").unwrap(),
        CellValue::String("other".to_string()),
        "{context}"
    );
    // The stylesheet was read: the bold format of A1 is found, not added.
    let style = workbook.get_cell_style("Sheet1", "A1").unwrap().unwrap();
    assert_ne!(style, 0, "{context}");
    assert_eq!(workbook.add_style(&bold()).unwrap(), style, "{context}");
    assert_eq!(
        workbook.get_theme_color(4, None).as_deref(),
        Some(format!("FF{ACCENT1}").as_str()),
        "{context}"
    );
    assert_eq!(
        workbook.get_doc_props().title.as_deref(),
        Some("Case title"),
        "{context}"
    );
}

#[test]
fn fixed_parts_stored_under_another_case_are_read() {
    let buffer = case_variant_package();
    let names = entry_names(&buffer);
    for (canonical, variant) in FIXED_PART_VARIANTS {
        assert!(!names.iter().any(|name| name == canonical), "{canonical}");
        assert!(names.iter().any(|name| name == variant), "{variant}");
    }
    for mode in ALL_MODES {
        let mut workbook = open(&buffer, mode).unwrap_or_else(|error| panic!("{mode:?}: {error}"));
        assert_case_workbook_values(&mut workbook, &format!("{mode:?}"));
    }
    let mut eager_aux = Workbook::open_from_buffer_with_options(
        &buffer,
        &OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad),
    )
    .unwrap();
    assert_case_workbook_values(&mut eager_aux, "Eager with aux parts");
}

#[test]
fn saves_write_fixed_parts_once_under_canonical_names() {
    let buffer = case_variant_package();
    let eager_aux = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let option_sets: Vec<(String, OpenOptions)> = ALL_MODES
        .iter()
        .map(|mode| (format!("{mode:?}"), OpenOptions::new().read_mode(*mode)))
        .chain(std::iter::once((
            "Eager with aux parts".to_string(),
            eager_aux,
        )))
        .collect();
    for (context, options) in option_sets {
        let workbook = Workbook::open_from_buffer_with_options(&buffer, &options).unwrap();
        let saved = workbook.save_to_buffer().unwrap();
        let names = entry_names(&saved);
        let mut folded = std::collections::HashSet::new();
        for name in &names {
            assert!(
                folded.insert(name.to_ascii_lowercase()),
                "{context}: case-only duplicate entry {name} in {names:?}"
            );
        }
        for (canonical, _) in FIXED_PART_VARIANTS {
            let count = names
                .iter()
                .filter(|name| name.eq_ignore_ascii_case(canonical))
                .count();
            assert_eq!(count, 1, "{context}: {canonical} in {names:?}");
            assert!(names.iter().any(|name| name == canonical), "{context}");
        }
        // References name the canonical parts, so exact-name readers agree.
        let saved_parts = parts(&saved);
        let package_rels = String::from_utf8(part(&saved_parts, "_rels/.rels").to_vec()).unwrap();
        assert!(
            package_rels.contains("Target=\"xl/workbook.xml\""),
            "{context}"
        );
        assert!(
            package_rels.contains("Target=\"docProps/core.xml\""),
            "{context}"
        );
        let workbook_rels =
            String::from_utf8(part(&saved_parts, "xl/_rels/workbook.xml.rels").to_vec()).unwrap();
        for target in ["styles.xml", "sharedStrings.xml", "/xl/theme/theme1.xml"] {
            assert!(
                workbook_rels.contains(&format!("Target=\"{target}\"")),
                "{context}: {target} in {workbook_rels}"
            );
        }
        let content_types =
            String::from_utf8(part(&saved_parts, "[Content_Types].xml").to_vec()).unwrap();
        for variant in [
            "Workbook.xml",
            "Styles.xml",
            "SharedStrings.xml",
            "Theme1.xml",
            "Core.xml",
        ] {
            assert!(!content_types.contains(variant), "{context}: {variant}");
        }

        for mode in ALL_MODES {
            let mut reopened = open(&saved, mode).unwrap();
            assert_case_workbook_values(&mut reopened, &format!("{context} then {mode:?}"));
        }
    }
}

#[test]
fn part_names_differing_only_by_case_fail_open() {
    let base = case_source_parts();
    for (canonical, variant) in FIXED_PART_VARIANTS
        .iter()
        .chain(&[("xl/worksheets/sheet1.xml", "xl/worksheets/Sheet1.xml")])
    {
        let mut parts = base.clone();
        let copy = part(&parts, canonical).to_vec();
        parts.push((variant.to_string(), copy));
        let buffer = rezip(&parts);
        for mode in ALL_MODES {
            assert_invalid_argument(open(&buffer, mode), &format!("{variant} {mode:?}"));
        }
    }
}

#[test]
fn worksheet_parts_still_resolve_by_exact_name() {
    let mut parts = case_source_parts();
    for (name, _) in &mut parts {
        if name == "xl/worksheets/sheet1.xml" {
            *name = "xl/worksheets/Sheet1.xml".to_string();
        }
    }
    let buffer = rezip(&parts);
    for mode in ALL_MODES {
        assert!(open(&buffer, mode).is_err(), "{mode:?}");
    }
}

/// Point sheet 1's comments and VML relationships at the given targets.
fn retarget_sheet1(comments: &str, vml: &str) -> Vec<u8> {
    let mut parts = parts(&commented_workbook());
    replace_in_part(
        &mut parts,
        SHEET1_RELS,
        "Target=\"../comments1.xml\"",
        &format!("Target=\"{comments}\""),
    );
    replace_in_part(
        &mut parts,
        SHEET1_RELS,
        "Target=\"../drawings/vmlDrawing1.vml\"",
        &format!("Target=\"{vml}\""),
    );
    rezip(&parts)
}

#[test]
fn long_comment_and_vml_targets_save_without_panic() {
    let long = format!("../{}.xml", "a".repeat(70_000));
    let long_vml = format!("../drawings/{}.vml", "v".repeat(70_000));
    // The VML target names no part; the comments part is real.
    let long_vml_target = retarget_sheet1("../comments1.xml", &long_vml);
    // The comments target names no part, so add_comment starts afresh.
    let long_comments_target = retarget_sheet1(&long, "../drawings/vmlDrawing1.vml");
    let eager = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);

    let mut runs: Vec<(&str, Workbook, &str)> = Vec::new();
    runs.push((
        "eager save",
        Workbook::open_from_buffer_with_options(&long_vml_target, &eager).unwrap(),
        "A1",
    ));
    let mut hydrated = Workbook::open_from_buffer(&long_vml_target).unwrap();
    hydrated.get_comments("Sheet1").unwrap();
    runs.push(("get_comments save", hydrated, "A1"));
    let mut added = Workbook::open_from_buffer(&long_comments_target).unwrap();
    added.add_comment("Sheet1", &comment("C3")).unwrap();
    runs.push(("add_comment save", added, "C3"));
    let mut added_eager =
        Workbook::open_from_buffer_with_options(&long_comments_target, &eager).unwrap();
    added_eager.add_comment("Sheet1", &comment("C3")).unwrap();
    runs.push(("eager add_comment save", added_eager, "C3"));

    for (context, workbook, expected) in runs {
        let saved = workbook
            .save_to_buffer()
            .unwrap_or_else(|error| panic!("{context}: {error}"));
        for name in entry_names(&saved) {
            assert!(
                name.len() <= 1024,
                "{context}: entry name of {} bytes",
                name.len()
            );
        }
        let mut reopened = Workbook::open_from_buffer(&saved).unwrap();
        assert!(
            comment_cells(&mut reopened).contains(&expected.to_string()),
            "{context}: comments lost"
        );
    }
}

#[test]
fn comment_targets_aliasing_other_parts_get_fresh_paths() {
    let original = parts(&commented_workbook());
    for target in [
        "sheet2.xml",
        "../styles.xml",
        "../../[Content_Types].xml",
        "_rels/sheet1.xml.rels",
    ] {
        let buffer = retarget_sheet1(target, "../drawings/vmlDrawing1.vml");
        for mode in [ReadMode::Eager, ReadMode::Lazy] {
            let mut workbook = open(&buffer, mode).unwrap();
            workbook.add_comment("Sheet1", &comment("H2")).unwrap();
            let saved = workbook
                .save_to_buffer()
                .unwrap_or_else(|error| panic!("{target} {mode:?}: {error}"));
            let saved_parts = parts(&saved);
            for owner in ["xl/styles.xml", "xl/worksheets/sheet2.xml"] {
                assert_eq!(
                    part(&saved_parts, owner),
                    part(&original, owner),
                    "{target} {mode:?}: {owner} was overwritten"
                );
            }
            let mut reopened = Workbook::open_from_buffer(&saved).unwrap();
            assert!(
                comment_cells(&mut reopened).contains(&"H2".to_string()),
                "{target} {mode:?}: added comment lost"
            );
            assert_eq!(
                reopened.get_cell_value("Sheet2", "B2").unwrap(),
                sheetkit_core::cell::CellValue::Number(2.0),
                "{target} {mode:?}"
            );
        }
    }
}

#[test]
fn vml_target_aliasing_the_comments_part_is_rejected_at_open() {
    // A VML relationship that targets the comments part makes two
    // relationship types share one part, which open rejects.
    let buffer = retarget_sheet1("../comments1.xml", "../comments1.xml");
    for mode in [ReadMode::Eager, ReadMode::Lazy] {
        let error = open(&buffer, mode)
            .err()
            .unwrap_or_else(|| panic!("{mode:?}: aliased comments part was accepted"));
        assert!(
            error.to_string().contains("shared by multiple owners"),
            "{mode:?}: {error}"
        );
    }
}
