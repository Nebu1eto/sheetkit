//! Parts that a save does not change are written from the text they were read
//! from, an edited part keeps the content it had, and auxiliary parts are found
//! through the package, whatever their names are.

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::error::Error;
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::rich_text::RichTextRun;
use sheetkit_core::save::SaveLimits;
use sheetkit_core::slicer::SlicerConfig;
use sheetkit_core::style::{FontStyle, Style};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};

mod support;

use support::package::{
    assert_package_consistent, part_text, parts, relationship_owner, relationship_part,
    relationships, rezip, with_part, CONTENT_TYPES,
};
use support::rich_fixture::{rich_workbook, DATA_SHEET, DRAWING_SHEET, NOTES_SHEET, PIVOT_SHEET};

const WORKBOOK: &str = "xl/workbook.xml";
const STYLES: &str = "xl/styles.xml";
const STRINGS: &str = "xl/sharedStrings.xml";
const PIVOT_TABLE: &str = "xl/pivotTables/pivotTable1.xml";
const PIVOT_CACHE: &str = "xl/pivotCache/pivotCacheDefinition1.xml";
const PIVOT_RECORDS: &str = "xl/pivotCache/pivotCacheRecords1.xml";
const SLICER_CACHE: &str = "xl/slicerCaches/slicerCache1.xml";
const PIVOT_PARTS: [&str; 3] = [PIVOT_TABLE, PIVOT_CACHE, PIVOT_RECORDS];
const SHEETS: [&str; 4] = [DATA_SHEET, NOTES_SHEET, DRAWING_SHEET, PIVOT_SHEET];

const MODES: [(&str, ReadMode, AuxParts); 5] = [
    ("lazy", ReadMode::Lazy, AuxParts::Deferred),
    ("stream", ReadMode::Stream, AuxParts::Deferred),
    ("eager", ReadMode::Eager, AuxParts::Deferred),
    ("eager-aux", ReadMode::Eager, AuxParts::EagerLoad),
    ("lazy-aux", ReadMode::Lazy, AuxParts::EagerLoad),
];

/// The rich fixture without its header image, which a rewritten sheet can lose.
fn workbook_without_header_image() -> Vec<u8> {
    const HEADER: &str = "<legacyDrawingHF r:id=\"rId3\"/>";
    let mut package = parts(&rich_workbook());
    for path in [
        "xl/drawings/vmlDrawing2.vml",
        "xl/drawings/_rels/vmlDrawing2.vml.rels",
        "xl/media/image1.png",
    ] {
        package.remove(path).unwrap();
    }
    let sheet = "xl/worksheets/sheet1.xml";
    let mut without = |path: &str, start: &str, end: &str| {
        let text = String::from_utf8(package.remove(path).unwrap()).unwrap();
        let from = text.find(start).unwrap();
        let to = from + text[from..].find(end).unwrap() + end.len();
        package.insert(
            path.to_string(),
            format!("{}{}", &text[..from], &text[to..]).into_bytes(),
        );
    };
    without(sheet, HEADER, "/>");
    without(&relationship_part(sheet), "<Relationship Id=\"rId3\"", "/>");
    let output = rezip(&package);
    assert_package_consistent(&output);
    output
}

/// Runs `check` on `input` opened in every mode.
fn in_every_mode(input: &[u8], check: impl Fn(&str, Workbook)) {
    for (mode, read_mode, aux_parts) in MODES {
        let options = OpenOptions::new().read_mode(read_mode).aux_parts(aux_parts);
        let workbook = Workbook::open_from_buffer_with_options(input, &options)
            .unwrap_or_else(|error| panic!("{mode}: {error}"));
        check(mode, workbook);
    }
}

fn assert_same_parts(mode: &str, input: &[u8], output: &[u8], paths: &[&str]) {
    for path in paths {
        assert_eq!(
            part_text(output, path),
            part_text(input, path),
            "{mode}: {path}"
        );
    }
}

fn assert_contains(mode: &str, xml: &str, expected: &[&str]) {
    for text in expected {
        assert!(xml.contains(text), "{mode}: {text} is missing from {xml}");
    }
}

#[test]
fn unchanged_parts_are_written_byte_for_byte() {
    let input = workbook_without_header_image();
    let mut paths = vec![
        WORKBOOK,
        STYLES,
        STRINGS,
        SLICER_CACHE,
        "xl/slicers/slicer1.xml",
    ];
    paths.extend(PIVOT_PARTS);
    in_every_mode(&input, |mode, workbook| {
        let output = workbook.save_to_buffer().unwrap();
        assert_same_parts(mode, &input, &output, &paths);
        // Saving does not use up the source.
        let output = workbook.save_to_buffer().unwrap();
        assert_same_parts(mode, &input, &output, &paths);
    });
}

#[test]
fn a_byte_order_mark_does_not_change_the_result() {
    let mut input = workbook_without_header_image();
    let paths = [
        WORKBOOK,
        STYLES,
        STRINGS,
        PIVOT_TABLE,
        PIVOT_CACHE,
        PIVOT_RECORDS,
    ];
    for path in paths {
        input = with_part(&input, path, format!("\u{feff}{}", part_text(&input, path)));
    }
    in_every_mode(&input, |mode, mut workbook| {
        assert_eq!(workbook.sheet_names(), SHEETS, "{mode}");
        assert_eq!(workbook.get_pivot_tables().len(), 1, "{mode}");
        assert_eq!(
            workbook.get_cell_value(DATA_SHEET, "A1").unwrap(),
            CellValue::String("Region".to_string()),
            "{mode}"
        );
        let output = workbook.save_to_buffer().unwrap();
        assert_same_parts(mode, &input, &output, &paths);
        workbook.new_sheet("Added").unwrap();
        workbook.add_style(&courier()).unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_contains(
            mode,
            &part_text(&output, WORKBOOK),
            &["customWorkbookViews"],
        );
        assert_contains(mode, &part_text(&output, STYLES), &["indexedColors"]);
    });
}

#[test]
fn values_that_add_no_shared_string_keep_the_table() {
    let input = workbook_without_header_image();
    in_every_mode(&input, |mode, mut workbook| {
        workbook.set_cell_value(DATA_SHEET, "Z1", 42.0).unwrap();
        workbook.set_cell_value(DATA_SHEET, "Z2", "North").unwrap();
        workbook.set_cell_value(NOTES_SHEET, "Z2", "South").unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_same_parts(mode, &input, &output, &[STRINGS]);

        let reopened = Workbook::open_from_buffer(&output).unwrap();
        for (sheet, value) in [(DATA_SHEET, "North"), (NOTES_SHEET, "South")] {
            assert_eq!(
                reopened.get_cell_value(sheet, "Z2").unwrap(),
                CellValue::String(value.to_string()),
                "{mode}"
            );
        }
    });
}

#[test]
fn a_new_shared_string_keeps_the_content_of_the_old_ones() {
    let input = workbook_without_header_image();
    let kept = [
        "<rPh sb=\"0\" eb=\"1\">",
        "<phoneticPr fontId=\"1\" type=\"Hiragana\" alignment=\"center\"/>",
        "<vertAlign val=\"subscript\"/>",
        "<charset val=\"128\"/>",
        "<color indexed=\"10\"/>",
    ];
    let bold = [RichTextRun {
        text: "bold".to_string(),
        font: None,
        size: None,
        bold: true,
        italic: false,
        color: None,
    }];
    for value in [
        CellValue::String("brand new".to_string()),
        CellValue::RichString(bold.to_vec()),
    ] {
        in_every_mode(&input, |mode, mut workbook| {
            let old: Vec<CellValue> = ["A1", "A2", "A3"]
                .map(|cell| workbook.get_cell_value(DATA_SHEET, cell).unwrap())
                .to_vec();
            workbook
                .set_cell_value(DATA_SHEET, "Z1", value.clone())
                .unwrap();
            let output = workbook.save_to_buffer().unwrap();
            let strings = part_text(&output, STRINGS);
            assert_contains(mode, &strings, &kept);
            assert_eq!(strings.matches("<si>").count(), 9, "{mode}");

            let reopened = Workbook::open_from_buffer(&output).unwrap();
            let read = reopened.get_cell_value(DATA_SHEET, "Z1").unwrap();
            assert_eq!(read.to_string(), value.to_string(), "{mode}");
            for (cell, value) in ["A1", "A2", "A3"].iter().zip(&old) {
                assert_eq!(&reopened.get_cell_value(DATA_SHEET, cell).unwrap(), value);
            }
        });
    }
}

#[test]
fn a_streamed_sheet_keeps_the_indexes_of_the_shared_strings() {
    let input = workbook_without_header_image();
    in_every_mode(&input, |mode, mut workbook| {
        let mut writer = workbook.new_stream_writer("Streamed").unwrap();
        writer
            .write_row(1, &[CellValue::String("streamed only".to_string())])
            .unwrap();
        workbook.apply_stream_writer(writer).unwrap();
        workbook.new_sheet("Plain").unwrap();
        workbook.set_cell_value("Plain", "A1", "North").unwrap();
        workbook.copy_sheet("Plain", "Copy").unwrap();
        let output = workbook.save_to_buffer().unwrap();
        let reopened = Workbook::open_from_buffer(&output).unwrap();
        for sheet in SHEETS {
            assert_eq!(
                reopened.get_rows(sheet).unwrap(),
                Workbook::open_from_buffer(&input)
                    .unwrap()
                    .get_rows(sheet)
                    .unwrap(),
                "{mode}: {sheet}"
            );
        }
        for (sheet, value) in [("Streamed", "streamed only"), ("Copy", "North")] {
            assert_eq!(
                reopened.get_cell_value(sheet, "A1").unwrap(),
                CellValue::String(value.to_string()),
                "{mode}"
            );
        }
    });
}

#[test]
fn shared_strings_are_kept_when_the_workbook_file_is_saved_over() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("book.xlsx");
    let input = workbook_without_header_image();
    std::fs::write(&path, &input).unwrap();
    let mut workbook = Workbook::open(&path).unwrap();
    for value in [1.0, 2.0] {
        workbook.set_cell_value(DATA_SHEET, "Z1", value).unwrap();
        workbook.save(&path).unwrap();
        let output = std::fs::read(&path).unwrap();
        assert_same_parts("file", &input, &output, &[STRINGS, STYLES]);
    }
}

#[cfg(feature = "encryption")]
#[test]
fn shared_strings_of_an_encrypted_workbook_are_kept() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("book.xlsx");
    let input = workbook_without_header_image();
    let workbook = Workbook::open_from_buffer(&input).unwrap();
    workbook.save_with_password(&path, "secret").unwrap();
    let mut workbook = Workbook::open_with_password(&path, "secret").unwrap();
    workbook.set_cell_value(DATA_SHEET, "Z1", 1.0).unwrap();
    let output = workbook.save_to_buffer().unwrap();
    assert_same_parts("encrypted", &input, &output, &[STRINGS]);
}

#[test]
fn shared_strings_are_serialized_when_the_source_cannot_be_copied() {
    // The part is damaged in the file after the workbook was opened.
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("book.xlsx");
    let input = workbook_without_header_image();
    std::fs::write(&path, &input).unwrap();
    let mut workbook = Workbook::open(&path).unwrap();
    workbook.set_cell_value(DATA_SHEET, "Z1", 1.0).unwrap();
    let start = zip::ZipArchive::new(std::io::Cursor::new(&input))
        .unwrap()
        .by_name(STRINGS)
        .unwrap()
        .data_start();
    let mut damaged = input.clone();
    for byte in &mut damaged[usize::try_from(start).unwrap()..][..20] {
        *byte = !*byte;
    }
    std::fs::write(&path, damaged).unwrap();
    let output = workbook.save_to_buffer().unwrap();
    let strings = part_text(&output, STRINGS);
    assert_contains("damaged", &strings, &["<rPh sb=\"0\" eb=\"1\">", "North"]);

    // The package holds the table under another letter case.
    let mut renamed = parts(&input);
    let strings = renamed.remove(STRINGS).unwrap();
    renamed.insert("xl/SharedStrings.xml".to_string(), strings);
    let mut workbook = Workbook::open_from_buffer(&rezip(&renamed)).unwrap();
    workbook.set_cell_value(DATA_SHEET, "Z1", 1.0).unwrap();
    let output = workbook.save_to_buffer().unwrap();
    assert_contains(
        "case",
        &part_text(&output, STRINGS),
        &["<rPh sb=\"0\" eb=\"1\">"],
    );
    assert!(!parts(&output).contains_key("xl/SharedStrings.xml"));
}

#[test]
fn the_part_limit_applies_to_unchanged_shared_strings() {
    let input = workbook_without_header_image();
    let long = format!("<si><t>{}</t></si></sst>", "x".repeat(100_000));
    let strings = part_text(&input, STRINGS).replace("</sst>", &long);
    let workbook = Workbook::open_from_buffer(&with_part(&input, STRINGS, strings)).unwrap();
    let limits = SaveLimits {
        xml_part_bytes: 50_000,
        ..SaveLimits::default()
    };
    let result = workbook.save_to_buffer_with_limits(limits);
    assert!(
        matches!(result, Err(Error::ResourceLimitExceeded(_))),
        "{:?}",
        result.map(|output| output.len())
    );
}

fn courier() -> Style {
    let font = FontStyle {
        name: Some("Courier New".to_string()),
        ..FontStyle::default()
    };
    Style {
        font: Some(font),
        ..Style::default()
    }
}

#[test]
fn a_new_style_keeps_the_content_of_the_style_sheet() {
    let input = workbook_without_header_image();
    in_every_mode(&input, |mode, mut workbook| {
        let id = workbook.add_style(&courier()).unwrap();
        let output = workbook.save_to_buffer().unwrap();
        let styles = part_text(&output, STYLES);
        assert_contains(
            mode,
            &styles,
            &[
                "Courier New",
                "<vertAlign val=\"superscript\"/>",
                "<rgbColor rgb=\"00112233\"/>",
                "<tableStyle name=\"Report\"",
                "<tableStyleElement type=\"firstRowStripe\" size=\"2\" dxfId=\"1\"/>",
                "<x14:slicerStyle name=\"SlicerReport\">",
            ],
        );

        // The same style again changes nothing.
        let mut reopened = Workbook::open_from_buffer(&output).unwrap();
        assert_eq!(reopened.add_style(&courier()).unwrap(), id, "{mode}");
        let again = reopened.save_to_buffer().unwrap();
        assert_same_parts(mode, &output, &again, &[STYLES]);
    });
}

#[test]
fn unusual_counts_do_not_make_an_unused_style_sheet_change() {
    let input = workbook_without_header_image();
    let styles = part_text(&input, STYLES)
        .replace("<fonts count=\"3\">", "<fonts>")
        .replace("<cellXfs count=\"4\">", "<cellXfs count=\"9\">");
    let input = with_part(&input, STYLES, styles);
    let mut workbook = Workbook::open_from_buffer(&input).unwrap();
    workbook.add_style(&Style::default()).unwrap();
    let output = workbook.save_to_buffer().unwrap();
    assert_same_parts("counts", &input, &output, &[STYLES]);
}

#[test]
fn a_new_sheet_keeps_the_content_of_the_workbook_part() {
    let input = workbook_without_header_image();
    in_every_mode(&input, |mode, mut workbook| {
        workbook.new_sheet("Added").unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&output);
        let xml = part_text(&output, WORKBOOK);
        assert_contains(
            mode,
            &xml,
            &[
                "name=\"Added\"",
                "<customWorkbookView name=\"Review\"",
                "<functionGroup name=\"Reports\"/>",
                "tabRatio=\"700\"",
                "workbookHashValue=\"aGFzaA==\"",
                "chartTrackingRefBase=\"1\"",
            ],
        );
        assert_eq!(xml.matches("<extLst").count(), 1, "{mode}: {xml}");
        assert_eq!(xml.matches("<x15:slicerCaches").count(), 1, "{mode}: {xml}");
        assert!(
            xml.find("slicerCaches").unwrap() < xml.find("chartTrackingRefBase").unwrap(),
            "{mode}: the extensions changed places: {xml}"
        );
    });
}

#[test]
fn the_workbook_lists_exactly_the_slicer_caches_it_has() {
    let input = workbook_without_header_image();
    in_every_mode(&input, |mode, mut workbook| {
        let slicer = SlicerConfig {
            name: "Second".to_string(),
            cell: "P2".to_string(),
            table_name: workbook.get_tables(DATA_SHEET).unwrap()[0].name.clone(),
            column_name: "Region".to_string(),
            caption: None,
            style: None,
            width: None,
            height: None,
            show_caption: None,
            column_count: None,
        };
        workbook.add_slicer(DRAWING_SHEET, &slicer).unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&output);
        let xml = part_text(&output, WORKBOOK);
        assert_eq!(xml.matches("<x14:slicerCache ").count(), 2, "{mode}: {xml}");
        assert_contains(mode, &xml, &["chartTrackingRefBase=\"1\""]);
        // Hydrated for the edit, but not edited.
        assert_same_parts(mode, &input, &output, &[SLICER_CACHE]);

        for name in ["Region", "Second"] {
            workbook.delete_slicer(DRAWING_SHEET, name).unwrap();
        }
        let xml = part_text(&workbook.save_to_buffer().unwrap(), WORKBOOK);
        assert!(!xml.contains("slicerCache"), "{mode}: {xml}");
        assert_contains(mode, &xml, &["chartTrackingRefBase=\"1\""]);
    });
}

fn second_pivot() -> PivotTableConfig {
    PivotTableConfig {
        name: "Second".to_string(),
        source_sheet: PIVOT_SHEET.to_string(),
        source_range: "H20:I21".to_string(),
        target_sheet: PIVOT_SHEET.to_string(),
        target_cell: "H3".to_string(),
        rows: vec![PivotField {
            name: "Kind".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Total".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    }
}

fn add_second_pivot(workbook: &mut Workbook) {
    for (cell, value) in [("H20", "Kind"), ("I20", "Total"), ("H21", "One")] {
        workbook.set_cell_value(PIVOT_SHEET, cell, value).unwrap();
    }
    workbook.set_cell_value(PIVOT_SHEET, "I21", 1.0).unwrap();
    workbook.add_pivot_table(&second_pivot()).unwrap();
}

#[test]
fn another_pivot_table_leaves_the_existing_one_unchanged() {
    // The relationship id of the records is not the one SheetKit writes.
    let mut package = parts(&workbook_without_header_image());
    for path in [PIVOT_CACHE.to_string(), relationship_part(PIVOT_CACHE)] {
        let text = String::from_utf8(package.remove(&path).unwrap()).unwrap();
        package.insert(path, text.replace("rId1", "rId7").into_bytes());
    }
    let input = rezip(&package);
    in_every_mode(&input, |mode, mut workbook| {
        add_second_pivot(&mut workbook);
        let output = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&output);
        assert_same_parts(mode, &input, &output, &PIVOT_PARTS);

        workbook.delete_pivot_table("Second").unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_same_parts(mode, &input, &output, &PIVOT_PARTS);

        workbook.delete_pivot_table("PivotTable1").unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&output);
        let left: Vec<String> = parts(&output)
            .into_keys()
            .filter(|path| path.contains("pivot"))
            .collect();
        assert_eq!(left, Vec::<String>::new(), "{mode}");
    });
}

/// The package with the parts renamed as in `moves`, together with their
/// relationship parts, content types and all references to them.
fn renamed(input: &[u8], moves: &[(&str, &str)]) -> Vec<u8> {
    let source = parts(input);
    let moved = |path: &str| -> String {
        let target = moves.iter().find(|(from, _)| *from == path);
        target.map_or(path, |(_, to)| *to).to_string()
    };
    for (from, _) in moves {
        assert!(source.contains_key(*from), "no part {from}");
    }
    let mut output = BTreeMap::new();
    for (path, content) in &source {
        let Some(owner) = relationship_owner(path) else {
            output.insert(moved(path), content.clone());
            continue;
        };
        let mut xml = String::from(
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
        );
        for relationship in relationships(&source, &owner) {
            let (target, mode) = if relationship.external {
                (relationship.target, " TargetMode=\"External\"")
            } else {
                (format!("/{}", moved(&relationship.target)), "")
            };
            xml.push_str(&format!(
                "<Relationship Id=\"{}\" Type=\"{}\" Target=\"{target}\"{mode}/>",
                relationship.id, relationship.rel_type
            ));
        }
        xml.push_str("</Relationships>");
        output.insert(relationship_part(&moved(&owner)), xml.into_bytes());
    }
    let mut types = part_text(input, CONTENT_TYPES);
    for (index, (from, _)) in moves.iter().enumerate() {
        types = types.replace(&format!("\"/{from}\""), &format!("\"#{index}\""));
    }
    for (index, (_, to)) in moves.iter().enumerate() {
        types = types.replace(&format!("\"#{index}\""), &format!("\"/{to}\""));
    }
    output.insert(CONTENT_TYPES.to_string(), types.into_bytes());
    let output = rezip(&output);
    assert_package_consistent(&output);
    output
}

const UNUSUAL_NAMES: [(&str, &str); 14] = [
    ("xl/comments1.xml", "xl/worksheets/comments1.xml"),
    ("xl/comments2.xml", "xl/charts/notes.xml"),
    ("xl/drawings/vmlDrawing3.vml", "xl/worksheets/legacy.vml"),
    ("xl/threadedComments/threadedComment1.xml", "xl/threads.xml"),
    ("xl/persons/person.xml", "xl/persons/person0.xml"),
    ("xl/tables/table1.xml", "xl/tables/slicers.xml"),
    ("xl/drawings/drawing1.xml", "xl/worksheets/drawing1.xml"),
    ("xl/charts/chart1.xml", "xl/drawings/chart1.xml"),
    ("xl/media/image2.png", "xl/pictures/first.png"),
    ("xl/slicers/slicer1.xml", "xl/tables/slicer1.xml"),
    (SLICER_CACHE, "xl/slicerCache1.xml"),
    (PIVOT_TABLE, "xl/worksheets/pivot1.xml"),
    (PIVOT_CACHE, "xl/pivotCache/pivotCacheRecords1.xml"),
    (PIVOT_RECORDS, "xl/pivotCache/pivotCacheDefinition1.xml"),
];

const SWAPPED_NAMES: [(&str, &str); 4] = [
    ("xl/comments1.xml", "xl/comments2.xml"),
    ("xl/comments2.xml", "xl/comments1.xml"),
    ("xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml"),
    ("xl/worksheets/sheet3.xml", "xl/worksheets/sheet2.xml"),
];

/// Everything the getters return for auxiliary parts.
fn features(workbook: &mut Workbook) -> String {
    let mut found = format!(
        "{:?}\n{:?}\n",
        workbook.get_pivot_tables(),
        workbook.get_persons()
    );
    for sheet in SHEETS {
        // The threads come first: they must not need the notes to be read.
        let threads = workbook.get_threaded_comments(sheet).unwrap();
        let tables = workbook.get_tables(sheet).unwrap();
        let slicers = workbook.get_slicers(sheet).unwrap();
        let cells = workbook.get_picture_cells(sheet).unwrap();
        let pictures: Vec<usize> = cells
            .iter()
            .flat_map(|cell| workbook.get_pictures(sheet, cell).unwrap())
            .map(|picture| picture.data.len())
            .collect();
        let notes = workbook.get_comments(sheet).unwrap();
        found.push_str(&format!(
            "{sheet}: {threads:?} {tables:?} {slicers:?} {cells:?} {pictures:?} {notes:?}\n"
        ));
    }
    found
}

#[test]
fn auxiliary_parts_are_found_under_any_name() {
    let usual = workbook_without_header_image();
    let expected = features(&mut Workbook::open_from_buffer(&usual).unwrap());
    for text in ["Ann", "PivotTable1", "SlicerReport", "\"B2\"", "Sales"] {
        assert!(expected.contains(text), "{text} in {expected}");
    }
    for moves in [&UNUSUAL_NAMES[..], &SWAPPED_NAMES[..]] {
        let input = renamed(&usual, moves);
        in_every_mode(&input, |mode, mut workbook| {
            assert_eq!(features(&mut workbook), expected, "{mode} {moves:?}");
            let output = workbook.save_to_buffer().unwrap();
            assert_package_consistent(&output);
            in_every_mode(&output, |reopened, mut workbook| {
                assert_eq!(features(&mut workbook), expected, "{mode}, then {reopened}");
            });
        });
    }
}

#[test]
fn edits_keep_the_content_of_parts_with_unusual_names() {
    let usual = workbook_without_header_image();
    for moves in [&[][..], &UNUSUAL_NAMES[..], &SWAPPED_NAMES[..]] {
        let input = renamed(&usual, moves);
        in_every_mode(&input, |mode, mut workbook| {
            let context = format!("{mode} {moves:?}");
            let before: Vec<Vec<CommentConfig>> = [NOTES_SHEET, DRAWING_SHEET]
                .map(|sheet| {
                    let mut fresh = Workbook::open_from_buffer(&input).unwrap();
                    fresh.get_comments(sheet).unwrap()
                })
                .to_vec();
            let threads = workbook.get_threaded_comments(NOTES_SHEET).unwrap();
            assert!(!before[0].is_empty() && !threads.is_empty());

            let note = CommentConfig {
                cell: "Y9".to_string(),
                author: "Carol".to_string(),
                text: "new note".to_string(),
            };
            workbook.add_comment(DRAWING_SHEET, &note).unwrap();
            let thread = ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "new thread".to_string(),
                parent_id: None,
            };
            workbook
                .add_threaded_comment(NOTES_SHEET, "Y9", &thread)
                .unwrap();
            let image = ImageConfig {
                data: b"new image".to_vec(),
                format: ImageFormat::Png,
                from_cell: "Y20".to_string(),
                width_px: 64,
                height_px: 64,
            };
            workbook.add_image(DRAWING_SHEET, &image).unwrap();
            add_second_pivot(&mut workbook);

            let output = workbook.save_to_buffer().unwrap();
            assert_package_consistent(&output);
            let mut reopened = Workbook::open_from_buffer(&output).unwrap();
            let notes = reopened.get_comments(DRAWING_SHEET).unwrap();
            assert_eq!(notes.len(), before[1].len() + 1, "{context}");
            assert!(before[1].iter().all(|old| notes.contains(old)), "{context}");
            assert_eq!(
                reopened.get_comments(NOTES_SHEET).unwrap(),
                before[0],
                "{context}"
            );
            let kept = reopened.get_threaded_comments(NOTES_SHEET).unwrap();
            assert_eq!(kept.len(), threads.len() + 1, "{context}");
            assert!(threads.iter().all(|old| kept.contains(old)), "{context}");
            assert_eq!(reopened.get_persons().len(), 2, "{context}");
            let cells = reopened.get_picture_cells(DRAWING_SHEET).unwrap();
            assert!(cells.iter().any(|cell| cell == "Y20"), "{context}");
            assert_eq!(reopened.get_pivot_tables().len(), 2, "{context}");
        });
    }
}

#[test]
fn an_unreadable_part_with_an_unusual_name_is_reported_and_kept() {
    let input = renamed(&workbook_without_header_image(), &UNUSUAL_NAMES);
    let broken = "<comments><authors/><commentList><comment/></commentList></comments>";
    let path = "xl/worksheets/comments1.xml";
    let input = with_part(&input, path, broken);
    in_every_mode(&input, |mode, mut workbook| {
        let result = workbook.get_comments(NOTES_SHEET);
        assert!(
            matches!(&result, Err(Error::XmlDeserialize(message)) if message.contains(path)),
            "{mode}: {result:?}"
        );
        let output = workbook.save_to_buffer().unwrap();
        assert_eq!(part_text(&output, path), broken, "{mode}");
    });
}

#[test]
fn content_that_cannot_be_kept_does_not_stop_a_workbook_from_opening() {
    let deep = format!(
        "<extLst><ext uri=\"{{X}}\">{}{}</ext>",
        "<a>".repeat(200),
        "</a>".repeat(200)
    );
    let mut input = workbook_without_header_image();
    for path in [WORKBOOK, STYLES] {
        let text = part_text(&input, path).replacen("<extLst>", &deep, 1);
        input = with_part(&input, path, text);
    }
    in_every_mode(&input, |mode, mut workbook| {
        assert_eq!(workbook.sheet_names(), SHEETS, "{mode}");
        workbook.new_sheet("Added").unwrap();
        workbook.add_style(&courier()).unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&output);
        let reopened = Workbook::open_from_buffer(&output).unwrap();
        assert_eq!(reopened.sheet_names().len(), 5, "{mode}");
    });
}

#[test]
fn style_and_color_parts_of_a_chart_do_not_block_structural_edits() {
    let input = workbook_without_header_image();
    let chart = "xl/charts/chart1.xml";
    let companions = [
        "xl/charts/style1.xml",
        "xl/charts/colors1.xml",
        "xl/charts/_rels/chart1.xml.rels",
    ];
    in_every_mode(&input, |mode, mut workbook| {
        workbook.insert_rows(NOTES_SHEET, 50, 1).unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_same_parts(mode, &input, &output, &companions);
        assert_contains(mode, &part_text(&output, chart), &["Data!$B$2:$B$4"]);

        workbook.insert_rows(DATA_SHEET, 1, 2).unwrap();
        workbook.insert_cols(DATA_SHEET, "A", 1).unwrap();
        workbook.remove_col(DATA_SHEET, "A").unwrap();
        workbook.duplicate_row(NOTES_SHEET, 1).unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&output);
        assert_same_parts(mode, &input, &output, &companions);
        assert_contains(
            mode,
            &part_text(&output, chart),
            &["Data!$B$3<", "Data!$B$4:$B$6"],
        );
    });
}

#[test]
fn a_chart_that_no_drawing_owns_still_blocks_structural_edits() {
    let input = workbook_without_header_image();
    let chart = part_text(&input, "xl/charts/chart1.xml");
    let mut package = parts(&input);
    let types = part_text(&input, CONTENT_TYPES);
    let types = types.replace(
        "</Types>",
        "<Override PartName=\"/xl/charts/chart9.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/></Types>",
    );
    package.insert(CONTENT_TYPES.to_string(), types.into_bytes());
    package.insert("xl/charts/chart9.xml".to_string(), chart.into_bytes());
    in_every_mode(&rezip(&package), |mode, mut workbook| {
        let result = workbook.insert_rows(NOTES_SHEET, 50, 1);
        assert!(
            matches!(&result, Err(Error::InvalidArgument(message)) if message.contains("chart9.xml")),
            "{mode}: {result:?}"
        );
    });
}
