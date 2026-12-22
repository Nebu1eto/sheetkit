//! What a worksheet keeps when it is saved: content that SheetKit does not
//! model, the extension list, and the parts that its relationships name.

mod support;

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::control::FormControlConfig;
use sheetkit_core::error::Result;
use sheetkit_core::slicer::SlicerConfig;
use sheetkit_core::sparkline::SparklineConfig;
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{
    assert_package_consistent, content_type, part_text, parts, relationships, rezip, with_part,
};
use support::rich_fixture::{rich_workbook, DATA_SHEET, DRAWING_SHEET, NOTES_SHEET, PIVOT_SHEET};
use support::xml_tree::{parse_xml, Element};

const DATA: &str = "xl/worksheets/sheet1.xml";
const NOTES: &str = "xl/worksheets/sheet2.xml";
const DRAWING: &str = "xl/worksheets/sheet3.xml";
const PIVOT: &str = "xl/worksheets/sheet4.xml";
const SPARKLINE_EXT_URI: &str = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
const HEADER_VML: &str = "xl/drawings/vmlDrawing2.vml";

fn options() -> [(&'static str, OpenOptions); 4] {
    let eager_aux = |mode| {
        OpenOptions::new()
            .read_mode(mode)
            .aux_parts(AuxParts::EagerLoad)
    };
    [
        ("lazy", OpenOptions::new().read_mode(ReadMode::Lazy)),
        ("eager", OpenOptions::new().read_mode(ReadMode::Eager)),
        ("lazy-aux", eager_aux(ReadMode::Lazy)),
        ("eager-aux", eager_aux(ReadMode::Eager)),
    ]
}

/// `bytes` with `from`, which must occur once in the part `path`, replaced.
fn replaced(bytes: &[u8], path: &str, from: &str, to: &str) -> Vec<u8> {
    let text = part_text(bytes, path);
    assert_eq!(text.matches(from).count(), 1, "{from} in {path}");
    with_part(bytes, path, text.replace(from, to))
}

/// The rich workbook without the style parts of its chart, which row and column
/// edits do not accept.
fn editable_workbook() -> Vec<u8> {
    let mut input = parts(&rich_workbook());
    input.remove("xl/charts/_rels/chart1.xml.rels");
    let types = input.get_mut("[Content_Types].xml").unwrap();
    let mut text = String::from_utf8(types.clone()).unwrap();
    for (name, kind) in [("style1", "chartstyle"), ("colors1", "chartcolorstyle")] {
        let entry = format!("<Override PartName=\"/xl/charts/{name}.xml\" ContentType=\"application/vnd.ms-office.{kind}+xml\"/>");
        assert!(text.contains(&entry));
        text = text.replace(&entry, "");
    }
    *types = text.into_bytes();
    input.remove("xl/charts/style1.xml");
    input.remove("xl/charts/colors1.xml");
    let input = rezip(&input);
    assert_package_consistent(&input);
    input
}

fn root(bytes: &[u8], path: &str) -> Element {
    parse_xml(part_text(bytes, path).as_bytes()).unwrap_or_else(|error| panic!("{path}: {error}"))
}

fn child_names(root: &Element) -> Vec<&str> {
    root.children
        .iter()
        .map(|child| child.local.as_str())
        .collect()
}

fn children_named<'a>(root: &'a Element, local: &str) -> Vec<&'a Element> {
    root.children
        .iter()
        .filter(|child| child.local == local)
        .collect()
}

/// Extension URIs of the worksheet, in order.
fn extension_uris(root: &Element) -> Vec<String> {
    children_named(root, "extLst")
        .into_iter()
        .flat_map(|list| &list.children)
        .map(|ext| ext.attribute("", "uri").unwrap_or_default().to_string())
        .collect()
}

fn note(cell: &str) -> CommentConfig {
    CommentConfig {
        cell: cell.to_string(),
        author: "Ann".to_string(),
        text: "new note".to_string(),
    }
}

/// Asserts that two saved packages have the same worksheet and note parts.
fn assert_same_sheets(label: &str, input: &[u8], output: &[u8]) {
    let (input, output) = (parts(input), parts(output));
    for path in [DATA, NOTES, DRAWING, PIVOT] {
        assert!(input[path] == output[path], "{label}: {path} was rewritten");
        let sorted = |parts: &BTreeMap<String, Vec<u8>>| {
            let mut found = relationships(parts, path);
            found.sort_by(|left, right| left.id.cmp(&right.id));
            found
        };
        assert_eq!(
            sorted(&input),
            sorted(&output),
            "{label}: relationships of {path}"
        );
    }
}

#[test]
fn a_cell_edit_keeps_every_extension_and_unmodelled_element() -> Result<()> {
    const UNMODELLED: [&str; 12] = [
        "sheetCalcPr",
        "protectedRanges",
        "scenarios",
        "sortState",
        "customSheetViews",
        "phoneticPr",
        "ignoredErrors",
        "legacyDrawingHF",
        "picture",
        "oleObjects",
        "AlternateContent",
        "extLst",
    ];
    let input = rich_workbook();
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        for sheet in [DATA_SHEET, NOTES_SHEET, DRAWING_SHEET, PIVOT_SHEET] {
            workbook.set_cell_value(sheet, "Z9", CellValue::Number(1.0))?;
        }
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        for path in [DATA, NOTES, DRAWING, PIVOT] {
            let (before, after) = (root(&input, path), root(&saved, path));
            assert!(part_text(&saved, path).contains("\"Z9\""));
            assert_eq!(child_names(&after), child_names(&before), "{label}: {path}");
            for name in UNMODELLED {
                assert_eq!(
                    children_named(&after, name),
                    children_named(&before, name),
                    "{label}: {path} {name}"
                );
            }
        }
    }
    Ok(())
}

#[test]
fn reading_leaves_the_sheet_parts_byte_identical() -> Result<()> {
    let input = rich_workbook();
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        assert_same_sheets(label, &input, &workbook.save_to_buffer()?);

        for sheet in [DATA_SHEET, NOTES_SHEET, DRAWING_SHEET, PIVOT_SHEET] {
            workbook.get_comments(sheet)?;
            workbook.get_form_controls(sheet)?;
            workbook.get_tables(sheet)?;
            workbook.get_sparklines(sheet)?;
        }
        let saved = workbook.save_to_buffer()?;
        assert_same_sheets(label, &input, &saved);
        assert_package_consistent(&saved);
    }
    Ok(())
}

/// A workbook with a form control on its only sheet, and a protected range that
/// SheetKit does not model.
fn control_workbook() -> Result<Vec<u8>> {
    let mut workbook = Workbook::new();
    workbook.add_form_control("Sheet1", FormControlConfig::button("B2", "Run"))?;
    let bytes = workbook.save_to_buffer()?;
    Ok(replaced(
        &bytes,
        DATA,
        "<sheetData/>",
        "<sheetData/><protectedRanges><protectedRange name=\"Inputs\" sqref=\"A1\"/></protectedRanges>",
    ))
}

#[test]
fn a_new_note_puts_the_legacy_drawing_before_the_controls() -> Result<()> {
    let input = control_workbook()?;
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.add_comment("Sheet1", &note("D4"))?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        assert_eq!(
            child_names(&root(&saved, DATA)),
            ["sheetData", "protectedRanges", "legacyDrawing", "controls"],
            "{label}"
        );
        let mut reopened = Workbook::open_from_buffer(&saved)?;
        assert_eq!(reopened.get_comments("Sheet1")?.len(), 1);
        assert_eq!(reopened.get_form_controls("Sheet1")?.len(), 1);
    }
    Ok(())
}

#[test]
fn removing_the_last_note_and_control_removes_the_legacy_drawing() -> Result<()> {
    let mut source = Workbook::open_from_buffer(&control_workbook()?)?;
    source.add_comment("Sheet1", &note("D4"))?;
    let input = source.save_to_buffer()?;
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.remove_comment("Sheet1", "D4")?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        assert_eq!(
            child_names(&root(&saved, DATA)),
            ["sheetData", "protectedRanges", "legacyDrawing", "controls"],
            "{label}: the control still needs its drawing"
        );

        let mut workbook = Workbook::open_from_buffer_with_options(&saved, &options)?;
        workbook.delete_form_control("Sheet1", 0)?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        assert_eq!(
            child_names(&root(&saved, DATA)),
            ["sheetData", "protectedRanges"],
            "{label}"
        );
        assert!(relationships(&parts(&saved), DATA).is_empty(), "{label}");
    }
    Ok(())
}

/// The rich workbook with a header image on the sheet with notes, whose
/// relationship comes before or after the one of the notes.
fn header_image_workbook(first: bool) -> Vec<u8> {
    const RELS: &str = "xl/worksheets/_rels/sheet2.xml.rels";
    let input = replaced(
        &editable_workbook(),
        "xl/worksheets/_rels/sheet1.xml.rels",
        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing2.vml\"/>",
        "",
    );
    let input = replaced(&input, DATA, "<legacyDrawingHF r:id=\"rId3\"/>", "");
    let input = replaced(
        &input,
        NOTES,
        "<legacyDrawing r:id=\"rId1\"/>",
        "<legacyDrawing r:id=\"rId1\"/><legacyDrawingHF r:id=\"rId8\"/>",
    );
    let header = "<Relationship Id=\"rId8\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing2.vml\"/>";
    let (from, to) = if first {
        (
            "<Relationship Id=\"rId1\"",
            format!("{header}<Relationship Id=\"rId1\""),
        )
    } else {
        ("</Relationships>", format!("{header}</Relationships>"))
    };
    let input = replaced(&input, RELS, from, &to);
    assert_package_consistent(&input);
    input
}

/// Asserts that the header image and the notes of the sheet with notes keep
/// drawings of their own.
fn assert_header_image(label: &str, input: &[u8], saved: &[u8]) {
    assert_package_consistent(saved);
    let reference = |sheet: &Element, name: &str| {
        let element = children_named(sheet, name)[0];
        element.attributes[0].value.clone()
    };
    let (sheet, all) = (root(saved, NOTES), parts(saved));
    let target = |id: String| {
        let found = relationships(&all, NOTES);
        let relationship = found.into_iter().find(|item| item.id == id);
        relationship
            .unwrap_or_else(|| panic!("{label}: {id}"))
            .target
    };
    assert_eq!(
        target(reference(&sheet, "legacyDrawingHF")),
        HEADER_VML,
        "{label}"
    );
    assert_eq!(
        target(reference(&sheet, "legacyDrawing")),
        "xl/drawings/vmlDrawing3.vml",
        "{label}"
    );
    assert!(all[HEADER_VML] == parts(input)[HEADER_VML], "{label}");
}

#[test]
fn a_header_image_survives_operations_on_the_notes() -> Result<()> {
    type Edit = fn(&mut Workbook) -> Result<()>;
    let read: (&str, Edit) = ("read", |workbook| {
        workbook.get_comments(NOTES_SHEET).map(drop)
    });
    let insert: (&str, Edit) = ("insert", |workbook| workbook.insert_rows(NOTES_SHEET, 1, 1));
    let delete: (&str, Edit) = ("delete a sheet", |workbook| {
        workbook.new_sheet("Other")?;
        workbook.delete_sheet("Other")
    });
    let edit: (&str, Edit) = ("edit", |workbook| {
        workbook.add_comment(NOTES_SHEET, &note("E5"))?;
        workbook.remove_comment(NOTES_SHEET, "A2")
    });
    for (first, edits) in [
        (true, vec![read, insert, delete, edit]),
        (false, vec![read, insert, delete, edit]),
    ] {
        let input = header_image_workbook(first);
        for (name, edit) in edits {
            for (mode, options) in options() {
                let label = format!("{name}, {mode}, header image first: {first}");
                let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
                edit(&mut workbook)?;
                assert_header_image(&label, &input, &workbook.save_to_buffer()?);
            }
        }
    }
    Ok(())
}

/// Two tables on one sheet, of which only the first can be parsed.
fn malformed_table_workbook() -> Vec<u8> {
    let table = |id: u32, column: &str, content: &str| {
        format!(
            "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"{id}\" name=\"T{id}\" displayName=\"T{id}\" ref=\"{column}1:{column}2\"><tableColumns count=\"1\"><tableColumn id=\"1\" name=\"h\"/></tableColumns>{content}</table>"
        )
    };
    let mut input = parts(&Workbook::new().save_to_buffer().unwrap());
    for (path, content) in [
        ("xl/tables/table1.xml", table(1, "A", "")),
        ("xl/tables/table2.xml", table(2, "C", "&undeclared;")),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            ["1", "2"]
                .map(|id| format!("<Relationship Id=\"rId{id}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table{id}.xml\"/>"))
                .concat(),
        ),
    ] {
        let content = if path.ends_with(".rels") {
            format!("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{content}</Relationships>")
        } else {
            content
        };
        input.insert(path.to_string(), content.into_bytes());
    }
    let types = ["1", "2"]
        .map(|id| format!("<Override PartName=\"/xl/tables/table{id}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>"))
        .concat();
    let input = replaced(
        &rezip(&input),
        "[Content_Types].xml",
        "</Types>",
        &format!("{types}</Types>"),
    );
    replaced(
        &input,
        DATA,
        "</worksheet>",
        "<tableParts count=\"2\"><tablePart r:id=\"rId1\"/><tablePart r:id=\"rId2\"/></tableParts></worksheet>",
    )
}

#[test]
fn a_malformed_table_keeps_its_links_next_to_a_valid_one() -> Result<()> {
    let input = malformed_table_workbook();
    for (label, options) in options() {
        for edit in [false, true] {
            let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
            if edit {
                workbook.set_cell_value("Sheet1", "F1", CellValue::Number(1.0))?;
            }
            let saved = workbook.save_to_buffer()?;
            assert_package_consistent(&saved);
            let (before, after) = (parts(&input), parts(&saved));
            for path in ["xl/tables/table1.xml", "xl/tables/table2.xml"] {
                assert!(before[path] == after[path], "{label}: {path}");
                assert_eq!(content_type(&before, path), content_type(&after, path));
            }
            assert_eq!(relationships(&before, DATA), relationships(&after, DATA));
            let sheet = root(&saved, DATA);
            let list = children_named(&sheet, "tableParts")[0];
            let ids: Vec<&str> = list
                .children
                .iter()
                .map(|part| part.attributes[0].value.as_str())
                .collect();
            assert_eq!(ids, ["rId1", "rId2"], "{label}");
        }
    }
    Ok(())
}

#[test]
fn malformed_notes_keep_their_links_next_to_a_valid_drawing() -> Result<()> {
    const COMMENTS: &str = "xl/comments1.xml";
    let input = replaced(
        &rich_workbook(),
        COMMENTS,
        "</comments>",
        "&undeclared;</comments>",
    );
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        assert_same_sheets(label, &input, &workbook.save_to_buffer()?);

        workbook.set_cell_value(NOTES_SHEET, "F1", CellValue::Number(1.0))?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        for path in [COMMENTS, "xl/drawings/vmlDrawing3.vml"] {
            assert!(
                parts(&saved)[path] == parts(&input)[path],
                "{label}: {path}"
            );
        }
        let names = |bytes: &[u8]| child_names(&root(bytes, NOTES)).join(" ");
        assert_eq!(names(&saved), names(&input), "{label}");
    }
    Ok(())
}

#[test]
fn a_nested_extension_list_stays_in_an_original_sparkline_group() -> Result<()> {
    let input = replaced(
        &rich_workbook(),
        DATA,
        "</x14:sparklines></x14:sparklineGroup>",
        "</x14:sparklines><extLst><ext uri=\"{NESTED}\"><x14:id>kept</x14:id></ext></extLst></x14:sparklineGroup>",
    );
    let before = root(&input, DATA);
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        let sparklines = workbook.get_sparklines(DATA_SHEET)?;
        assert_eq!(sparklines.len(), 1, "{label}");
        workbook.set_cell_value(DATA_SHEET, "Z9", CellValue::Number(1.0))?;
        workbook.add_comment(DATA_SHEET, &note("D9"))?;
        let saved = workbook.save_to_buffer()?;
        let after = root(&saved, DATA);
        assert_eq!(
            children_named(&after, "extLst"),
            children_named(&before, "extLst"),
            "{label}"
        );
        let reopened = Workbook::open_from_buffer(&saved)?;
        assert_eq!(reopened.get_sparklines(DATA_SHEET)?, sparklines, "{label}");
    }
    Ok(())
}

#[test]
fn sparkline_edits_replace_only_the_sparkline_extension() -> Result<()> {
    let input = rich_workbook();
    let before = root(&input, DATA);
    let uris = extension_uris(&before);
    let others = |sheet: &Element| -> Vec<Element> {
        let list = children_named(sheet, "extLst")[0].children.iter();
        list.filter(|ext| ext.attribute("", "uri") != Some(SPARKLINE_EXT_URI))
            .cloned()
            .collect()
    };
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.add_sparkline(DATA_SHEET, &SparklineConfig::new("Data!D1:D3", "G2"))?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let after = root(&saved, DATA);
        assert_eq!(extension_uris(&after), uris, "{label}");
        assert_eq!(others(&after), others(&before), "{label}");
        let locations: Vec<String> = Workbook::open_from_buffer(&saved)?
            .get_sparklines(DATA_SHEET)?
            .into_iter()
            .map(|sparkline| sparkline.location)
            .collect();
        assert_eq!(locations, ["C2", "G2"], "{label}");

        for location in ["C2", "G2"] {
            workbook.remove_sparkline(DATA_SHEET, location)?;
        }
        let after = root(&workbook.save_to_buffer()?, DATA);
        assert_eq!(others(&after), others(&before), "{label}");
        assert_eq!(extension_uris(&after).len(), uris.len() - 1, "{label}");
    }
    Ok(())
}

#[test]
fn sparklines_follow_rows_inserted_on_another_sheet() -> Result<()> {
    let input = replaced(
        &editable_workbook(),
        PIVOT,
        "<xm:f>Pivot!B4:B5</xm:f>",
        "<xm:f>Data!B2:B4</xm:f>",
    );
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.insert_rows(DATA_SHEET, 1, 2)?;
        let saved = workbook.save_to_buffer()?;
        let sheet = part_text(&saved, PIVOT);
        assert!(
            sheet.contains("<xm:f>Data!B4:B6</xm:f>"),
            "{label}: {sheet}"
        );
        assert!(
            sheet.contains("<x14:colorHigh rgb=\"FFD00000\"/>"),
            "{label}"
        );
    }
    Ok(())
}

#[test]
fn an_edit_of_a_sheet_left_out_at_open_keeps_its_extensions() -> Result<()> {
    let input = rich_workbook();
    let expected = extension_uris(&root(&input, DATA));
    for (label, options) in options() {
        let options = options.sheets(vec![NOTES_SHEET.to_string()]);
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        assert_eq!(workbook.get_sparklines(DATA_SHEET)?.len(), 1, "{label}");
        workbook.set_cell_value(DATA_SHEET, "Z9", CellValue::Number(1.0))?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        assert_eq!(extension_uris(&root(&saved, DATA)), expected, "{label}");
        assert!(parts(&saved)[PIVOT] == parts(&input)[PIVOT], "{label}");
    }
    Ok(())
}

#[test]
fn a_slicer_added_to_an_unread_sheet_joins_the_existing_one() -> Result<()> {
    let input = rich_workbook();
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.add_slicer(
            DRAWING_SHEET,
            &SlicerConfig {
                name: "Amounts".to_string(),
                cell: "P1".to_string(),
                table_name: "Sales".to_string(),
                column_name: "Amount".to_string(),
                caption: None,
                style: None,
                width: None,
                height: None,
                show_caption: None,
                column_count: None,
            },
        )?;
        let saved = workbook.save_to_buffer()?;
        let mut listed = Vec::new();
        root(&saved, DRAWING).walk(&mut |element| {
            if element.local == "slicer" {
                listed.push(element.attributes[0].value.clone());
            }
        });
        let linked: Vec<String> = relationships(&parts(&saved), DRAWING)
            .into_iter()
            .filter(|relationship| relationship.rel_type.ends_with("/slicer"))
            .map(|relationship| relationship.id)
            .collect();
        assert_eq!(linked.len(), 2, "{label}");
        assert_eq!(listed, linked, "{label}");
    }
    Ok(())
}

#[test]
fn unchanged_notes_are_written_from_their_source() -> Result<()> {
    let input = editable_workbook();
    let mut workbook = Workbook::open_from_buffer(&input)?;
    // Loads the notes to move them, but there are none below the new row.
    workbook.insert_rows(NOTES_SHEET, 50, 1)?;
    workbook.set_cell_value(NOTES_SHEET, "F1", CellValue::Number(1.0))?;
    let saved = workbook.save_to_buffer()?;
    assert_package_consistent(&saved);
    for path in ["xl/comments1.xml", "xl/drawings/vmlDrawing3.vml"] {
        assert!(parts(&saved)[path] == parts(&input)[path], "{path}");
    }
    Ok(())
}

#[test]
fn threads_and_persons_keep_their_part_names() -> Result<()> {
    const THREADS: &str = "xl/threadedComments/threadedComment1.xml";
    const PERSONS: &str = "xl/persons/people.xml";
    let types = "[Content_Types].xml";
    let mut input = parts(&rich_workbook());
    let persons = input.remove("xl/persons/person.xml").unwrap();
    input.insert(PERSONS.to_string(), persons);
    let input = replaced(
        &rezip(&input),
        types,
        "/xl/persons/person.xml",
        "/xl/persons/people.xml",
    );
    let renamed = replaced(
        &input,
        "xl/_rels/workbook.xml.rels",
        "persons/person.xml",
        "persons/people.xml",
    );
    assert_package_consistent(&renamed);

    let eager_aux = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let thread = ThreadedCommentInput {
        author: "Ann".to_string(),
        text: "new thread".to_string(),
        parent_id: None,
    };
    for edit in [false, true] {
        let mut workbook = Workbook::open_from_buffer_with_options(&renamed, &eager_aux)?;
        if edit {
            workbook.add_threaded_comment(NOTES_SHEET, "F9", &thread)?;
            workbook.add_threaded_comment(PIVOT_SHEET, "F9", &thread)?;
        }
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let all = parts(&saved);
        assert!(all.contains_key(PERSONS) && !all.contains_key("xl/persons/person.xml"));
        let target = |sheet: &str| -> Vec<(String, String)> {
            relationships(&all, sheet)
                .into_iter()
                .filter(|relationship| relationship.rel_type.ends_with("/threadedComment"))
                .map(|relationship| (relationship.id, relationship.target))
                .collect()
        };
        assert_eq!(target(NOTES), [("rId3".to_string(), THREADS.to_string())]);
        assert_eq!(target(PIVOT).len(), usize::from(edit));
    }
    Ok(())
}

#[test]
fn a_copied_sheet_keeps_unmodelled_content_and_names_only_its_own_parts() -> Result<()> {
    let input = replaced(
        &control_workbook()?,
        DATA,
        "<legacyDrawing",
        "<ignoredErrors><ignoredError sqref=\"A1\" numberStoredAsText=\"1\"/></ignoredErrors><legacyDrawing",
    );
    let input = replaced(
        &input,
        DATA,
        "</controls>",
        "</controls><webPublishItems r:id=\"rId1\"/><extLst><ext uri=\"{PLAIN}\"/><ext uri=\"{LINKED}\"><part r:id=\"rId1\"/></ext></extLst>",
    );
    for (label, options) in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        // With AuxParts::EagerLoad, a copy needs the controls to be read before.
        workbook.get_form_controls("Sheet1")?;
        workbook.copy_sheet("Sheet1", "Copy")?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let copy = root(&saved, NOTES);
        assert_eq!(
            child_names(&copy),
            [
                "sheetData",
                "protectedRanges",
                "ignoredErrors",
                "legacyDrawing",
                "controls",
                "extLst"
            ],
            "{label}"
        );
        assert_eq!(extension_uris(&copy), ["{PLAIN}"], "{label}");
        assert_eq!(
            extension_uris(&root(&saved, DATA)),
            ["{PLAIN}", "{LINKED}"],
            "{label}"
        );
    }
    Ok(())
}
