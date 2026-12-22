//! Notes and threaded comments: which cell a reference names, what an edit of
//! one note leaves alone, the structure of a thread, and the person list.

use sheetkit_core::comment::CommentConfig;
use sheetkit_core::control::FormControlConfig;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::threaded_comment::{PersonInput, ThreadedCommentInput};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};

mod support;

use support::package::{assert_package_consistent, part_text, parts, relationships, rezip};
use support::rich_fixture::{rich_workbook, NOTES_SHEET};

const NOTES: &str = "xl/worksheets/sheet2.xml";
const COMMENTS: &str = "xl/comments1.xml";
const NOTES_VML: &str = "xl/drawings/vmlDrawing3.vml";
const THREADS: &str = "xl/threadedComments/threadedComment1.xml";
const PERSONS: &str = "xl/persons/person.xml";
/// The root and the reply of the thread on C3 in the rich workbook.
const ROOT: &str = "{00000000-0000-0000-0000-000000000011}";
const REPLY: &str = "{00000000-0000-0000-0000-000000000012}";

fn modes() -> [(&'static str, OpenOptions); 3] {
    let eager = || OpenOptions::new().read_mode(ReadMode::Eager);
    [
        ("lazy", OpenOptions::new().read_mode(ReadMode::Lazy)),
        ("eager", eager().aux_parts(AuxParts::Deferred)),
        ("eager-aux", eager().aux_parts(AuxParts::EagerLoad)),
    ]
}

/// `bytes` with every `from` in the part at `path` replaced by `to`.
fn replaced(bytes: &[u8], path: &str, from: &str, to: &str) -> Vec<u8> {
    let text = part_text(bytes, path);
    assert!(text.contains(from), "{path}: {from}");
    support::package::with_part(bytes, path, text.replace(from, to))
}

/// `bytes` with a part renamed, also where `owner` and the content types name it.
fn renamed(bytes: &[u8], owner: &str, from: &str, to: &str) -> Vec<u8> {
    let mut all = parts(bytes);
    let relationship_part = support::package::relationship_part;
    for (from, to) in [
        (from.to_string(), to.to_string()),
        (relationship_part(from), relationship_part(to)),
    ] {
        if let Some(content) = all.remove(&from) {
            all.insert(to, content);
        }
    }
    let bytes = rezip(&all);
    let relationships = relationship_part(owner);
    let text = part_text(&bytes, &relationships);
    let target = relationships_target(&text, from.rsplit('/').next().unwrap());
    let bytes = replaced(&bytes, &relationships, &target, &format!("/{to}"));
    let types = part_text(&bytes, "[Content_Types].xml");
    support::package::with_part(
        &bytes,
        "[Content_Types].xml",
        types.replace(&format!("/{from}"), &format!("/{to}")),
    )
}

/// The relationship target in `xml` that ends with `file`.
fn relationships_target(xml: &str, file: &str) -> String {
    xml.split("Target=\"")
        .filter_map(|rest| rest.split('"').next())
        .find(|target| target.ends_with(file))
        .unwrap()
        .to_string()
}

fn note(cell: &str, text: &str) -> CommentConfig {
    CommentConfig {
        cell: cell.to_string(),
        author: "Ann".to_string(),
        text: text.to_string(),
    }
}

fn thread(text: &str, parent_id: Option<&str>) -> ThreadedCommentInput {
    ThreadedCommentInput {
        author: "Ann".to_string(),
        text: text.to_string(),
        parent_id: parent_id.map(str::to_string),
    }
}

fn person(name: &str) -> PersonInput {
    PersonInput {
        display_name: name.to_string(),
        user_id: Some(format!("{name}@example.com")),
        provider_id: Some("AD".to_string()),
    }
}

/// The `v:shape` elements of a VML drawing.
fn shapes(vml: &str) -> Vec<&str> {
    vml.split("<v:shape ")
        .skip(1)
        .map(|rest| rest.split("</v:shape>").next().unwrap())
        .collect()
}

/// How many note shapes stand for the cell at a zero-based row and column.
fn shapes_at(vml: &str, row: u32, column: u32) -> usize {
    let place = [
        format!("<x:Row>{row}</x:Row>"),
        format!("<x:Column>{column}</x:Column>"),
    ];
    shapes(vml)
        .iter()
        .filter(|shape| place.iter().all(|text| shape.contains(text)))
        .count()
}

fn names(workbook: &Workbook) -> Vec<String> {
    let persons = workbook.get_persons().into_iter();
    persons.map(|person| person.display_name).collect()
}

#[test]
fn every_form_of_a_reference_names_the_same_cell() -> Result<()> {
    let mut workbook = Workbook::new();
    for (cell, text) in [("A1", "one"), ("a1", "two"), ("$A$1", "three")] {
        workbook.add_comment("Sheet1", &note(cell, text))?;
    }
    assert_eq!(workbook.get_comments("Sheet1")?, [note("A1", "three")]);
    let error = workbook.add_threaded_comment("Sheet1", "a1", &thread("text", None));
    assert!(matches!(error, Err(Error::InvalidArgument(_))), "{error:?}");
    workbook.remove_comment("Sheet1", "$a$1")?;
    assert!(workbook.get_comments("Sheet1")?.is_empty());

    let id = workbook.add_threaded_comment("Sheet1", "$b$2", &thread("root", None))?;
    workbook.add_threaded_comment("Sheet1", "b2", &thread("reply", Some(&id)))?;
    let found = workbook.get_threaded_comments_by_cell("Sheet1", "B$2")?;
    assert_eq!(found.len(), 2);
    assert!(found.iter().all(|comment| comment.cell_ref == "B2"));
    for result in [
        workbook.add_comment("Sheet1", &note("b2", "note")),
        workbook.remove_comment("Sheet1", "$B$2"),
    ] {
        assert!(
            matches!(result, Err(Error::InvalidArgument(_))),
            "{result:?}"
        );
    }
    Ok(())
}

#[test]
fn text_that_is_not_a_cell_is_refused() -> Result<()> {
    let mut workbook = Workbook::new();
    for cell in ["not a cell", "", "A0", "A1:B2", "XFE1"] {
        let input = thread("text", None);
        for result in [
            workbook.add_comment("Sheet1", &note(cell, "text")),
            workbook.remove_comment("Sheet1", cell),
            workbook
                .add_threaded_comment("Sheet1", cell, &input)
                .map(drop),
            workbook
                .get_threaded_comments_by_cell("Sheet1", cell)
                .map(drop),
        ] {
            assert!(
                matches!(result, Err(Error::InvalidCellReference(_))),
                "{cell:?}: {result:?}"
            );
        }
    }
    assert!(workbook.get_comments("Sheet1")?.is_empty());
    Ok(())
}

/// Version 1.2 stored references as the caller wrote them.
#[test]
fn a_stored_reference_in_another_form_is_found() -> Result<()> {
    let input = replaced(&rich_workbook(), COMMENTS, "ref=\"A2\"", "ref=\"$a$2\"");
    let input = replaced(&input, THREADS, "ref=\"C3\"", "ref=\"c3\"");
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        let thread = workbook.get_threaded_comments_by_cell(NOTES_SHEET, "C3")?;
        assert_eq!(thread.len(), 2, "{mode}");
        workbook.remove_comment(NOTES_SHEET, "A2")?;
        let cells: Vec<String> = workbook
            .get_comments(NOTES_SHEET)?
            .into_iter()
            .map(|comment| comment.cell)
            .collect();
        assert!(!cells.contains(&"$a$2".to_string()), "{mode}: {cells:?}");
        let vml = part_text(&workbook.save_to_buffer()?, NOTES_VML);
        assert_eq!(shapes_at(&vml, 1, 0), 0, "{mode}");
    }
    Ok(())
}

#[test]
fn an_edit_of_one_note_leaves_the_others_alone() -> Result<()> {
    let input = rich_workbook();
    let before = part_text(&input, NOTES_VML);
    let (first, second, twin) = match shapes(&before)[..] {
        [first, second, twin] => (first, second, twin),
        _ => panic!("the fixture has three note shapes"),
    };
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.add_comment(NOTES_SHEET, &note("D9", "new"))?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let vml = part_text(&saved, NOTES_VML);
        assert_eq!(shapes(&vml)[..3], [first, second, twin], "{mode}");
        assert_eq!(shapes(&vml).len(), 4, "{mode}");
        assert!(shapes(&vml)[3].contains("id=\"_x0000_s3076\""), "{mode}");
        assert_eq!(shapes_at(&vml, 8, 3), 1, "{mode}");
        let comments = part_text(&saved, COMMENTS);
        for kept in ["<i/>", "<u/>", "FFFF0000", "Tahoma", "Arial"] {
            assert!(comments.contains(kept), "{mode}: {kept}");
        }

        let mut workbook = Workbook::open_from_buffer_with_options(&saved, &options)?;
        workbook.remove_comment(NOTES_SHEET, "A2")?;
        workbook.remove_comment(NOTES_SHEET, "D9")?;
        workbook.add_comment(NOTES_SHEET, &note("A1", "other text"))?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let vml = part_text(&saved, NOTES_VML);
        assert_eq!(shapes(&vml), [first, twin], "{mode}");
    }
    Ok(())
}

#[test]
fn a_thread_edit_keeps_the_note_shapes() -> Result<()> {
    let input = rich_workbook();
    let before = part_text(&input, NOTES_VML);
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.add_threaded_comment(NOTES_SHEET, "C3", &thread("late", Some(ROOT)))?;
        let saved = workbook.save_to_buffer()?;
        assert_eq!(part_text(&saved, NOTES_VML), before, "{mode}: reply");

        workbook.delete_threaded_comment(NOTES_SHEET, ROOT)?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let vml = part_text(&saved, NOTES_VML);
        assert_eq!(shapes(&vml), shapes(&before)[..2], "{mode}: delete");
    }
    Ok(())
}

#[test]
fn notes_next_to_a_form_control_keep_their_shapes() -> Result<()> {
    const VML: &str = "xl/drawings/vmlDrawing1.vml";
    let mut source = Workbook::new();
    source.add_form_control("Sheet1", FormControlConfig::button("B2", "Run"))?;
    source.add_comment("Sheet1", &note("D4", "first"))?;
    let input = replaced(
        &source.save_to_buffer()?,
        VML,
        "fillcolor=\"#ffffe1\"",
        "fillcolor=\"#c0ffc0\"",
    );
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.add_comment("Sheet1", &note("D9", "second"))?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let (before, vml) = (part_text(&input, VML), part_text(&saved, VML));
        for shape in shapes(&before) {
            assert!(shapes(&vml).contains(&shape), "{mode}: {shape}");
        }
        assert_eq!(shapes(&vml).len(), 3, "{mode}");
        let mut reopened = Workbook::open_from_buffer(&saved)?;
        assert_eq!(reopened.get_form_controls("Sheet1")?.len(), 1, "{mode}");
    }
    Ok(())
}

#[test]
fn note_shapes_without_a_cell_are_all_drawn_again() -> Result<()> {
    let input = replaced(&rich_workbook(), NOTES_VML, "<x:Row>1</x:Row>", "");
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.set_cell_value(NOTES_SHEET, "A1", 5.0)?;
        let saved = workbook.save_to_buffer()?;
        assert_eq!(
            part_text(&saved, NOTES_VML),
            part_text(&input, NOTES_VML),
            "{mode}: the notes did not change"
        );

        workbook.add_comment(NOTES_SHEET, &note("D9", "new"))?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let vml = part_text(&saved, NOTES_VML);
        assert_eq!(shapes(&vml).len(), 4, "{mode}");
        for (row, column) in [(0, 0), (1, 0), (2, 2), (8, 3)] {
            assert_eq!(shapes_at(&vml, row, column), 1, "{mode}: {row} {column}");
        }
    }
    Ok(())
}

/// The rich workbook with a header image on the sheet with notes, where both
/// drawings have names that do not tell what they are.
fn unusual_vml_names() -> Vec<u8> {
    const DATA: &str = "xl/worksheets/sheet1.xml";
    const HEADER: &str = "xl/drawings/vmlDrawing2.vml";
    let input = rich_workbook();
    let data_rels = support::package::relationship_part(DATA);
    let header = part_text(&input, &data_rels)
        .split("<Relationship ")
        .find(|relationship| relationship.contains("vmlDrawing2.vml"))
        .and_then(|relationship| relationship.split("/>").next())
        .map(|relationship| format!("<Relationship {relationship}/>"))
        .unwrap();
    let input = replaced(&input, &data_rels, &header, "");
    let input = replaced(&input, DATA, "<legacyDrawingHF r:id=\"rId3\"/>", "");
    let input = replaced(
        &input,
        NOTES,
        "<legacyDrawing r:id=\"rId1\"/>",
        "<legacyDrawing r:id=\"rId1\"/><legacyDrawingHF r:id=\"rId8\"/>",
    );
    let input = replaced(
        &input,
        &support::package::relationship_part(NOTES),
        "</Relationships>",
        &format!("{}</Relationships>", header.replace("rId3", "rId8")),
    );
    let input = renamed(&input, NOTES, NOTES_VML, "xl/legacy/notes.vml");
    let input = renamed(&input, NOTES, HEADER, "xl/legacy/header.vml");
    assert_package_consistent(&input);
    input
}

#[test]
fn notes_next_to_a_header_image_keep_a_drawing_with_an_unusual_name() -> Result<()> {
    let input = unusual_vml_names();
    let before = part_text(&input, "xl/legacy/notes.vml");
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.set_cell_value(NOTES_SHEET, "A1", 5.0)?;
        let cell_only = workbook.save_to_buffer()?;
        workbook.add_comment(NOTES_SHEET, &note("D9", "new"))?;
        let with_note = workbook.save_to_buffer()?;
        for (saved, added) in [(cell_only, 0), (with_note, 1)] {
            let label = format!("{mode}, {added} notes added");
            assert_package_consistent(&saved);
            let all = parts(&saved);
            let drawings: Vec<String> = relationships(&all, NOTES)
                .into_iter()
                .filter(|relationship| relationship.rel_type.ends_with("/vmlDrawing"))
                .map(|relationship| relationship.target)
                .collect();
            assert_eq!(
                drawings,
                ["xl/legacy/notes.vml", "xl/legacy/header.vml"],
                "{label}"
            );
            assert!(
                all["xl/legacy/header.vml"] == parts(&input)["xl/legacy/header.vml"],
                "{label}"
            );
            let vml = part_text(&saved, "xl/legacy/notes.vml");
            assert_eq!(shapes(&vml).len(), 3 + added, "{label}");
            assert_eq!(shapes(&vml)[..3], shapes(&before), "{label}");
        }
    }
    Ok(())
}

#[test]
fn a_cell_has_one_thread_with_one_level_of_replies() -> Result<()> {
    let mut workbook = Workbook::new();
    let root = workbook.add_threaded_comment("Sheet1", "A1", &thread("root", None))?;
    let other = workbook.add_threaded_comment("Sheet1", "B2", &thread("other", None))?;
    let persons = workbook.get_persons();
    let mut stranger = thread("second root", None);
    stranger.author = "Stranger".to_string();
    for (cell, input) in [
        ("A1", stranger.clone()),
        (
            "B2",
            ThreadedCommentInput {
                parent_id: Some(root.clone()),
                ..stranger
            },
        ),
    ] {
        let result = workbook.add_threaded_comment("Sheet1", cell, &input);
        assert!(
            matches!(result, Err(Error::InvalidArgument(_))),
            "{cell}: {result:?}"
        );
    }
    assert_eq!(workbook.get_persons(), persons);

    let reply = workbook.add_threaded_comment("Sheet1", "A1", &thread("reply", Some(&root)))?;
    workbook.add_threaded_comment("Sheet1", "A1", &thread("nested", Some(&reply)))?;
    let comments = workbook.get_threaded_comments_by_cell("Sheet1", "A1")?;
    let parents: Vec<Option<&str>> = comments
        .iter()
        .map(|comment| comment.parent_id.as_deref())
        .collect();
    assert_eq!(parents, [None, Some(root.as_str()), Some(root.as_str())]);

    workbook.delete_threaded_comment("Sheet1", &root)?;
    let left = workbook.get_threaded_comments("Sheet1")?;
    assert_eq!(left.len(), 1);
    assert_eq!(left[0].id, other);
    Ok(())
}

#[test]
fn nested_replies_of_a_file_belong_to_the_root() -> Result<()> {
    let nested = "{00000000-0000-0000-0000-000000000013}";
    let input = replaced(
        &rich_workbook(),
        THREADS,
        "</ThreadedComments>",
        &format!(
            "<threadedComment ref=\"C3\" dT=\"2024-01-03T10:20:30.40\" personId=\"{{00000000-0000-0000-0000-000000000001}}\" id=\"{nested}\" parentId=\"{REPLY}\"><text>nested</text></threadedComment></ThreadedComments>"
        ),
    );
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        let id = workbook.add_threaded_comment(NOTES_SHEET, "C3", &thread("x", Some(nested)))?;
        let comments = workbook.get_threaded_comments(NOTES_SHEET)?;
        let added = comments.iter().find(|comment| comment.id == id).unwrap();
        assert_eq!(added.parent_id.as_deref(), Some(ROOT), "{mode}");

        workbook.delete_threaded_comment(NOTES_SHEET, ROOT)?;
        assert!(workbook.get_threaded_comments(NOTES_SHEET)?.is_empty());
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        assert!(!parts(&saved).contains_key(THREADS), "{mode}");
    }
    Ok(())
}

#[test]
fn a_person_is_saved_without_a_thread() -> Result<()> {
    let mut workbook = Workbook::new();
    let id = workbook.add_person(&person("Cleo"));
    let saved = workbook.save_to_buffer()?;
    assert_package_consistent(&saved);
    assert!(parts(&saved).contains_key(PERSONS));
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&saved, &options)?;
        let persons = workbook.get_persons();
        assert_eq!(persons.len(), 1, "{mode}");
        assert_eq!(persons[0].id, id, "{mode}");
        assert_eq!(persons[0].user_id.as_deref(), Some("Cleo@example.com"));
        workbook.set_cell_value("Sheet1", "A1", 1.0)?;
        let again = Workbook::open_from_buffer(&workbook.save_to_buffer()?)?;
        assert_eq!(again.get_persons(), persons, "{mode}");
    }
    Ok(())
}

#[test]
fn an_added_person_joins_the_persons_of_the_file() -> Result<()> {
    const PEOPLE: &str = "xl/persons/people.xml";
    const MOVED: &str = "xl/threadedComments/threadedComment7.xml";
    let input = renamed(&rich_workbook(), "xl/workbook.xml", PERSONS, PEOPLE);
    let input = renamed(&input, NOTES, THREADS, MOVED);
    assert_package_consistent(&input);
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        let ann = workbook.add_person(&person("Ann"));
        assert_eq!(ann, "{00000000-0000-0000-0000-000000000001}", "{mode}");
        workbook.add_person(&person("Cleo"));
        assert_eq!(names(&workbook), ["Ann", "Bob", "Cleo"], "{mode}");
        let person_only = workbook.save_to_buffer()?;
        workbook.add_threaded_comment(NOTES_SHEET, "F9", &thread("new", None))?;
        let with_thread = workbook.save_to_buffer()?;
        for (saved, threads) in [(person_only, 2), (with_thread, 3)] {
            assert_package_consistent(&saved);
            let all = parts(&saved);
            assert!(all.contains_key(PEOPLE) && !all.contains_key(PERSONS));
            assert!(all.contains_key(MOVED) && !all.contains_key(THREADS));
            let reopened = Workbook::open_from_buffer(&saved)?;
            assert_eq!(names(&reopened), ["Ann", "Bob", "Cleo"], "{mode}");
            let comments = reopened.get_threaded_comments(NOTES_SHEET)?;
            assert_eq!(comments.len(), threads, "{mode}");
            assert_eq!(comments[0].author, "Ann", "{mode}");
        }
    }
    Ok(())
}

#[test]
fn an_unreadable_person_list_is_reported_and_kept() -> Result<()> {
    let input = replaced(&rich_workbook(), PERSONS, "<person ", "<person <");
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        let result = workbook.try_add_person(&person("Cleo"));
        assert!(
            matches!(&result, Err(Error::XmlDeserialize(message)) if message.contains(PERSONS)),
            "{mode}: {result:?}"
        );
        workbook.add_person(&person("Cleo"));
        let saved = workbook.save_to_buffer()?;
        assert_eq!(
            part_text(&saved, PERSONS),
            part_text(&input, PERSONS),
            "{mode}"
        );
        assert_package_consistent(&saved);
    }
    Ok(())
}

#[test]
fn a_copied_thread_keeps_the_persons_of_the_file() -> Result<()> {
    // copy_sheet finds a loaded drawing only by a content type of its own.
    let input = replaced(
        &rich_workbook(),
        "[Content_Types].xml",
        "</Types>",
        &format!("<Override PartName=\"/{NOTES_VML}\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/></Types>"),
    );
    for (mode, options) in modes() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.copy_sheet(NOTES_SHEET, "Copy")?;
        let saved = workbook.save_to_buffer()?;
        assert_package_consistent(&saved);
        let reopened = Workbook::open_from_buffer(&saved)?;
        assert_eq!(names(&reopened), ["Ann", "Bob"], "{mode}");
        let copied = reopened.get_threaded_comments("Copy")?;
        assert_eq!(copied.len(), 2, "{mode}");
        assert_eq!(copied[0].author, "Ann", "{mode}");
    }
    Ok(())
}
