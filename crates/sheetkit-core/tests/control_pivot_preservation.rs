//! What form controls, VML drawings and pivot tables keep and lose when one of
//! them is added or deleted.

mod support;

use std::collections::BTreeMap;

use sheetkit_core::comment::CommentConfig;
use sheetkit_core::control::{FormControlConfig, FormControlType};
use sheetkit_core::error::{Error, Result};
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{
    assert_package_consistent, edit_part, part_text, parts, relationships, replaced, replaced_once,
    with_part, with_parts,
};
use support::rich_fixture::{rich_workbook, DATA_SHEET};
use support::xml_tree::{parse_xml, Element};

const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const EXCEL_NS: &str = "urn:schemas-microsoft-com:office:excel";
const RELATIONSHIPS_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET: &str = "xl/worksheets/sheet1.xml";
const SHEET_RELS: &str = "xl/worksheets/_rels/sheet1.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const VML: &str = "xl/drawings/vmlDrawing1.vml";

/// Every way to open a workbook, with a name for messages.
fn options() -> [(&'static str, OpenOptions); 4] {
    let options =
        |read_mode, aux_parts| OpenOptions::new().read_mode(read_mode).aux_parts(aux_parts);
    [
        ("lazy", options(ReadMode::Lazy, AuxParts::Deferred)),
        ("eager", options(ReadMode::Eager, AuxParts::Deferred)),
        ("lazy-aux", options(ReadMode::Lazy, AuxParts::EagerLoad)),
        ("eager-aux", options(ReadMode::Eager, AuxParts::EagerLoad)),
    ]
}

fn open(bytes: &[u8], options: &OpenOptions) -> Workbook {
    Workbook::open_from_buffer_with_options(bytes, options).unwrap()
}

/// Panics unless every XML and VML part is namespace-well-formed and the parts,
/// relationships and content types agree.
fn assert_sound(bytes: &[u8], context: &str) {
    for (path, content) in parts(bytes) {
        let is_markup = [".xml", ".rels", ".vml"]
            .iter()
            .any(|end| path.ends_with(end));
        if let (true, Err(error)) = (is_markup, parse_xml(&content)) {
            let text = String::from_utf8_lossy(&content);
            panic!("{context}: {path} is not namespace-well-formed: {error}\n{text}");
        }
    }
    assert_package_consistent(bytes);
}

/// Saves twice, checks both packages and returns the first.
fn save(workbook: &Workbook, context: &str) -> Vec<u8> {
    let bytes = workbook.save_to_buffer().unwrap();
    assert_sound(&bytes, context);
    let again = Workbook::open_from_buffer(&bytes)
        .unwrap()
        .save_to_buffer()
        .unwrap();
    assert_sound(&again, context);
    bytes
}

fn tree(bytes: &[u8], path: &str) -> Element {
    parse_xml(part_text(bytes, path).as_bytes()).unwrap_or_else(|error| panic!("{path}: {error}"))
}

fn descendants<'a>(root: &'a Element, local: &str) -> Vec<&'a Element> {
    let mut found = Vec::new();
    root.walk(&mut |element| {
        if element.local == local {
            found.push(element);
        }
    });
    found
}

/// The object types of the shapes in the VML drawing of the first sheet.
fn drawn(bytes: &[u8]) -> Vec<String> {
    let drawings = relationships(&parts(bytes), SHEET);
    let Some(drawing) = drawings
        .iter()
        .find(|rel| rel.rel_type.ends_with("/vmlDrawing"))
    else {
        return Vec::new();
    };
    let drawing = tree(bytes, &drawing.target);
    let mut types = Vec::new();
    for shape in descendants(&drawing, "shape") {
        assert_eq!(shape.ns, VML_NS);
        for data in shape
            .children
            .iter()
            .filter(|child| child.local == "ClientData")
        {
            assert_eq!(data.ns, EXCEL_NS);
            types.push(data.attribute("", "ObjectType").unwrap().to_string());
        }
    }
    types.sort();
    types
}

fn note(cell: &str) -> CommentConfig {
    CommentConfig {
        cell: cell.to_string(),
        author: "Ann".to_string(),
        text: format!("Note on {cell}"),
    }
}

// VML drawings

/// A note on A1 and a check box on D9 as Excel draws them, with the prefixes
/// that Excel uses.
const EXCEL_DRAWING: &str = r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>
<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/></v:shapetype>
<v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:textbox><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:Anchor>1, 15, 0, 2, 3, 15, 4, 1</x:Anchor><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>
<v:shape id="Check_x0020_Box_x0020_1" o:spid="_x0000_s1026" type="#_x0000_t201" style="position:absolute" o:insetmode="auto"><v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:left"><font face="Segoe UI" size="160" color="auto">Include tax</font></div></v:textbox><x:ClientData ObjectType="Checkbox"><x:SizeWithCells/><x:Anchor>3, 0, 8, 0, 5, 0, 9, 0</x:Anchor><x:Checked>1</x:Checked><x:NoThreeD/></x:ClientData></v:shape>
</xml>
"##;

fn renamed(xml: &str, prefixes: &[(&str, &str)]) -> String {
    let mut xml = xml.to_string();
    for (from, to) in prefixes {
        for (before, after) in [("<", ":"), ("</", ":"), (" ", ":"), ("xmlns:", "=")] {
            xml = xml.replace(
                &format!("{before}{from}{after}"),
                &format!("{before}{to}{after}"),
            );
        }
    }
    xml
}

/// [`EXCEL_DRAWING`] with the namespaces bound in other ways.
fn drawings() -> Vec<(&'static str, String)> {
    let prefixes = [("v", "ns0"), ("o", "ns1"), ("x", "ns2")];
    let renamed_prefixes = renamed(EXCEL_DRAWING, &prefixes);
    let default_namespace = renamed(EXCEL_DRAWING, &[("v", "w")])
        .replace("<w:", "<")
        .replace("</w:", "</")
        .replace("<div ", "<div xmlns=\"\" ")
        .replace("<xml ", &format!("<xml xmlns=\"{VML_NS}\" "));
    // The root binds two prefixes to something else and lacks the third.
    let (root, rest) = EXCEL_DRAWING.split_once('>').unwrap();
    let declarations = root.trim_start_matches("<xml");
    let mut redeclared = format!("<xml xmlns:v=\"urn:other\" xmlns:x=\"urn:other\">{rest}");
    for element in ["<o:shapelayout", "<v:shapetype", "<v:shape "] {
        let with_declarations = format!("{}{declarations} ", element.trim_end());
        redeclared = redeclared.replace(element, &with_declarations);
    }
    vec![
        ("Excel", EXCEL_DRAWING.to_string()),
        ("renamed", renamed_prefixes.clone()),
        (
            "renamed with a byte order mark",
            format!("\u{feff}{renamed_prefixes}"),
        ),
        ("default namespace", default_namespace),
        ("redeclared below the root", redeclared),
    ]
}

fn workbook_with_drawing(vml: &str) -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.add_comment("Sheet1", &note("A1")).unwrap();
    let check_box = FormControlConfig::checkbox("D9", "Include tax");
    workbook.add_form_control("Sheet1", check_box).unwrap();
    let bytes = workbook.save_to_buffer().unwrap();
    assert!(part_text(&bytes, VML).contains("_x0000_s1026"));
    let bytes = with_part(&bytes, VML, vml);
    assert_sound(&bytes, "input");
    bytes
}

#[test]
fn stored_controls_are_read_under_any_prefix() {
    for (name, vml) in drawings() {
        let bytes = workbook_with_drawing(&vml);
        for (mode, options) in options() {
            let controls = open(&bytes, &options).get_form_controls("Sheet1").unwrap();
            assert_eq!(controls.len(), 1, "{name}, {mode}");
            assert_eq!(controls[0].control_type, FormControlType::CheckBox);
            assert_eq!(controls[0].cell, "D9");
            assert_eq!(controls[0].text.as_deref(), Some("Include tax"));
            assert_eq!(controls[0].checked, Some(true));
        }
    }
}

type Edit = fn(&mut Workbook) -> Result<()>;

#[test]
fn shapes_join_a_drawing_with_any_prefixes() {
    let edits: [(&str, Edit, &[&str]); 7] = [
        (
            "add a control",
            |wb| wb.add_form_control("Sheet1", FormControlConfig::button("F6", "Run")),
            &["Button", "Checkbox", "Note"],
        ),
        (
            "add a note",
            |wb| wb.add_comment("Sheet1", &note("C3")),
            &["Checkbox", "Note", "Note"],
        ),
        (
            "add a thread",
            |wb| {
                let input = ThreadedCommentInput {
                    author: "Bob".to_string(),
                    text: "Why?".to_string(),
                    parent_id: None,
                };
                wb.add_threaded_comment("Sheet1", "C3", &input).map(|_| ())
            },
            &["Checkbox", "Note", "Note"],
        ),
        (
            "move the shapes",
            |wb| {
                wb.insert_rows("Sheet1", 1, 3)?;
                assert_eq!(wb.get_comments("Sheet1")?[0].cell, "A4");
                assert_eq!(wb.get_form_controls("Sheet1")?[0].cell, "D12");
                Ok(())
            },
            &["Checkbox", "Note"],
        ),
        (
            "replace the control",
            |wb| {
                wb.delete_form_control("Sheet1", 0)?;
                wb.add_form_control("Sheet1", FormControlConfig::button("F6", "Run"))
            },
            &["Button", "Note"],
        ),
        (
            "replace the note",
            |wb| {
                wb.remove_comment("Sheet1", "A1")?;
                wb.add_comment("Sheet1", &note("C3"))
            },
            &["Checkbox", "Note"],
        ),
        (
            "remove both",
            |wb| {
                wb.remove_comment("Sheet1", "A1")?;
                wb.delete_form_control("Sheet1", 0)
            },
            &[],
        ),
    ];
    for (name, vml) in drawings() {
        let bytes = workbook_with_drawing(&vml);
        for (mode, options) in options() {
            for (edit_name, edit, expected) in edits {
                let context = format!("{edit_name}, {name}, {mode}");
                let mut workbook = open(&bytes, &options);
                edit(&mut workbook).unwrap_or_else(|error| panic!("{context}: {error}"));
                let saved = save(&workbook, &context);
                assert_eq!(drawn(&saved), expected, "{context}");
                for path in parts(&saved).keys().filter(|path| path.ends_with(".vml")) {
                    // The text boxes hold plain HTML.
                    let drawing = tree(&saved, path);
                    let mut tags = descendants(&drawing, "div").into_iter();
                    assert!(tags.all(|tag| tag.ns.is_empty()), "{context}");
                }
            }
        }
    }
}

#[test]
fn an_edit_of_one_shape_keeps_the_text_of_the_others() {
    for (name, vml) in drawings() {
        let bytes = workbook_with_drawing(&vml);
        for (mode, options) in options() {
            let mut workbook = open(&bytes, &options);
            workbook
                .add_form_control("Sheet1", FormControlConfig::button("F6", "Run"))
                .unwrap();
            let saved = part_text(&workbook.save_to_buffer().unwrap(), VML);
            let content = vml.strip_suffix("</xml>\n").unwrap();
            assert!(saved.starts_with(content), "{name}, {mode}: {saved}");
            assert!(saved.ends_with("</xml>\n"), "{name}, {mode}: {saved}");
        }
    }
}

// Form controls

const CONTROL_PROPERTIES_TYPE: &str = "application/vnd.ms-excel.controlproperties+xml";

/// The rich workbook, whose first sheet has a check box and an embedded object,
/// with three more controls in the form that Excel writes: a button with a
/// macro, a drop-down list and an ActiveX control.
fn control_workbook() -> Vec<u8> {
    let anchor = "<anchor moveWithCells=\"1\" sizeWithCells=\"1\"><from><xdr:col>7</xdr:col><xdr:colOff>9</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor>";
    let entry = |id: u32, rel: &str, name: &str, properties: &str, fallback: &str| {
        format!(
            "<mc:AlternateContent><mc:Choice Requires=\"x14\"><control shapeId=\"{id}\" r:id=\"{rel}\" name=\"{name}\"><controlPr {properties}>{anchor}</controlPr></control></mc:Choice>{fallback}</mc:AlternateContent>"
        )
    };
    let entries = [
        entry(1030, "rId30", "Button 6", "print=\"0\" autoFill=\"0\" autoPict=\"0\" macro=\"[0]!Run\"", ""),
        entry(1031, "rId31", "Drop Down 7", "locked=\"0\" defaultSize=\"0\" autoLine=\"0\"", ""),
        entry(
            1032,
            "rId32",
            "CommandButton1",
            "defaultSize=\"0\" autoLine=\"0\" r:id=\"rId4\"",
            "<mc:Fallback><control shapeId=\"1032\" r:id=\"rId32\" name=\"CommandButton1\"/></mc:Fallback>",
        ),
    ]
    .concat();
    let shape = |id: u32, data: &str| {
        format!("<v:shape id=\"_x0000_s{id}\" type=\"#_x0000_t201\" style=\"position:absolute\"><x:ClientData {data}</x:ClientData></v:shape>")
    };
    let position = "<x:Anchor>7, 9, 8, 0, 9, 0, 9, 0</x:Anchor>";
    let shapes = [
        shape(1030, &format!("ObjectType=\"Button\">{position}<x:PrintObject>False</x:PrintObject><x:FmlaMacro>[0]!Run</x:FmlaMacro>")),
        shape(1031, &format!("ObjectType=\"Drop\">{position}<x:FmlaRange>$A$1:$A$3</x:FmlaRange><x:DropStyle>Combo</x:DropStyle>")),
        shape(1032, &format!("ObjectType=\"Pict\">{position}<x:CF>Pict</x:CF><x:MapOCX/>")),
    ]
    .concat();
    let relationship = |id: &str, kind: &str, target: &str| {
        format!(
            "<Relationship Id=\"{id}\" Type=\"{RELATIONSHIPS_NS}/{kind}\" Target=\"{target}\"/>"
        )
    };
    let rels = [
        relationship("rId30", "ctrlProp", "../ctrlProps/ctrlProp2.xml"),
        relationship("rId31", "ctrlProp", "../ctrlProps/ctrlProp3.xml"),
        relationship("rId32", "control", "../activeX/activeX1.xml"),
        "</Relationships>".to_string(),
    ]
    .concat();
    let types = [
        ("ctrlProps/ctrlProp2", CONTROL_PROPERTIES_TYPE),
        ("ctrlProps/ctrlProp3", CONTROL_PROPERTIES_TYPE),
        ("activeX/activeX1", "application/vnd.ms-office.activeX+xml"),
    ]
    .map(|(path, kind)| format!("<Override PartName=\"/xl/{path}.xml\" ContentType=\"{kind}\"/>"))
    .concat();

    let bytes = rich_workbook();
    let bytes = replaced_once(
        &bytes,
        SHEET,
        "</controls>",
        &format!("{entries}</controls>"),
    );
    let bytes = replaced_once(&bytes, VML, "</xml>", &format!("{shapes}</xml>"));
    let bytes = replaced_once(&bytes, SHEET_RELS, "</Relationships>", &rels);
    let bytes = replaced_once(&bytes, TYPES, "</Types>", &format!("{types}</Types>"));
    let properties = |attributes: &str| {
        format!("<formControlPr xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" {attributes}/>")
    };
    let bytes = with_parts(
        &bytes,
        &[
            ("xl/ctrlProps/ctrlProp2.xml", properties("objectType=\"Button\" lockText=\"1\"")),
            (
                "xl/ctrlProps/ctrlProp3.xml",
                properties("objectType=\"Drop\" dropStyle=\"combo\" fmlaRange=\"$A$1:$A$3\" sel=\"2\""),
            ),
            (
                "xl/activeX/activeX1.xml",
                "<ax:ocx xmlns:ax=\"http://schemas.microsoft.com/office/2006/activeX\" ax:classid=\"{D7053240-CE69-11CD-A777-00DD01143C57}\" ax:persistence=\"persistPropertyBag\"/>".to_string(),
            ),
        ],
    );
    assert_sound(&bytes, "input");
    bytes
}

/// The children of the only `controls` element, by the name of their control.
fn listed_controls(sheet: &Element) -> BTreeMap<String, Element> {
    let [controls] = descendants(sheet, "controls")[..] else {
        panic!("one controls element");
    };
    let entries = controls.children.iter().map(|entry| {
        let control = descendants(entry, "control")[0];
        (
            control.attribute("", "name").unwrap().to_string(),
            entry.clone(),
        )
    });
    entries.collect()
}

/// The parts that belong to controls.
fn control_parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let mut parts = parts(bytes);
    parts.retain(|path, _| path.starts_with("xl/ctrlProps/") || path.starts_with("xl/activeX/"));
    parts
}

#[test]
fn a_new_control_leaves_the_others_as_they_are() {
    let input = control_workbook();
    let before = listed_controls(&tree(&input, SHEET));
    assert_eq!(before.len(), 4);
    for (mode, options) in options() {
        let mut workbook = open(&input, &options);
        assert_eq!(workbook.get_form_controls(DATA_SHEET).unwrap().len(), 2);
        workbook
            .add_form_control(DATA_SHEET, FormControlConfig::button("G2", "Go"))
            .unwrap();
        let saved = save(&workbook, mode);

        let sheet = tree(&saved, SHEET);
        let mut after = listed_controls(&sheet);
        let added = after.remove("Button 3").expect("the new control");
        assert_eq!(after, before, "{mode}");
        // The list stays in the wrapper that hides it from older versions.
        let wrappers = sheet
            .children
            .iter()
            .filter(|child| child.local == "AlternateContent");
        assert_eq!(wrappers.count(), 1, "{mode}");

        let vml = part_text(&input, VML);
        let content = vml.strip_suffix("</xml>").unwrap();
        assert!(part_text(&saved, VML).starts_with(content), "{mode}");
        let mut owned = control_parts(&saved);
        let id = added.attribute(RELATIONSHIPS_NS, "id").unwrap();
        let rels = relationships(&parts(&saved), SHEET);
        let target = &rels.iter().find(|rel| rel.id == id).unwrap().target;
        assert!(owned.remove(target).is_some(), "{mode}");
        assert_eq!(owned, control_parts(&input), "{mode}");

        let mut reopened = open(&saved, &options);
        assert_eq!(reopened.get_form_controls(DATA_SHEET).unwrap().len(), 3);
    }
}

#[test]
fn a_deleted_control_takes_only_its_own_parts_with_it() {
    let input = control_workbook();
    for (mode, options) in options() {
        for (index, name, shape, part) in [
            (
                0,
                "Check Box 1",
                "_x0000_s1025",
                "xl/ctrlProps/ctrlProp1.xml",
            ),
            (1, "Button 6", "_x0000_s1030", "xl/ctrlProps/ctrlProp2.xml"),
        ] {
            let mut workbook = open(&input, &options);
            workbook.delete_form_control(DATA_SHEET, index).unwrap();
            let saved = save(&workbook, mode);

            let mut expected = listed_controls(&tree(&input, SHEET));
            expected.remove(name).unwrap();
            assert_eq!(
                listed_controls(&tree(&saved, SHEET)),
                expected,
                "{mode}, {name}"
            );
            let mut expected = control_parts(&input);
            expected.remove(part).unwrap();
            assert_eq!(control_parts(&saved), expected, "{mode}, {name}");
            let vml = part_text(&saved, VML);
            assert!(!vml.contains(shape), "{mode}, {name}");
            assert_eq!(vml.matches("<v:shape ").count(), 4, "{mode}, {name}");
        }
    }
}

#[test]
fn deleting_all_form_controls_keeps_controls_of_other_kinds() {
    let input = control_workbook();
    for (mode, options) in options() {
        let mut workbook = open(&input, &options);
        workbook.delete_form_control(DATA_SHEET, 0).unwrap();
        workbook.delete_form_control(DATA_SHEET, 0).unwrap();
        let saved = save(&workbook, mode);
        let left = listed_controls(&tree(&saved, SHEET));
        let names: Vec<&str> = left.keys().map(String::as_str).collect();
        assert_eq!(names, ["CommandButton1", "Drop Down 7"], "{mode}");
        assert!(
            parts(&saved).contains_key("xl/activeX/activeX1.xml"),
            "{mode}"
        );
    }
}

#[test]
fn a_new_control_gets_an_unused_name() {
    let mut workbook = Workbook::new();
    for cell in ["B2", "B5"] {
        workbook
            .add_form_control("Sheet1", FormControlConfig::button(cell, "Run"))
            .unwrap();
    }
    let input = workbook.save_to_buffer().unwrap();
    for (mode, options) in options() {
        let mut workbook = open(&input, &options);
        workbook.delete_form_control("Sheet1", 0).unwrap();
        workbook
            .add_form_control("Sheet1", FormControlConfig::button("B8", "Stop"))
            .unwrap();
        let saved = save(&workbook, mode);
        let listed = listed_controls(&tree(&saved, SHEET));
        let names: Vec<&str> = listed.keys().map(String::as_str).collect();
        assert_eq!(names, ["Button 2", "Button 3"], "{mode}");
    }
}

// Pivot tables

const PIVOT_SHEET: &str = "xl/worksheets/sheet2.xml";
const WORKBOOK: &str = "xl/workbook.xml";
const WORKBOOK_RELS: &str = "xl/_rels/workbook.xml.rels";

fn pivot(name: &str, target_cell: &str) -> PivotTableConfig {
    PivotTableConfig {
        name: name.to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:B3".to_string(),
        target_sheet: "Ann's Report".to_string(),
        target_cell: target_cell.to_string(),
        rows: vec![PivotField {
            name: "Region".to_string(),
        }],
        columns: Vec::new(),
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    }
}

/// Two pivot tables, First and Second, on the second sheet. Two views of the
/// sheet select parts of them.
fn pivot_workbook() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Ann's Report").unwrap();
    for (cell, value) in [
        ("A1", "Region"),
        ("B1", "Sales"),
        ("A2", "North"),
        ("A3", "South"),
    ] {
        workbook.set_cell_value("Sheet1", cell, value).unwrap();
    }
    workbook.set_cell_value("Sheet1", "B2", 10.0).unwrap();
    workbook.set_cell_value("Sheet1", "B3", 20.0).unwrap();
    workbook.add_pivot_table(&pivot("First", "A3")).unwrap();
    workbook.add_pivot_table(&pivot("Second", "F3")).unwrap();
    let bytes = workbook.save_to_buffer().unwrap();

    let first = pivot_relationship(&bytes, "pivotTable1.xml");
    let second = pivot_relationship(&bytes, "pivotTable2.xml");
    let selection = |id: &str, pane: &str| {
        format!("<pivotSelection pane=\"{pane}\" showHeader=\"1\" activeRow=\"3\" r:id=\"{id}\"><pivotArea type=\"all\" dataOnly=\"0\" outline=\"0\" fieldPosition=\"0\"/></pivotSelection>")
    };
    let views = format!(
        "<sheetViews><sheetView workbookViewId=\"0\"><selection activeCell=\"A4\" sqref=\"A4\"/>{}{}</sheetView><sheetView workbookViewId=\"0\">{}</sheetView></sheetViews>",
        selection(&first, "topLeft"),
        selection(&second, "bottomLeft"),
        selection(&first, "topLeft"),
    );
    let bytes = edit_part(&bytes, PIVOT_SHEET, |xml| {
        let start = xml
            .find("<sheetViews>")
            .or_else(|| xml.find("<sheetData"))
            .unwrap();
        let end = xml
            .find("<sheetFormatPr")
            .or_else(|| xml.find("<sheetData"))
            .unwrap();
        format!("{}{views}{}", &xml[..start], &xml[end.max(start)..])
    });
    assert_sound(&bytes, "input");
    bytes
}

/// The relationship of the second sheet to the pivot table part `name`.
fn pivot_relationship(bytes: &[u8], name: &str) -> String {
    let rels = relationships(&parts(bytes), PIVOT_SHEET);
    let rel = rels.into_iter().find(|rel| rel.target.ends_with(name));
    rel.expect("pivot table relationship").id
}

/// `bytes` with an XML part that the workbook names.
fn with_workbook_part(bytes: &[u8], path: &str, kind: (&str, &str), content: &str) -> Vec<u8> {
    let (rel_type, content_type) = kind;
    let id = path.replace(|ch: char| !ch.is_ascii_alphanumeric(), "");
    let bytes = replaced_once(
        bytes,
        WORKBOOK_RELS,
        "</Relationships>",
        &format!(
            "<Relationship Id=\"{id}\" Type=\"{rel_type}\" Target=\"{path}\"/></Relationships>"
        ),
    );
    let bytes = replaced_once(
        &bytes,
        TYPES,
        "</Types>",
        &format!("<Override PartName=\"/xl/{path}\" ContentType=\"{content_type}\"/></Types>"),
    );
    with_part(&bytes, &format!("xl/{path}"), content)
}

/// The sheet id of the sheet with the pivot tables.
fn pivot_tab(bytes: &[u8]) -> String {
    let workbook = tree(bytes, WORKBOOK);
    let sheet = descendants(&workbook, "sheet")[1];
    sheet.attribute("", "sheetId").unwrap().to_string()
}

#[test]
fn a_deleted_pivot_table_takes_its_selections_with_it() {
    let input = pivot_workbook();
    let second = pivot_relationship(&input, "pivotTable2.xml");
    let only_first = OpenOptions::new().sheets(vec!["Sheet1".to_string()]);
    let modes = options()
        .into_iter()
        .chain([("sheet left out", only_first)]);
    for (mode, options) in modes {
        let mut workbook = open(&input, &options);
        workbook.delete_pivot_table("First").unwrap();
        let saved = save(&workbook, mode);
        let sheet = tree(&saved, PIVOT_SHEET);
        let selections: Vec<Option<&str>> = descendants(&sheet, "pivotSelection")
            .into_iter()
            .map(|selection| selection.attribute(RELATIONSHIPS_NS, "id"))
            .collect();
        assert_eq!(selections, [Some(second.as_str())], "{mode}");
        assert_eq!(descendants(&sheet, "sheetView").len(), 2, "{mode}");
        let before = tree(&input, PIVOT_SHEET);
        assert_eq!(
            descendants(&sheet, "sheetData"),
            descendants(&before, "sheetData")
        );

        workbook.delete_pivot_table("Second").unwrap();
        let saved = save(&workbook, mode);
        assert!(
            !part_text(&saved, PIVOT_SHEET).contains("pivotSelection"),
            "{mode}"
        );
        assert!(
            !part_text(&saved, WORKBOOK).contains("pivotCache"),
            "{mode}"
        );
        assert!(
            !parts(&saved).keys().any(|path| path.contains("pivot")),
            "{mode}"
        );
    }
}

const SLICER_CACHE_KIND: (&str, &str) = (
    "http://schemas.microsoft.com/office/2007/relationships/slicerCache",
    "application/vnd.ms-excel.slicerCache+xml",
);
const TIMELINE_CACHE_KIND: (&str, &str) = (
    "http://schemas.microsoft.com/office/2011/relationships/timelineCache",
    "application/vnd.ms-excel.timelineCache+xml",
);

fn filter_cache(root: &str, name: &str, tab: &str, pivots: &[&str]) -> String {
    let entries: String = pivots
        .iter()
        .map(|pivot| format!("<pivotTable tabId=\"{tab}\" name=\"{pivot}\"/>"))
        .collect();
    format!(
        "<{root} xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" name=\"{name}\" sourceName=\"Region\"><pivotTables>{entries}</pivotTables><data><tabular pivotCacheId=\"1\"><items count=\"1\"><i x=\"0\" s=\"1\"/></items></tabular></data></{root}>"
    )
}

#[test]
fn slicers_and_timelines_do_not_keep_a_deleted_pivot_table() {
    let input = pivot_workbook();
    let tab = pivot_tab(&input);
    for (root, path, kind, user) in [
        (
            "slicerCacheDefinition",
            "slicerCaches/slicerCache1.xml",
            SLICER_CACHE_KIND,
            "slicer 'Region'",
        ),
        (
            "timelineCacheDefinition",
            "timelineCaches/timelineCache1.xml",
            TIMELINE_CACHE_KIND,
            "timeline 'Region'",
        ),
    ] {
        let shared = filter_cache(root, "Region", &tab, &["First", "Second"]);
        let bytes = with_workbook_part(&input, path, kind, &shared);
        for (mode, options) in options() {
            let mut workbook = open(&bytes, &options);
            workbook.delete_pivot_table("First").unwrap();
            let saved = save(&workbook, mode);
            let expected = filter_cache(root, "Region", &tab, &["Second"]);
            assert_eq!(part_text(&saved, &format!("xl/{path}")), expected, "{mode}");

            // Now the filter has no other pivot table.
            let Err(Error::InvalidArgument(message)) = workbook.delete_pivot_table("Second") else {
                panic!("{mode}: a filtered pivot table was deleted");
            };
            assert!(message.contains(user), "{mode}: {message}");
            assert_eq!(workbook.save_to_buffer().unwrap(), saved, "{mode}");
        }
        // A pivot table of the same name on another sheet is another one.
        let other = filter_cache(root, "Region", "77", &["First"]);
        let bytes = with_workbook_part(&input, path, kind, &other);
        let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
        workbook.delete_pivot_table("First").unwrap();
    }
}

#[test]
fn a_chart_of_a_deleted_pivot_table_becomes_an_ordinary_chart() {
    use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};

    let mut workbook = Workbook::open_from_buffer(&pivot_workbook()).unwrap();
    let chart = ChartConfig {
        chart_type: ChartType::Col,
        title: None,
        series: vec![ChartSeries {
            name: "Sales".to_string(),
            categories: "Sheet1!$A$2:$A$3".to_string(),
            values: "Sheet1!$B$2:$B$3".to_string(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: false,
        view_3d: None,
    };
    for (from, to) in [("A1", "D9"), ("A11", "D19")] {
        workbook.add_chart("Sheet1", from, to, &chart).unwrap();
    }
    let plain = workbook.save_to_buffer().unwrap();
    let source = |pivot: &str| {
        format!("<c:pivotSource><c:name>[Book1.xlsx]Ann's Report!{pivot}</c:name><c:fmtId val=\"0\"/></c:pivotSource><c:chart>")
    };
    let bytes = replaced_once(
        &plain,
        "xl/charts/chart1.xml",
        "<c:chart>",
        &source("First"),
    );
    let bytes = replaced_once(
        &bytes,
        "xl/charts/chart2.xml",
        "<c:chart>",
        &source("Second"),
    );
    for (mode, options) in options() {
        let mut workbook = open(&bytes, &options);
        workbook.delete_pivot_table("First").unwrap();
        let saved = save(&workbook, mode);
        for (path, expected) in [
            ("xl/charts/chart1.xml", &plain),
            ("xl/charts/chart2.xml", &bytes),
        ] {
            assert_eq!(part_text(&saved, path), part_text(expected, path), "{mode}");
        }
    }
}

#[test]
fn references_in_the_workbook_go_with_the_pivot_table() {
    let input = pivot_workbook();
    let workbook = tree(&input, WORKBOOK);
    let caches = descendants(&workbook, "pivotCache");
    let ids = [0, 1].map(|index| caches[index].attribute(RELATIONSHIPS_NS, "id").unwrap());
    let extension = |uri: &str, id: &str| {
        format!("<ext uri=\"{uri}\"><x15:pivotCaches xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><pivotCache cacheId=\"9\" r:id=\"{id}\"/></x15:pivotCaches></ext>")
    };
    let kept = extension("{B}", ids[1]);
    let list = format!(
        "<extLst>{}{kept}</extLst></workbook>",
        extension("{A}", ids[0])
    );
    let bytes = replaced_once(&input, WORKBOOK, "</workbook>", &list);
    for (mode, options) in options() {
        let mut workbook = open(&bytes, &options);
        workbook.delete_pivot_table("First").unwrap();
        let saved = tree(&save(&workbook, mode), WORKBOOK);
        let left: Vec<&str> = descendants(&saved, "ext")
            .into_iter()
            .map(|ext| ext.attribute("", "uri").unwrap())
            .collect();
        assert_eq!(left, ["{B}"], "{mode}");
    }
}

#[test]
fn an_unreadable_pivot_table_keeps_its_cache_and_content_type() {
    let input = pivot_workbook();
    // Both tables use the first cache; the second one cannot be read.
    let caches = tree(&input, WORKBOOK);
    let caches = descendants(&caches, "pivotCache");
    let id = |index: usize| caches[index].attribute("", "cacheId").unwrap();
    let second = "xl/pivotTables/pivotTable2.xml";
    let bytes = replaced(
        &input,
        second,
        &format!("cacheId=\"{}\"", id(1)),
        &format!("cacheId=\"{}\" broken", id(0)),
    );
    for (mode, options) in options() {
        let mut workbook = open(&bytes, &options);
        workbook.delete_pivot_table("First").unwrap();
        let saved = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&saved);
        assert_eq!(
            part_text(&saved, second),
            part_text(&bytes, second),
            "{mode}"
        );
        let saved = tree(&saved, WORKBOOK);
        assert_eq!(descendants(&saved, "pivotCache").len(), 2, "{mode}");
    }
}

// Sheets with controls and pivot tables

/// A copyable sheet with a note and two controls as Excel writes them: a check
/// box with a macro and a drop-down list, which no configuration describes.
fn copyable_controls() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.add_comment("Sheet1", &note("A1")).unwrap();
    let check_box = FormControlConfig::checkbox("D9", "Include tax");
    workbook.add_form_control("Sheet1", check_box).unwrap();
    let list = FormControlConfig::button("F9", "List");
    workbook.add_form_control("Sheet1", list).unwrap();
    let bytes = workbook.save_to_buffer().unwrap();
    let entry = |id: u32, rel: &str, name: &str, properties: &str| {
        format!("<mc:AlternateContent><mc:Choice Requires=\"x14\"><control shapeId=\"{id}\" r:id=\"{rel}\" name=\"{name}\"><controlPr {properties}><anchor moveWithCells=\"1\"><from/><to/></anchor></controlPr></control></mc:Choice></mc:AlternateContent>")
    };
    let sheet = tree(&bytes, SHEET);
    let listed = descendants(&sheet, "control");
    let ids: Vec<&str> = listed
        .iter()
        .map(|control| control.attribute(RELATIONSHIPS_NS, "id").unwrap())
        .collect();
    let controls = format!(
        "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" Requires=\"x14\"><controls>{}{}</controls></mc:Choice></mc:AlternateContent>",
        entry(1026, ids[0], "Check Box 1", "print=\"0\" macro=\"[0]!Run\""),
        entry(1027, ids[1], "Drop Down 2", "locked=\"0\" autoLine=\"0\""),
    );
    let bytes = edit_part(&bytes, SHEET, |xml| {
        let start = xml.find("<controls>").unwrap();
        let end = xml.find("</controls>").unwrap() + "</controls>".len();
        format!("{}{controls}{}", &xml[..start], &xml[end..])
    });
    let drop_down = "<v:shape id=\"_x0000_s1027\" type=\"#_x0000_t201\" style=\"position:absolute\"><x:ClientData ObjectType=\"Drop\"><x:Anchor>5, 0, 8, 0, 7, 0, 9, 0</x:Anchor><x:FmlaRange>$A$1:$A$3</x:FmlaRange></x:ClientData></v:shape></xml>";
    let bytes = with_part(&bytes, VML, EXCEL_DRAWING.replace("</xml>", drop_down));
    let list = "<formControlPr xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" objectType=\"Drop\" dropStyle=\"combo\" fmlaRange=\"$A$1:$A$3\" sel=\"2\"/>";
    let bytes = with_part(&bytes, "xl/ctrlProps/ctrlProp2.xml", list);
    assert_sound(&bytes, "input");
    bytes
}

/// The numbers in the shape IDs of the VML drawing of `sheet`, and its text with
/// a placeholder for each and for the blocks they are in.
fn shapes_of(bytes: &[u8], sheet: &str) -> (Vec<u32>, String) {
    let rels = relationships(&parts(bytes), sheet);
    let drawing = rels
        .iter()
        .find(|rel| rel.rel_type.ends_with("/vmlDrawing"));
    let text = part_text(bytes, &drawing.expect("a VML drawing").target);
    let mut pieces = text.split("_x0000_s");
    let mut neutral = pieces.next().unwrap().to_string();
    let mut numbers = Vec::new();
    for piece in pieces {
        let digits = piece.find(|c: char| !c.is_ascii_digit()).unwrap();
        numbers.push(piece[..digits].parse().unwrap());
        neutral.push('#');
        neutral.push_str(&piece[digits..]);
    }
    let block = numbers[0] / 1024;
    let blocks = format!("data=\"{block}\"");
    assert!(neutral.contains(&blocks), "{blocks} in {neutral}");
    (numbers, neutral.replace(&blocks, "data=\"#\""))
}

/// Each control of `sheet` without its IDs, with its shape number and the text of
/// its properties part.
fn controls_of(bytes: &[u8], sheet: &str) -> Vec<(Element, u32, String)> {
    let rels = relationships(&parts(bytes), sheet);
    let entries = listed_controls(&tree(bytes, sheet)).into_values();
    entries
        .map(|mut entry| {
            let control = &mut entry.children[0].children[0];
            let id = control.attribute(RELATIONSHIPS_NS, "id").unwrap();
            let part = &rels.iter().find(|rel| rel.id == id).unwrap().target;
            let part = part_text(bytes, part);
            let number = control.attribute("", "shapeId").unwrap().parse().unwrap();
            control
                .attributes
                .retain(|attribute| attribute.local == "name");
            (entry, number, part)
        })
        .collect()
}

#[test]
fn a_copied_sheet_has_the_same_controls_with_parts_and_ids_of_its_own() {
    let input = copyable_controls();
    let (_, drawing) = shapes_of(&input, SHEET);
    let describe = |controls: &[(Element, u32, String)]| -> Vec<(Element, String)> {
        let controls = controls.iter();
        controls
            .map(|(entry, _, part)| (entry.clone(), part.clone()))
            .collect()
    };
    let expected = controls_of(&input, SHEET);
    assert_eq!(expected.len(), 2);
    for (mode, options) in options() {
        let mut workbook = open(&input, &options);
        workbook.copy_sheet("Sheet1", "Copy").unwrap();
        workbook.copy_sheet("Copy", "Copy of the copy").unwrap();
        let saved = save(&workbook, mode);
        let mut used = Vec::new();
        for sheet in 1..=3 {
            let path = format!("xl/worksheets/sheet{sheet}.xml");
            let controls = controls_of(&saved, &path);
            assert_eq!(describe(&controls), describe(&expected), "{mode}, {path}");
            let (numbers, text) = shapes_of(&saved, &path);
            assert_eq!(text, drawing, "{mode}, {path}");
            for (_, number, _) in controls {
                assert!(numbers.contains(&number), "{mode}, {path}");
            }
            used.extend(numbers);
        }
        assert_eq!(
            used,
            [1025, 1026, 1027, 2049, 2050, 2051, 3073, 3074, 3075],
            "{mode}"
        );
        let properties = parts(&saved);
        let properties = properties
            .keys()
            .filter(|path| path.starts_with("xl/ctrlProps/"));
        assert_eq!(properties.count(), 6, "{mode}");

        // The copy is independent, and controls can be added to it.
        workbook.delete_form_control("Copy", 0).unwrap();
        workbook
            .add_form_control("Copy", FormControlConfig::button("B2", "Go"))
            .unwrap();
        let saved = save(&workbook, mode);
        let copy = listed_controls(&tree(&saved, "xl/worksheets/sheet2.xml"));
        let names: Vec<&str> = copy.keys().map(String::as_str).collect();
        assert_eq!(names, ["Button 1", "Drop Down 2"], "{mode}");
        assert_eq!(describe(&controls_of(&saved, SHEET)), describe(&expected));
    }
}

#[test]
fn a_copy_takes_unsaved_controls_along() {
    let input = copyable_controls();
    for (mode, options) in options() {
        let mut workbook = open(&input, &options);
        workbook
            .add_form_control("Sheet1", FormControlConfig::button("B2", "Go"))
            .unwrap();
        workbook.copy_sheet("Sheet1", "Copy").unwrap();
        let saved = save(&workbook, mode);
        for sheet in [SHEET, "xl/worksheets/sheet2.xml"] {
            let names = listed_controls(&tree(&saved, sheet));
            let names: Vec<&str> = names.keys().map(String::as_str).collect();
            assert_eq!(
                names,
                ["Button 2", "Check Box 1", "Drop Down 2"],
                "{mode}, {sheet}"
            );
        }
    }
}

/// Checks that `edit` fails with a message that holds `reason` and changes
/// nothing, in every mode.
fn assert_refused(input: &[u8], reason: &str, edit: Edit) {
    for (mode, options) in options() {
        let mut workbook = open(input, &options);
        let before = workbook.save_to_buffer().unwrap();
        let Err(Error::InvalidArgument(message)) = edit(&mut workbook) else {
            panic!("{mode}: the edit was not refused");
        };
        assert!(message.contains(reason), "{mode}: {message}");
        let after = workbook.save_to_buffer().unwrap();
        assert!(parts(&after) == parts(&before), "{mode}");
    }
}

fn copy_first(workbook: &mut Workbook) -> Result<()> {
    workbook.copy_sheet("Sheet1", "Copy").map(|_| ())
}

#[test]
fn a_sheet_with_a_control_that_cannot_be_copied_is_not_copied() {
    let input = copyable_controls();
    let relationship = format!("<Relationship Id=\"rId50\" Type=\"{RELATIONSHIPS_NS}/control\" Target=\"../activeX/activeX1.xml\"/></Relationships>");
    let active_x = replaced_once(&input, SHEET_RELS, "</Relationships>", &relationship);
    let declared = "<Override PartName=\"/xl/activeX/activeX1.xml\" ContentType=\"application/vnd.ms-office.activeX+xml\"/></Types>";
    let active_x = replaced_once(&active_x, TYPES, "</Types>", declared);
    let active_x = with_part(&active_x, "xl/activeX/activeX1.xml", "<ocx/>");
    assert_refused(&active_x, "/control", copy_first);

    let too_high = replaced(&input, VML, "_x0000_s1027", "_x0000_s67098600");
    let too_high = replaced_once(&too_high, SHEET, "\"1027\"", "\"67098600\"");
    assert_refused(&too_high, "shape IDs", copy_first);
}

fn delete_second(workbook: &mut Workbook) -> Result<()> {
    let name = workbook.sheet_names()[1].to_string();
    workbook.delete_sheet(&name)
}

#[test]
fn a_sheet_with_a_pivot_table_slicer_or_timeline_is_not_deleted() {
    let reason = "pivot, slicer or timeline";
    assert_refused(&pivot_workbook(), reason, delete_second);

    let mut workbook = Workbook::new();
    workbook.new_sheet("Second").unwrap();
    let plain = workbook.save_to_buffer().unwrap();
    for (rel_type, part, content_type, content) in [
        (
            "http://schemas.microsoft.com/office/2007/relationships/slicer",
            "slicers/slicer1.xml",
            "application/vnd.ms-excel.slicer+xml",
            "<slicers xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><slicer name=\"Region\" cache=\"Slicer_Region\" rowHeight=\"241300\"/></slicers>",
        ),
        (
            "http://schemas.microsoft.com/office/2011/relationships/timeline",
            "timelines/timeline1.xml",
            "application/vnd.ms-excel.timeline+xml",
            "<timelines xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"/>",
        ),
    ] {
        let rels = format!("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{rel_type}\" Target=\"../{part}\"/></Relationships>");
        let declared = format!("<Override PartName=\"/xl/{part}\" ContentType=\"{content_type}\"/></Types>");
        let bytes = replaced_once(&plain, TYPES, "</Types>", &declared);
        let bytes = with_part(&bytes, &format!("xl/{part}"), content);
        let bytes = with_part(&bytes, "xl/worksheets/_rels/sheet2.xml.rels", rels);
        assert_sound(&bytes, part);
        assert_refused(&bytes, reason, delete_second);
    }
}

const CHART: &str = "xl/charts/chart1.xml";

/// The pivot workbook with a chart on the first sheet and one on a third sheet,
/// Extra, which show the pivot table First under the name `source`.
fn pivot_charts(source: &str) -> Vec<u8> {
    use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};

    let mut workbook = Workbook::open_from_buffer(&pivot_workbook()).unwrap();
    workbook.new_sheet("Extra").unwrap();
    let chart = ChartConfig {
        chart_type: ChartType::Col,
        title: None,
        series: vec![ChartSeries {
            name: "Sales".to_string(),
            categories: "Sheet1!$A$2:$A$3".to_string(),
            values: "Sheet1!$B$2:$B$3".to_string(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: false,
        view_3d: None,
    };
    for sheet in ["Sheet1", "Extra"] {
        workbook.add_chart(sheet, "D1", "H9", &chart).unwrap();
    }
    let mut bytes = workbook.save_to_buffer().unwrap();
    let link = format!(
        "<c:pivotSource><c:name>{source}</c:name><c:fmtId val=\"0\"/></c:pivotSource><c:chart>"
    );
    for chart in [CHART, "xl/charts/chart2.xml"] {
        bytes = replaced_once(&bytes, chart, "<c:chart>", &link);
    }
    assert_sound(&bytes, "input");
    bytes
}

#[test]
fn a_renamed_sheet_keeps_its_pivot_charts() {
    for (old, new) in [
        (
            "[Book1.xlsx]Ann's Report!First",
            "[Book1.xlsx]Bob's &amp; Co!First",
        ),
        (
            "'[Book1.xlsx]Ann''s Report'!First",
            "'[Book1.xlsx]Bob''s &amp; Co'!First",
        ),
        (
            "[Book1.xlsx]'ann''s report'!First",
            "[Book1.xlsx]'Bob''s &amp; Co'!First",
        ),
        ("[]Ann&apos;s Report!First", "[]Bob's &amp; Co!First"),
        // Other pivot tables, one of them in the workbook the chart came from.
        ("[Book1.xlsx]Sheet1!First", "[Book1.xlsx]Sheet1!First"),
        (
            "[Other.xlsx]Ann's Report!Third",
            "[Other.xlsx]Ann's Report!Third",
        ),
    ] {
        let input = pivot_charts(old);
        for (mode, options) in options() {
            let mut workbook = open(&input, &options);
            workbook
                .set_sheet_name("Ann's Report", "Bob's & Co")
                .unwrap();
            let saved = save(&workbook, mode);
            let expected = part_text(&input, CHART).replace(old, new);
            assert_eq!(part_text(&saved, CHART), expected, "{mode}, {old}");

            // The new name still leads to the chart.
            let is_ours = old != new;
            workbook.delete_pivot_table("First").unwrap();
            let saved = part_text(&save(&workbook, mode), CHART);
            assert_eq!(saved.contains("pivotSource"), !is_ours, "{mode}, {old}");
        }
    }
}

#[test]
fn pivot_charts_can_be_copied_and_deleted_with_their_sheet() {
    let source = "[Book1.xlsx]Ann's Report!First";
    let input = pivot_charts(source);
    for (mode, options) in options() {
        let mut workbook = open(&input, &options);
        workbook.copy_sheet("Extra", "Copy").unwrap();
        workbook.delete_sheet("Extra").unwrap();
        let saved = save(&workbook, mode);
        let charts = parts(&saved);
        let charts = charts
            .keys()
            .filter(|path| path.starts_with("xl/charts/chart"));
        let charts: Vec<String> = charts.map(|path| part_text(&saved, path)).collect();
        assert_eq!(charts.len(), 2, "{mode}");
        assert!(charts.iter().all(|chart| chart.contains(source)), "{mode}");

        // The sheet with the source data; the cache keeps its records.
        workbook.delete_sheet("Sheet1").unwrap();
        let saved = save(&workbook, mode);
        assert_eq!(descendants(&tree(&saved, WORKBOOK), "pivotCache").len(), 2);
        assert_eq!(workbook.get_pivot_tables().len(), 2, "{mode}");
    }
}

#[test]
fn conditional_formats_of_a_deleted_pivot_table_become_ordinary_ones() {
    let formats = |priorities: &[u32]| {
        let entries: String = priorities
            .iter()
            .map(|priority| format!("<conditionalFormat priority=\"{priority}\"><pivotAreas count=\"1\"><pivotArea type=\"data\"/></pivotAreas></conditionalFormat>"))
            .collect();
        format!(
            "<conditionalFormats count=\"{}\">{entries}</conditionalFormats>",
            priorities.len()
        )
    };
    let block = |marked: &str, range: &str, priority: u32| {
        format!("<conditionalFormatting{marked} sqref=\"{range}\"><cfRule type=\"expression\" priority=\"{priority}\"><formula>TRUE</formula></cfRule></conditionalFormatting>")
    };
    let extension = |marked: &str, priority: u32| {
        format!("<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"{marked}><x14:cfRule type=\"expression\" priority=\"{priority}\" id=\"{{00000000-0000-0000-0000-00000000000{priority}}}\"><xm:f>TRUE</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting>")
    };
    let marked = " pivot=\"1\"";
    // First uses 1, 3 and 5, Second uses 2 and 3, and none uses 4.
    let blocks: String = [("B4", 1), ("G4", 2), ("B5", 3), ("B6", 4)]
        .into_iter()
        .map(|(range, priority)| block(marked, range, priority))
        .collect();
    let extensions = format!(
        "<extLst><ext uri=\"{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:conditionalFormattings>{}{}</x14:conditionalFormattings></ext></extLst></worksheet>",
        extension(marked, 5),
        extension(marked, 6),
    );
    let bytes = pivot_workbook();
    let bytes = replaced_once(
        &bytes,
        PIVOT_SHEET,
        "<sheetData/>",
        &format!("<sheetData/>{blocks}"),
    );
    let mut bytes = replaced_once(&bytes, PIVOT_SHEET, "</worksheet>", &extensions);
    for (part, priorities) in [
        ("pivotTable1.xml", &[1, 3, 5][..]),
        ("pivotTable2.xml", &[2, 3]),
    ] {
        let path = format!("xl/pivotTables/{part}");
        bytes = edit_part(&bytes, &path, |xml| {
            let place = xml
                .find("<pivotTableStyleInfo")
                .or_else(|| xml.rfind("</pivotTableDefinition>"));
            let (before, after) = xml.split_at(place.unwrap());
            format!("{before}{}{after}", formats(priorities))
        });
    }
    assert_sound(&bytes, "input");
    for (mode, options) in options() {
        let mut workbook = open(&bytes, &options);
        workbook.delete_pivot_table("First").unwrap();
        let sheet = tree(&save(&workbook, mode), PIVOT_SHEET);
        let mut left = Vec::new();
        for block in descendants(&sheet, "conditionalFormatting") {
            let rule = descendants(block, "cfRule")[0];
            left.push((
                rule.attribute("", "priority").unwrap(),
                block.attribute("", "pivot").is_some(),
            ));
        }
        assert_eq!(
            left,
            [
                ("1", false),
                ("2", true),
                ("3", true),
                ("4", true),
                ("5", false),
                ("6", true)
            ],
            "{mode}"
        );
    }
}

#[test]
fn custom_views_leave_a_deleted_sheet() {
    let mut workbook = Workbook::new();
    for name in ["Second", "Third"] {
        workbook.new_sheet(name).unwrap();
    }
    let view = |name: &str, sheet: u32| {
        format!("<customWorkbookView name=\"{name}\" guid=\"{{00000000-0000-0000-0000-0000000000A{sheet}}}\" windowWidth=\"9\" windowHeight=\"9\" activeSheetId=\"{sheet}\"/>")
    };
    let views = format!(
        "<customWorkbookViews>{}{}</customWorkbookViews></workbook>",
        view("A", 1),
        view("B", 2)
    );
    let bytes = replaced_once(
        &workbook.save_to_buffer().unwrap(),
        WORKBOOK,
        "</workbook>",
        &views,
    );
    for (mode, options) in options() {
        // The first sheet is active; its deletion makes the second one active.
        for (deleted, expected) in [
            ("Sheet1", ["2", "2"]),
            ("Second", ["1", "1"]),
            ("Third", ["1", "2"]),
        ] {
            let mut workbook = open(&bytes, &options);
            workbook.delete_sheet(deleted).unwrap();
            let saved = tree(&save(&workbook, mode), WORKBOOK);
            let shown: Vec<&str> = descendants(&saved, "customWorkbookView")
                .into_iter()
                .map(|view| view.attribute("", "activeSheetId").unwrap())
                .collect();
            assert_eq!(shown, expected, "{mode}, {deleted}");
        }
    }
}

/// The pivot table parts of `bytes`, with their paths.
fn pivot_parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let mut found = parts(bytes);
    found.retain(|path, _| path.starts_with("xl/pivot"));
    found
}

/// A pivot table counts the items of all rows, also when the workbook was opened
/// with some of them or without the source sheet.
#[test]
fn a_pivot_table_reads_the_complete_source() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Ann's Report").unwrap();
    workbook.set_cell_value("Sheet1", "A1", "Region").unwrap();
    workbook.set_cell_value("Sheet1", "B1", "Sales").unwrap();
    for row in 2..=41 {
        let region = format!("Region {}", row % 20);
        let (name, amount) = (format!("A{row}"), format!("B{row}"));
        workbook.set_cell_value("Sheet1", &name, region).unwrap();
        let value = f64::from(row);
        workbook.set_cell_value("Sheet1", &amount, value).unwrap();
    }
    let input = workbook.save_to_buffer().unwrap();
    let config = |range: &str| PivotTableConfig {
        source_range: range.to_string(),
        ..pivot("First", "A3")
    };
    workbook.add_pivot_table(&config("A1:B41")).unwrap();
    let expected = pivot_parts(&workbook.save_to_buffer().unwrap());
    let cache = &expected["xl/pivotCache/pivotCacheDefinition1.xml"];
    let cache = String::from_utf8(cache.clone()).unwrap();
    assert!(cache.contains("Region 0") && cache.contains("Region 19"));

    let stream = OpenOptions::new().read_mode(ReadMode::Stream);
    for (mode, options) in options().into_iter().chain([("stream", stream)]) {
        let without_source = options.clone().sheets(vec!["Ann's Report".to_string()]);
        for (label, options, visible) in [
            ("sheet_rows", options.sheet_rows(5), 5),
            ("sheets", without_source, 0),
        ] {
            let context = format!("{mode} {label}");
            let mut workbook = open(&input, &options);
            let rows = |workbook: &Workbook| workbook.get_rows("Sheet1").unwrap().len();
            // The column C has no header. An error loads nothing.
            let result = workbook.add_pivot_table(&config("A1:C41"));
            assert!(
                matches!(&result, Err(Error::InvalidSourceRange(_))),
                "{context}: {result:?}"
            );
            assert_eq!(rows(&workbook), visible, "{context}");

            workbook.add_pivot_table(&config("A1:B41")).unwrap();
            assert_eq!(rows(&workbook), 41, "{context}");
            let output = save(&workbook, &context);
            assert!(pivot_parts(&output) == expected, "{context}");
            let source = |bytes: &[u8]| part_text(bytes, SHEET);
            assert_eq!(source(&output), source(&input), "{context}");
        }
    }
}
