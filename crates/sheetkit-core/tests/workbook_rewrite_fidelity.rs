//! Content of workbook and worksheet parts that must survive when SheetKit
//! rewrites the part after an edit.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Result;
use sheetkit_core::sheet::SheetVisibility;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{assert_package_consistent, part_text, parts, with_part};
use support::rich_fixture::{rich_workbook, DATA_SHEET, DRAWING_SHEET};
use support::xml_tree::{parse_xml, Element};

const WORKBOOK: &str = "xl/workbook.xml";
const RULE_EXT_URI: &str = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
const SPARKLINE_EXT_URI: &str = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
const SLICER_EXT_URI: &str = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}";

fn options() -> [OpenOptions; 3] {
    [
        OpenOptions::new().read_mode(ReadMode::Lazy),
        OpenOptions::new().read_mode(ReadMode::Eager),
        OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad),
    ]
}

/// `bytes` with `from`, which must occur once in the part `path`, replaced.
fn replaced(bytes: &[u8], path: &str, from: &str, to: &str) -> Vec<u8> {
    let text = part_text(bytes, path);
    assert_eq!(text.matches(from).count(), 1, "{from} in {path}");
    with_part(bytes, path, text.replace(from, to))
}

/// The rich fixture as a macro workbook with a code name in `fileVersion`.
fn macro_workbook(code_name: &str) -> Vec<u8> {
    let types = "[Content_Types].xml";
    let input = replaced(
        &rich_workbook(),
        types,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    );
    let input = replaced(
        &input,
        types,
        "</Types>",
        r#"<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>"#,
    );
    let input = replaced(
        &input,
        "xl/_rels/workbook.xml.rels",
        "</Relationships>",
        r#"<Relationship Id="rId90" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>"#,
    );
    let input = with_part(&input, "xl/vbaProject.bin", "project");
    let input = replaced(
        &input,
        WORKBOOK,
        "<fileVersion ",
        &format!("<fileVersion codeName=\"{code_name}\" "),
    );
    assert_package_consistent(&input);
    input
}

#[test]
fn macro_workbook_keeps_its_code_name_when_a_sheet_is_added() -> Result<()> {
    const CODE_NAME: &str = "{8C4F1C90-05EB-6A55-5F09-09C24B55AC0B}";
    let input = macro_workbook(CODE_NAME);
    for options in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.new_sheet("Added")?;
        let saved = workbook.save_to_buffer()?;
        let root = parse_xml(part_text(&saved, WORKBOOK).as_bytes()).unwrap();
        let version = child(&root, "fileVersion");
        assert_eq!(version.attribute("", "codeName"), Some(CODE_NAME));
        assert_eq!(version.attribute("", "rupBuild"), Some("22228"));
        assert!(parts(&saved).contains_key("xl/vbaProject.bin"));
    }
    Ok(())
}

/// The only child element `local` of `parent`.
fn child<'a>(parent: &'a Element, local: &str) -> &'a Element {
    let mut found = parent.children.iter().filter(|child| child.local == local);
    let first = found.next().unwrap_or_else(|| panic!("no {local}"));
    assert!(found.next().is_none(), "several {local}");
    first
}

/// `(firstSheet, activeTab)` of every workbook view in a saved package.
fn view_tabs(saved: &[u8]) -> Vec<(Option<String>, Option<String>)> {
    let root = parse_xml(part_text(saved, WORKBOOK).as_bytes()).unwrap();
    let views = child(&root, "bookViews").children.iter();
    let tab = |view: &Element, name| view.attribute("", name).map(str::to_string);
    views
        .map(|view| (tab(view, "firstSheet"), tab(view, "activeTab")))
        .collect()
}

/// Tabs per view as [`view_tabs`] returns them.
fn tabs(views: [(Option<u32>, Option<u32>); 3]) -> Vec<(Option<String>, Option<String>)> {
    let text = |tab: Option<u32>| tab.map(|tab| tab.to_string());
    views
        .into_iter()
        .map(|(first, active)| (text(first), text(active)))
        .collect()
}

#[test]
fn first_visible_tab_of_every_view_follows_the_sheet_list() -> Result<()> {
    let mut source = Workbook::new();
    for name in ["Sheet2", "Sheet3", "Sheet4"] {
        source.new_sheet(name)?;
    }
    let input = replaced(
        &source.save_to_buffer()?,
        WORKBOOK,
        "<workbookView activeTab=\"0\"/>",
        "<workbookView firstSheet=\"1\" activeTab=\"2\"/><workbookView firstSheet=\"3\" activeTab=\"3\"/><workbookView activeTab=\"1\"/>",
    );
    type Edit = fn(&mut Workbook) -> Result<()>;
    type Views = [(Option<u32>, Option<u32>); 3];
    let cases: [(&str, Edit, Views); 7] = [
        (
            "delete before the first tab",
            |workbook| workbook.delete_sheet("Sheet1"),
            [(Some(0), Some(1)), (Some(2), Some(2)), (None, Some(0))],
        ),
        (
            "delete the first tab",
            |workbook| workbook.delete_sheet("Sheet2"),
            [(Some(1), Some(1)), (Some(2), Some(2)), (None, Some(1))],
        ),
        (
            "delete after the first tab, at the end",
            |workbook| workbook.delete_sheet("Sheet4"),
            [(Some(1), Some(2)), (Some(2), Some(2)), (None, Some(1))],
        ),
        (
            "delete all but one",
            |workbook| {
                for name in ["Sheet4", "Sheet3", "Sheet2"] {
                    workbook.delete_sheet(name)?;
                }
                Ok(())
            },
            [(Some(0), Some(0)), (Some(0), Some(0)), (None, Some(0))],
        ),
        (
            "add",
            |workbook| workbook.new_sheet("Added").map(drop),
            [(Some(1), Some(2)), (Some(3), Some(3)), (None, Some(1))],
        ),
        (
            "copy",
            |workbook| workbook.copy_sheet("Sheet1", "Copy").map(drop),
            [(Some(1), Some(2)), (Some(3), Some(3)), (None, Some(1))],
        ),
        (
            "delete the first tab before a hidden sheet",
            |workbook| {
                workbook.set_sheet_visibility("Sheet3", SheetVisibility::Hidden)?;
                workbook.delete_sheet("Sheet2")
            },
            [(Some(1), Some(1)), (Some(2), Some(2)), (None, Some(1))],
        ),
    ];
    for (name, edit, expected) in cases {
        for options in options() {
            let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
            edit(&mut workbook)?;
            assert_eq!(
                view_tabs(&workbook.save_to_buffer()?),
                tabs(expected),
                "{name}"
            );
        }
    }
    Ok(())
}

/// Extension URIs of `list`.
fn uris(list: &Element) -> Vec<&str> {
    list.children
        .iter()
        .filter_map(|ext| ext.attribute("", "uri"))
        .collect()
}

/// Asserts that the only rule with an extension list still has the original
/// one, and that the sheet has exactly one list of its own, at its end. Returns
/// the sheet's list.
fn sheet_extensions<'a>(sheet: &'a Element, source: &Element) -> &'a Element {
    let rule_lists = |root: &Element| {
        let mut lists = Vec::new();
        root.walk(&mut |element| {
            if element.local == "cfRule" {
                let children = element.children.iter();
                lists.extend(children.filter(|child| child.local == "extLst").cloned());
            }
        });
        lists
    };
    let kept = rule_lists(sheet);
    assert_eq!(kept.len(), 1);
    assert_eq!(uris(&kept[0]), [RULE_EXT_URI]);
    assert_eq!(kept, rule_lists(source));
    let list = child(sheet, "extLst");
    assert_eq!(sheet.children.last(), Some(list));
    list
}

#[test]
fn rule_extension_list_stays_in_the_rule_on_a_sheet_with_a_slicer() -> Result<()> {
    const PART: &str = "xl/worksheets/sheet3.xml";
    let rule = format!(
        "</sheetData><conditionalFormatting sqref=\"A1\"><cfRule type=\"dataBar\" priority=\"1\"><dataBar><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"FF638EC6\"/></dataBar><extLst><ext uri=\"{RULE_EXT_URI}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:id>{{AAAAAAAA-0000-0000-0000-000000000002}}</x14:id></ext></extLst></cfRule></conditionalFormatting>"
    );
    let input = replaced(&rich_workbook(), PART, "</sheetData>", &rule);
    let source = parse_xml(part_text(&input, PART).as_bytes()).unwrap();
    for options in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.set_cell_value(DRAWING_SHEET, "B2", CellValue::Number(2.0))?;
        let saved = part_text(&workbook.save_to_buffer()?, PART);
        assert!(saved.contains("r=\"B2\""));
        let sheet = parse_xml(saved.as_bytes()).unwrap();
        assert_eq!(uris(sheet_extensions(&sheet, &source)), [SLICER_EXT_URI]);
    }
    Ok(())
}

#[test]
fn rule_extension_list_stays_in_the_rule_on_a_sheet_with_sparklines() -> Result<()> {
    const PART: &str = "xl/worksheets/sheet1.xml";
    let input = rich_workbook();
    let source = parse_xml(part_text(&input, PART).as_bytes()).unwrap();
    // The other modes drop the sparklines of an edited sheet (a known loss), so
    // only this one writes the original list back.
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
    let before = workbook.get_sparklines(DATA_SHEET)?;
    assert_eq!(before.len(), 1);
    workbook.set_cell_value(DATA_SHEET, "B2", CellValue::Number(11.0))?;
    let saved = workbook.save_to_buffer()?;
    let sheet = parse_xml(part_text(&saved, PART).as_bytes()).unwrap();
    let list = sheet_extensions(&sheet, &source);
    assert_eq!(
        uris(list)
            .into_iter()
            .filter(|uri| *uri == SPARKLINE_EXT_URI)
            .count(),
        1
    );
    let reopened = Workbook::open_from_buffer(&saved)?;
    assert_eq!(reopened.get_sparklines(DATA_SHEET)?, before);
    Ok(())
}
