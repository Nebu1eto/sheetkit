//! What inserting and removing rows and columns does to everything that names
//! cells: which places follow the cells, which go with them, and which edits
//! are refused without a change.

mod support;

use std::collections::{BTreeMap, BTreeSet};
use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::control::FormControlConfig;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::hyperlink::HyperlinkType;
use sheetkit_core::sparkline::SparklineConfig;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::validation::DataValidationConfig;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{
    assert_package_consistent, part_text, parts, replaced, with_part, REFERENCE_NS,
};
use support::rich_fixture::{rich_workbook, DATA_SHEET, DRAWING_SHEET, NOTES_SHEET};

const DATA: &str = "xl/worksheets/sheet1.xml";
const NOTES: &str = "xl/worksheets/sheet2.xml";
const TABLE: &str = "xl/tables/table1.xml";
const CHART: &str = "xl/charts/chart1.xml";
const WORKBOOK: &str = "xl/workbook.xml";
const CONTROL_VML: &str = "xl/drawings/vmlDrawing1.vml";
const NOTES_VML: &str = "xl/drawings/vmlDrawing3.vml";
const CONTROL_PROPERTIES: &str = "xl/ctrlProps/ctrlProp1.xml";

type Edit = fn(&mut Workbook) -> Result<()>;

fn modes() -> [(&'static str, OpenOptions); 4] {
    let options = |mode, parts| OpenOptions::new().read_mode(mode).aux_parts(parts);
    [
        ("lazy", options(ReadMode::Lazy, AuxParts::Deferred)),
        ("lazy-aux", options(ReadMode::Lazy, AuxParts::EagerLoad)),
        ("eager", options(ReadMode::Eager, AuxParts::Deferred)),
        ("eager-aux", options(ReadMode::Eager, AuxParts::EagerLoad)),
    ]
}

/// The packages that `edit` makes of `bytes`, one per read mode.
fn edited(bytes: &[u8], edit: Edit) -> Vec<(&'static str, Vec<u8>)> {
    let edit_in = |options: &OpenOptions| {
        let mut wb = Workbook::open_from_buffer_with_options(bytes, options)?;
        edit(&mut wb)?;
        wb.save_to_buffer()
    };
    modes()
        .into_iter()
        .map(|(mode, options)| {
            let saved = edit_in(&options).unwrap_or_else(|error| panic!("{mode}: {error}"));
            assert_package_consistent(&saved);
            (mode, saved)
        })
        .collect()
}

/// `bytes` with `from`, which must occur in the part `path`, replaced.
/// Checks that two packages have the same parts with the same bytes. The
/// content types may differ in form: a part that was read gets an entry of its
/// own.
fn assert_same_parts(label: &str, left: &[u8], right: &[u8]) {
    let (left, right) = (parts(left), parts(right));
    let names: BTreeSet<&String> = left.keys().chain(right.keys()).collect();
    for name in names {
        if name == "[Content_Types].xml" {
            continue;
        }
        let text = |parts: &BTreeMap<String, Vec<u8>>| {
            let part = parts.get(name.as_str());
            part.map(|part| String::from_utf8_lossy(part).into_owned())
        };
        assert_eq!(text(&left), text(&right), "{label}: {name}");
    }
}

/// A one-sheet package whose worksheet has `content` inside its root element.
fn sheet_package(content: &str) -> Vec<u8> {
    let bytes = Workbook::new().save_to_buffer().unwrap();
    let xml = format!(
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">{content}</worksheet>"
    );
    with_part(&bytes, DATA, xml)
}

fn assert_contains(label: &str, text: &str, expected: &[&str]) {
    for expected in expected {
        assert!(text.contains(expected), "{label}: {expected} in {text}");
    }
}

fn formula(wb: &Workbook, sheet: &str, cell: &str) -> String {
    match wb.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula { expr, .. } => expr,
        other => panic!("{sheet}!{cell}: {other:?}"),
    }
}

/// A value or a plain formula in every cell given.
fn workbook_with(cells: &[(&str, &str, &str)]) -> Workbook {
    let mut wb = Workbook::new();
    for (sheet, cell, content) in cells {
        if wb.get_sheet_index(sheet).is_none() {
            wb.new_sheet(sheet).unwrap();
        }
        match content.strip_prefix('=') {
            Some(formula) => wb.set_cell_formula(sheet, cell, formula).unwrap(),
            None => wb.set_cell_value(sheet, cell, *content).unwrap(),
        }
    }
    wb
}

/// The places that name cells of the data sheet, after five rows were inserted
/// above it. Pivot tables stay as they are.
#[test]
fn every_holder_of_the_edited_sheet_moves_with_inserted_rows() {
    let input = rich_workbook();
    for (mode, saved) in edited(&input, |wb| wb.insert_rows(DATA_SHEET, 1, 5)) {
        assert_contains(
            mode,
            &part_text(&saved, DATA),
            &[
                "<dimension ref=\"A6:J12\"/>",
                // Array formula and data table.
                "ref=\"D6:D8\"",
                "_xlfn._xlws.SORT(B7:B9)",
                "ref=\"B10:C11\"",
                "r1=\"F10\" r2=\"F11\"",
                // View positions, also of the custom view.
                "topLeftCell=\"B7\"",
                "activeCell=\"B7\" sqref=\"B7\"",
                "topLeftCell=\"B6\"",
                "activeCell=\"B6\" sqref=\"B6\"",
                // Ranges.
                "<mergeCell ref=\"E8:F9\"/>",
                "<autoFilter ref=\"A6:B9\">",
                "<sortState ref=\"A7:B9\"><sortCondition descending=\"1\" ref=\"B7:B9\"/>",
                "sqref=\"F10:F11\" name=\"Inputs\"",
                "<inputCells r=\"F10\"",
                "<ignoredError sqref=\"A6:A9\"",
                "<conditionalFormatting sqref=\"A6:A9\"",
                "TODAY()-A6&lt;7",
                "sqref=\"F10:F11\"><formula1>",
                "<hyperlink ref=\"A7\"",
                "<hyperlink ref=\"A8\"",
                "<brk id=\"9\" max=\"16383\"",
                "<brk id=\"5\" max=\"1048575\"",
                // Extensions.
                "<xm:sqref>B7:B9</xm:sqref></x14:conditionalFormatting>",
                "<xm:f>Notes!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C6</xm:sqref>",
                "<xm:f>Data!B7:B9</xm:f><xm:sqref>C7</xm:sqref>",
                // Embedded object and form control.
                "<xdr:row>13</xdr:row><xdr:rowOff>0</xdr:rowOff></from>",
                "<xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></to>",
                "<xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></to>",
            ],
        );
        assert_contains(
            mode,
            &part_text(&saved, CONTROL_VML),
            &[
                "<x:Anchor>3, 0, 13, 0, 5, 0, 14, 0</x:Anchor>",
                "<x:Anchor>6, 0, 13, 0, 7, 0, 15, 0</x:Anchor>",
            ],
        );
        assert_contains(
            mode,
            &part_text(&saved, CONTROL_PROPERTIES),
            &["fmlaLink=\"$F$10\""],
        );
        assert_contains(
            mode,
            &part_text(&saved, TABLE),
            &[
                "ref=\"H6:J9\"",
                "<autoFilter ref=\"H6:J9\"><filterColumn colId=\"1\">",
                "<sortState ref=\"H7:J9\"><sortCondition ref=\"J7:J9\"/>",
            ],
        );
        assert_contains(
            mode,
            &part_text(&saved, CHART),
            &["Data!$B$6</c:f>", "Data!$B$7:$B$9</c:f>"],
        );
        assert_contains(
            mode,
            &part_text(&saved, WORKBOOK),
            &["Data!$A$6:$B$9<", "Data!$A$6<"],
        );
        let (before, after) = (parts(&input), parts(&saved));
        for part in before.keys().filter(|path| path.contains("pivot")) {
            assert!(before[part] == after[part], "{mode}: {part}");
        }
    }
}

/// Columns take the same way as rows; filter criteria are stored by their
/// distance from the first column of the filter.
#[test]
fn holders_follow_inserted_and_removed_columns() {
    let insert: Edit = |wb| wb.insert_cols(DATA_SHEET, "B", 2);
    for (mode, saved) in edited(&rich_workbook(), insert) {
        assert_contains(
            mode,
            &part_text(&saved, DATA),
            &[
                "<autoFilter ref=\"A1:D4\"><filterColumn colId=\"0\"",
                "<filterColumn colId=\"3\"><customFilters",
                "<brk id=\"7\" max=\"1048575\"",
                "sqref=\"H5:H6\" name=\"Inputs\"",
                "<xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row>",
            ],
        );
        assert_contains(mode, &part_text(&saved, CONTROL_PROPERTIES), &["\"$H$5\""]);
    }

    let remove: Edit = |wb| {
        wb.remove_cols(DATA_SHEET, "A", 1)?;
        // The first of the three table columns, H before the first edit.
        wb.remove_cols(DATA_SHEET, "G", 1)
    };
    for (mode, saved) in edited(&rich_workbook(), remove) {
        let sheet = part_text(&saved, DATA);
        assert_contains(
            mode,
            &sheet,
            &["<autoFilter ref=\"A1:A4\"><filterColumn colId=\"0\"><customFilters"],
        );
        assert!(!sheet.contains("ignoredError"), "{mode}: {sheet}");
        assert_contains(
            mode,
            &part_text(&saved, TABLE),
            &[
                "<autoFilter ref=\"G1:H4\"><filterColumn colId=\"0\"><dynamicFilter",
                "<tableColumns count=\"2\"><tableColumn id=\"2\"",
            ],
        );
    }
}

/// An element goes with the last of its cells, and its list with the last
/// element.
#[test]
fn holders_go_with_their_cells() {
    let remove: Edit = |wb| wb.remove_rows(DATA_SHEET, 5, 2);
    for (mode, saved) in edited(&rich_workbook(), remove) {
        let sheet = part_text(&saved, DATA);
        for gone in ["protectedRange", "<dataValidations", "dataTable"] {
            assert!(!sheet.contains(gone), "{mode}: {gone} in {sheet}");
        }
        assert_contains(
            mode,
            &sheet,
            &["<inputCells r=\"F5\" val=\"5\" deleted=\"1\"/>"],
        );
        // The linked cell of the check box is gone.
        assert_contains(
            mode,
            &part_text(&saved, CONTROL_PROPERTIES),
            &["fmlaLink=\"#REF!\" lockText=\"1\""],
        );
    }

    // The sparkline on C2 and the extended validation on C1.
    let remove: Edit = |wb| wb.remove_col(DATA_SHEET, "C");
    for (mode, saved) in edited(&rich_workbook(), remove) {
        let sheet = part_text(&saved, DATA);
        for gone in ["x14:dataValidation", "x14:sparkline"] {
            assert!(!sheet.contains(gone), "{mode}: {gone} in {sheet}");
        }
        assert_contains(mode, &sheet, &["<x14:conditionalFormattings>"]);
        let reopened = Workbook::open_from_buffer(&saved).unwrap();
        assert!(reopened.get_sparklines(DATA_SHEET).unwrap().is_empty());
    }
}

#[test]
fn a_loaded_sparkline_goes_with_its_cell() {
    let mut wb = Workbook::new();
    for location in ["C2", "C3"] {
        let config = SparklineConfig::new("Sheet1!A1:B1", location);
        wb.add_sparkline("Sheet1", &config).unwrap();
    }
    wb.remove_row("Sheet1", 2).unwrap();
    let locations = |wb: &Workbook| -> Vec<String> {
        let sparklines = wb.get_sparklines("Sheet1").unwrap();
        sparklines
            .into_iter()
            .map(|config| config.location)
            .collect()
    };
    assert_eq!(locations(&wb), ["C2"]);
    let saved = wb.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(locations(&reopened), ["C2"]);
}

/// Cell watches, smart tags, consolidation sources and threshold formulas do
/// not occur in the rich workbook.
#[test]
fn rare_holders_move_and_go() {
    let input = sheet_package(concat!(
        "<sheetData/>",
        "<scenarios sqref=\"B9 D9\"><scenario name=\"Low\"><inputCells r=\"B4\" val=\"1\"/></scenario></scenarios>",
        "<dataConsolidate><dataRefs count=\"2\"><dataRef ref=\"A4:B6\" sheet=\"sheet1\"/><dataRef ref=\"A4\"/></dataRefs></dataConsolidate>",
        "<customSheetViews><customSheetView guid=\"{00000000-0000-0000-0000-0000000000A1}\">",
        "<rowBreaks count=\"2\" manualBreakCount=\"1\"><brk id=\"3\" man=\"1\"/><brk id=\"8\"/></rowBreaks>",
        "<autoFilter ref=\"A4:B9\"/></customSheetView></customSheetViews>",
        "<conditionalFormatting sqref=\"A1\"><cfRule type=\"colorScale\" priority=\"1\"><colorScale>",
        "<cfvo type=\"formula\" val=\"$B$9\"/><cfvo type=\"num\" val=\"9\"/><color rgb=\"FFFF0000\"/><color rgb=\"FF00FF00\"/>",
        "</colorScale></cfRule></conditionalFormatting>",
        "<cellWatches><cellWatch r=\"A4\"/><cellWatch r=\"B9\"/></cellWatches>",
        "<smartTags><cellSmartTags r=\"A4\"><cellSmartTag type=\"0\"/></cellSmartTags></smartTags>",
    ));
    for (mode, saved) in edited(&input, |wb| wb.insert_rows("Sheet1", 2, 1)) {
        assert_contains(
            mode,
            &part_text(&saved, DATA),
            &[
                "<scenarios sqref=\"B10 D10\">",
                "<inputCells r=\"B5\" val=\"1\"/>",
                "<dataRef ref=\"A5:B7\" sheet=\"sheet1\"/><dataRef ref=\"A5\"/>",
                "<brk id=\"4\" man=\"1\"/><brk id=\"9\"/>",
                "<autoFilter ref=\"A5:B10\"/>",
                "val=\"$B$10\"",
                "<cellWatch r=\"A5\"/><cellWatch r=\"B10\"/>",
                "<cellSmartTags r=\"A5\">",
            ],
        );
    }
    for (mode, saved) in edited(&input, |wb| wb.remove_row("Sheet1", 4)) {
        let sheet = part_text(&saved, DATA);
        assert_contains(
            mode,
            &sheet,
            &[
                "<dataRefs count=\"1\"><dataRef ref=\"A4:B5\" sheet=\"sheet1\"/></dataRefs>",
                "<rowBreaks count=\"1\" manualBreakCount=\"0\"><brk id=\"7\"/></rowBreaks>",
                "<cellWatches><cellWatch r=\"B8\"/></cellWatches>",
            ],
        );
        assert!(!sheet.contains("smartTags"), "{mode}: {sheet}");
    }
}

/// A formula of another sheet, table, control or consolidation names the
/// edited sheet; everything else on that sheet stays.
#[test]
fn holders_on_other_sheets_follow_the_edited_sheet() {
    let input = replaced(&rich_workbook(), CONTROL_PROPERTIES, "$F$5", "Notes!$A$3");
    let input = replaced(
        &input,
        CONTROL_VML,
        "<x:Checked>1</x:Checked>",
        "<x:FmlaLink>Notes!$A$3</x:FmlaLink><x:Checked>1</x:Checked>",
    );
    let input = replaced(&input, TABLE, "ROW()*10", "Notes!$A$3*10");
    let input = replaced(&input, DATA, "TODAY()-A1&lt;7", "Notes!$A$3&lt;7");
    let input = replaced(&input, DATA, "<formula1>1<", "<formula1>Notes!$A$3<");
    let input = replaced(
        &input,
        DATA,
        "location=\"Notes!A1\"",
        "location=\"Notes!A3\"",
    );

    for (mode, saved) in edited(&input, |wb| wb.insert_rows(NOTES_SHEET, 2, 4)) {
        assert_contains(
            mode,
            &part_text(&saved, DATA),
            &[
                "Notes!$A$7&lt;7",
                "<formula1>Notes!$A$7<",
                "location=\"Notes!A7\"",
                "<xm:f>Notes!$A$1:$A$7</xm:f>",
                "<mergeCell ref=\"E3:F4\"/>",
            ],
        );
        assert_contains(
            mode,
            &part_text(&saved, TABLE),
            &["Notes!$A$7*10", "ref=\"H1:J4\""],
        );
        assert_contains(
            mode,
            &part_text(&saved, CONTROL_PROPERTIES),
            &["\"Notes!$A$7\""],
        );
        assert_contains(
            mode,
            &part_text(&saved, CONTROL_VML),
            &[
                "<x:FmlaLink>Notes!$A$7</x:FmlaLink>",
                "<x:Anchor>3, 0, 8, 0, 5, 0, 9, 0</x:Anchor>",
            ],
        );
        assert_contains(
            mode,
            &part_text(&saved, NOTES),
            &["<sortState ref=\"A1:A7\"><sortCondition ref=\"A1:A7\"/>"],
        );
    }
}

/// Only the numbers of a box and the text of a link change.
#[test]
fn control_parts_keep_everything_else() {
    let input = rich_workbook();
    for (mode, saved) in edited(&input, |wb| wb.insert_rows(DATA_SHEET, 2, 3)) {
        let vml = part_text(&input, CONTROL_VML)
            .replace("3, 0, 8, 0, 5, 0, 9, 0", "3, 0, 11, 0, 5, 0, 12, 0")
            .replace("6, 0, 8, 0, 7, 0, 10, 0", "6, 0, 11, 0, 7, 0, 13, 0");
        assert_eq!(part_text(&saved, CONTROL_VML), vml, "{mode}");
        let properties = part_text(&input, CONTROL_PROPERTIES).replace("$F$5", "$F$8");
        assert_eq!(part_text(&saved, CONTROL_PROPERTIES), properties, "{mode}");
    }
}

/// A control moves and resizes as its worksheet element says, and all parts of
/// one whose properties cannot be read stay as they are.
#[test]
fn control_parts_stay_consistent() {
    let anchor = "autoPict=\"0\" altText=\"Include tax\"><anchor moveWithCells=\"1\">";
    let position = |anchor: &str| {
        let anchor = format!("autoPict=\"0\" altText=\"Include tax\">{anchor}");
        replaced(
            &rich_workbook(),
            DATA,
            "autoPict=\"0\" altText=\"Include tax\"><anchor moveWithCells=\"1\">",
            &anchor,
        )
    };
    assert!(part_text(&rich_workbook(), DATA).contains(anchor));
    let malformed = replaced(&rich_workbook(), CONTROL_PROPERTIES, "/>", ">");
    // Two rows are inserted inside of the box, which covers row 9.
    for (input, expected) in [
        (position("<anchor>"), "3, 0, 8, 0, 5, 0, 9, 0"),
        (
            position("<anchor moveWithCells=\"1\" sizeWithCells=\"1\">"),
            "3, 0, 10, 0, 5, 0, 13, 0",
        ),
        (rich_workbook(), "3, 0, 10, 0, 5, 0, 11, 0"),
    ] {
        let edit: Edit = |wb| {
            wb.insert_rows(DATA_SHEET, 1, 2)?;
            wb.insert_rows(DATA_SHEET, 12, 2)
        };
        for (mode, saved) in edited(&input, edit) {
            let vml = part_text(&saved, CONTROL_VML);
            assert_contains(mode, &vml, &[&format!("<x:Anchor>{expected}<")]);
            let numbers: Vec<&str> = expected.split(", ").collect();
            let sheet = part_text(&saved, DATA);
            for (corner, row) in [("from", numbers[2]), ("to", numbers[6])] {
                let row = format!("<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></{corner}>");
                assert_contains(mode, &sheet, &[&row]);
            }
        }
    }
    for (_, options) in modes() {
        let mut wb = Workbook::open_from_buffer_with_options(&malformed, &options).unwrap();
        wb.insert_rows(DATA_SHEET, 1, 2).unwrap();
        let saved = wb.save_to_buffer().unwrap();
        let vml = part_text(&saved, CONTROL_VML);
        assert_contains("malformed", &vml, &["<x:Anchor>3, 0, 8, 0, 5, 0, 9, 0<"]);
        // The object next to it has no such part.
        assert_contains("malformed", &vml, &["<x:Anchor>6, 0, 10, 0, 7, 0, 12, 0<"]);
        let properties = part_text(&saved, CONTROL_PROPERTIES);
        assert_eq!(properties, part_text(&malformed, CONTROL_PROPERTIES));
    }
}

#[test]
fn created_controls_move_with_their_cell_and_link() {
    let mut wb = Workbook::new();
    let button = FormControlConfig::button("C10", "Run");
    wb.add_form_control("Sheet1", button).unwrap();
    let mut check_box = FormControlConfig::checkbox("C12", "On");
    check_box.cell_link = Some("$D$4".into());
    wb.add_form_control("Sheet1", check_box).unwrap();
    let cells = |wb: &mut Workbook| -> Vec<(String, Option<String>)> {
        let controls = wb.get_form_controls("Sheet1").unwrap();
        controls
            .into_iter()
            .map(|control| (control.cell, control.cell_link))
            .collect()
    };
    let bytes = wb.save_to_buffer().unwrap();
    let mut opened = Workbook::open_from_buffer(&bytes).unwrap();
    // One workbook has loaded its controls before the edit.
    let mut loaded = Workbook::open_from_buffer(&bytes).unwrap();
    loaded.get_form_controls("Sheet1").unwrap();

    for wb in [&mut wb, &mut opened, &mut loaded] {
        wb.insert_rows("Sheet1", 2, 5).unwrap();
        let expected = [("C15".into(), None), ("C17".into(), Some("$D$9".into()))];
        assert_eq!(cells(wb), expected);
        wb.add_form_control("Sheet1", FormControlConfig::button("E1", "New"))
            .unwrap();
        wb.remove_row("Sheet1", 9).unwrap();
        let expected = [
            ("C14".into(), None),
            ("C16".into(), Some("#REF!".into())),
            ("E1".into(), None),
        ];
        assert_eq!(cells(wb), expected);
        let saved = wb.save_to_buffer().unwrap();
        assert_package_consistent(&saved);
        let mut reopened = Workbook::open_from_buffer(&saved).unwrap();
        assert_eq!(cells(&mut reopened), expected);
        assert_contains(
            "properties",
            &part_text(&saved, "xl/ctrlProps/ctrlProp2.xml"),
            &["fmlaLink=\"#REF!\""],
        );
    }
}

#[test]
fn a_control_stays_on_the_grid() {
    let mut wb = Workbook::new();
    wb.add_form_control("Sheet1", FormControlConfig::button("A1048570", "Low"))
        .unwrap();
    wb.insert_rows("Sheet1", 1, 100).unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let mut reopened = Workbook::open_from_buffer(&saved).unwrap();
    let cell = &reopened.get_form_controls("Sheet1").unwrap()[0].cell;
    // The button is less than two rows high.
    assert_eq!(cell, "A1048575");
}

/// Notes keep the size and look of their boxes; the shape of a removed note
/// goes with it.
#[test]
fn notes_move_with_their_boxes() {
    let edit: Edit = |wb| {
        wb.insert_rows(NOTES_SHEET, 2, 3)?;
        wb.remove_row(NOTES_SHEET, 1)
    };
    for (mode, saved) in edited(&rich_workbook(), edit) {
        let vml = part_text(&saved, NOTES_VML);
        // The notes were on A1, A2 and C3.
        assert!(!vml.contains("_x0000_s3073"), "{mode}: {vml}");
        assert_contains(
            mode,
            &vml,
            &[
                "width:108pt;height:60pt;z-index:2;visibility:hidden\" fillcolor=\"#ffffe1\"",
                "<x:Anchor>1, 15, 3, 5, 3, 20, 7, 10</x:Anchor>",
                "<x:Row>3</x:Row><x:Column>0</x:Column>",
                "fillcolor=\"infoBackground [80]\"",
                "<x:Row>4</x:Row><x:Column>2</x:Column>",
            ],
        );
        assert_contains(
            mode,
            &part_text(&saved, "xl/threadedComments/threadedComment1.xml"),
            &["ref=\"C5\""],
        );
        let mut reopened = Workbook::open_from_buffer(&saved).unwrap();
        let notes = reopened.get_comments(NOTES_SHEET).unwrap();
        let cells: Vec<&str> = notes.iter().map(|note| note.cell.as_str()).collect();
        assert_eq!(cells, ["A4"], "{mode}");
    }
}

fn shared_formula_rows(first: u32, last: u32, master: &str) -> String {
    (1..=last)
        .map(|row| {
            let formula = match row {
                row if row < first => String::new(),
                row if row == first => {
                    format!("<c r=\"B{row}\"><f t=\"shared\" ref=\"B{first}:B{last}\" si=\"0\">{master}</f><v>0</v></c>")
                }
                row => format!("<c r=\"B{row}\"><f t=\"shared\" si=\"0\"/><v>0</v></c>"),
            };
            format!("<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c>{formula}</row>")
        })
        .collect()
}

/// A running total that Excel filled down: the formulas below the inserted row
/// still refer to the row above them.
#[test]
fn shared_formulas_keep_their_precedents() {
    let rows = shared_formula_rows(2, 8, "B1+A2");
    let input = sheet_package(&format!("<sheetData>{rows}</sheetData>"));
    for (_, options) in modes() {
        let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        wb.insert_rows("Sheet1", 5, 1).unwrap();
        for (cell, expected) in [("B4", "B3+A4"), ("B6", "B4+A6"), ("B7", "B6+A7")] {
            assert_eq!(formula(&wb, "Sheet1", cell), expected);
        }
        let saved = wb.save_to_buffer().unwrap();
        let wb = Workbook::open_from_buffer(&saved).unwrap();
        assert_eq!(formula(&wb, "Sheet1", "B6"), "B4+A6");

        // Removing the master leaves the others with formulas of their own.
        let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        wb.remove_row("Sheet1", 2).unwrap();
        assert_eq!(formula(&wb, "Sheet1", "B2"), "#REF!+A2");
        assert_eq!(formula(&wb, "Sheet1", "B3"), "B2+A3");
    }
}

#[test]
fn shared_formulas_of_other_sheets_follow_the_edited_sheet() {
    let mut wb = workbook_with(&[("Sheet1", "A1", "1"), ("S2", "A1", "1"), ("S3", "A1", "1")]);
    let bytes = wb.save_to_buffer().unwrap();
    let rows = shared_formula_rows(2, 6, "'S2'!A2*2");
    let content = format!("<sheetData>{rows}</sheetData>");
    let input = with_part(&bytes, DATA, part_text(&sheet_package(&content), DATA));
    wb = Workbook::open_from_buffer(&input).unwrap();
    wb.insert_rows("S2", 4, 2).unwrap();
    for (cell, expected) in [
        ("B2", "'S2'!A2*2"),
        ("B3", "'S2'!A3*2"),
        ("B4", "'S2'!A6*2"),
    ] {
        assert_eq!(formula(&wb, "Sheet1", cell), expected);
    }

    // An edit of a third sheet leaves the shared form alone.
    let mut wb = Workbook::open_from_buffer(&input).unwrap();
    wb.insert_rows("S3", 1, 1).unwrap();
    wb.set_cell_value("Sheet1", "D1", 1.0).unwrap();
    let saved = wb.save_to_buffer().unwrap();
    assert_eq!(part_text(&saved, DATA).matches("t=\"shared\"").count(), 5);
}

/// The view and a link target stay on the last row instead of refusing the
/// insertion; content is never pushed off the grid.
#[test]
fn positions_stay_at_the_edge_of_the_grid() {
    let input = sheet_package(concat!(
        "<sheetViews><sheetView workbookViewId=\"0\">",
        "<pane ySplit=\"1\" topLeftCell=\"A1048576\" activePane=\"bottomLeft\" state=\"frozen\"/>",
        "<selection pane=\"bottomLeft\" activeCell=\"XFD1048576\" sqref=\"XFD1048576 A1048570:A1048576\"/>",
        "</sheetView></sheetViews><sheetData/>",
        "<hyperlinks><hyperlink ref=\"A1\" location=\"Sheet1!B1048576\"/></hyperlinks>",
    ));
    let edit: Edit = |wb| {
        wb.insert_rows("Sheet1", 2, 3)?;
        wb.insert_cols("Sheet1", "C", 1)
    };
    for (mode, saved) in edited(&input, edit) {
        assert_contains(
            mode,
            &part_text(&saved, DATA),
            &[
                "topLeftCell=\"A1048576\"",
                "activeCell=\"XFD1048576\" sqref=\"XFD1048576 A1048573:A1048576\"",
                "location=\"Sheet1!B1048576\"",
            ],
        );
    }

    let mut wb = Workbook::new();
    let validation = DataValidationConfig::whole_number("A1048576", 1, 9);
    wb.add_data_validation("Sheet1", &validation).unwrap();
    let before = wb.save_to_buffer().unwrap();
    let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
    assert!(
        matches!(error, Error::InvalidRowNumber(1_048_577)),
        "{error}"
    );
    assert_same_parts("off grid", &wb.save_to_buffer().unwrap(), &before);
}

/// Checks that every mode refuses to insert `count` columns before the first
/// one, and rows likewise, because something would come to lie one place behind
/// the last one. Nothing changes.
fn assert_off_grid(label: &str, input: &[u8], count: u32) {
    for (mode, options) in modes() {
        let mut wb = Workbook::open_from_buffer_with_options(input, &options).unwrap();
        let before = wb.save_to_buffer().unwrap();
        let columns = wb.insert_cols("Sheet1", "A", count);
        assert!(
            matches!(columns, Err(Error::InvalidColumnNumber(16_385))),
            "{mode}: {label}: {columns:?}"
        );
        let rows = wb.insert_rows("Sheet1", 1, count);
        assert!(
            matches!(rows, Err(Error::InvalidRowNumber(1_048_577))),
            "{mode}: {label}: {rows:?}"
        );
        assert_same_parts(mode, &wb.save_to_buffer().unwrap(), &before);
    }
}

/// An insertion that would cut a range at the edge of the grid is refused like
/// one that would push a cell off it.
#[test]
fn an_insertion_never_cuts_stored_ranges() {
    let custom_view = concat!(
        r#"<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-0000000000A1}">"#,
        r#"<autoFilter ref="A1:XFC1048575"/></customSheetView></customSheetViews>"#,
    );
    let extension = concat!(
        r#"<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}">"#,
        r#"<x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1"><x14:dataValidation type="whole">"#,
        r#"<x14:formula1><xm:f>1</xm:f></x14:formula1><xm:sqref>A1:XFC1048575</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#,
    );
    let rule = concat!(
        r#"<conditionalFormatting sqref="B2 A1:XFC1048575"><cfRule type="expression" priority="1">"#,
        r#"<formula>TRUE</formula></cfRule></conditionalFormatting>"#,
    );
    let validation = concat!(
        r#"<dataValidations count="1"><dataValidation type="whole" sqref="B2 A1:XFC1048575">"#,
        r#"<formula1>1</formula1></dataValidation></dataValidations>"#,
    );
    for (count, content) in [
        (
            2,
            r#"<mergeCells count="1"><mergeCell ref="A1:XFC1048575"/></mergeCells>"#,
        ),
        // They end on the edge, but only one cell would be left.
        (
            1,
            r#"<mergeCells count="2"><mergeCell ref="XFC1:XFD1"/><mergeCell ref="A1048575:A1048576"/></mergeCells>"#,
        ),
        (2, r#"<autoFilter ref="A1:XFC1048575"/>"#),
        (2, custom_view),
        (2, rule),
        (2, validation),
        (2, extension),
        (
            2,
            r#"<protectedRanges><protectedRange name="Inputs" sqref="A1:XFC1048575"/></protectedRanges>"#,
        ),
        (
            1,
            r#"<scenarios><scenario name="Low"><inputCells r="XFD1048576" val="1"/></scenario></scenarios>"#,
        ),
        (
            2,
            r#"<hyperlinks><hyperlink ref="A1:XFC1048575" location="Sheet1!A1"/></hyperlinks>"#,
        ),
    ] {
        let input = sheet_package(&format!("<sheetData/>{content}"));
        assert_off_grid(content, &input, count);
    }

    let area = "Sheet1!$A$1:$B$2,Sheet1!$A$1:$XFC$1048575";
    let titles = "Sheet1!$XFD:$XFD,Sheet1!$1048576:$1048576";
    for (count, name, value) in [
        (2, "_xlnm.Print_Area", area),
        (1, "_xlnm.Print_Titles", titles),
        // Names match in any letter case.
        (2, "_xlnm.print_area", area),
        (1, "_XLNM.PRINT_TITLES", titles),
    ] {
        let mut wb = Workbook::new();
        wb.set_defined_name(name, value, Some("Sheet1"), None)
            .unwrap();
        assert_off_grid(name, &wb.save_to_buffer().unwrap(), count);
    }
}

/// The range of a filter may end on the last column and stay there, but its
/// criteria belong to one column each.
#[test]
fn an_insertion_never_drops_a_filter_criterion() {
    let input = sheet_package(concat!(
        r#"<sheetData/><autoFilter ref="A1:XFD9"><filterColumn colId="16383">"#,
        r#"<filters><filter val="x"/></filters></filterColumn></autoFilter>"#,
    ));
    for (mode, options) in modes() {
        let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        let error = wb.insert_cols("Sheet1", "A", 1).unwrap_err();
        assert!(
            matches!(error, Error::InvalidColumnNumber(16_385)),
            "{mode}: {error}"
        );
        let same = part_text(&wb.save_to_buffer().unwrap(), DATA);
        assert_eq!(same, part_text(&input, DATA), "{mode}");
    }
}

/// A sheet with a table without cells, which no check of cells protects.
fn table_package(range: &str) -> Vec<u8> {
    let column = |name: &str| TableColumn {
        name: name.to_string(),
        totals_row_function: None,
        totals_row_label: None,
    };
    let table = TableConfig {
        name: "Sales".to_string(),
        display_name: "Sales".to_string(),
        range: range.to_string(),
        columns: vec![column("Product"), column("Price")],
        show_header_row: false,
        auto_filter: false,
        ..TableConfig::default()
    };
    let mut wb = Workbook::new();
    wb.add_table("Sheet1", &table).unwrap();
    wb.save_to_buffer().unwrap()
}

/// The defect: the last column went off the grid and its definition with it.
#[test]
fn an_insertion_never_cuts_a_table() {
    let refused: [(&str, Edit); 5] = [
        ("XFC1:XFD10", |wb| wb.insert_cols("Sheet1", "A", 1)),
        ("XFC1:XFD10", |wb| wb.insert_cols("Sheet1", "XFD", 1)),
        ("XFB1:XFC10", |wb| wb.insert_cols("Sheet1", "A", 2)),
        ("XFB1:XFC10", |wb| wb.insert_cols("Sheet1", "XFC", 3)),
        ("A1:B1048575", |wb| wb.insert_rows("Sheet1", 1, 2)),
    ];
    for (range, edit) in refused {
        let input = table_package(range);
        for (mode, options) in modes() {
            let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
            let before = wb.save_to_buffer().unwrap();
            let error = edit(&mut wb).expect_err(range);
            assert!(
                matches!(
                    error,
                    Error::InvalidColumnNumber(16_385..) | Error::InvalidRowNumber(1_048_577)
                ),
                "{mode}: {range}: {error}"
            );
            assert_same_parts(mode, &wb.save_to_buffer().unwrap(), &before);
        }
    }

    let accepted: [(&str, Edit, &str); 3] = [
        (
            "XFB1:XFC10",
            |wb| wb.insert_cols("Sheet1", "A", 1),
            "XFC1:XFD10",
        ),
        (
            "A1:B1048575",
            |wb| wb.insert_rows("Sheet1", 1, 1),
            "A2:B1048576",
        ),
        // It ends on the last row already and stays there.
        (
            "A1:B1048576",
            |wb| wb.insert_rows("Sheet1", 1, 1),
            "A2:B1048576",
        ),
    ];
    for (range, edit, expected) in accepted {
        for (mode, saved) in edited(&table_package(range), edit) {
            let table = part_text(&saved, TABLE);
            let expected = format!("ref=\"{expected}\"");
            let columns = ["name=\"Product\"", "name=\"Price\""];
            assert_contains(mode, &table, &[expected.as_str(), columns[0], columns[1]]);
        }
    }
}

/// With a relationship, the location of a link is a place in another workbook.
/// Only the cell of the link moves.
#[test]
fn a_place_in_another_workbook_stays() {
    let links = format!(
        concat!(
            r#"<sheetData/><hyperlinks><hyperlink xmlns:r="{}" ref="E2" r:id="rId1" location="Sheet1!A2"/>"#,
            r#"<hyperlink ref="E3" location="Sheet1!A2"/></hyperlinks>"#,
        ),
        REFERENCE_NS
    );
    let input = with_part(
        &sheet_package(&links),
        "xl/worksheets/_rels/sheet1.xml.rels",
        concat!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" "#,
            r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" "#,
            r#"Target="https://example.com/book.xlsx" TargetMode="External"/></Relationships>"#,
        ),
    );
    let cases: [(Edit, [&str; 3]); 4] = [
        (|wb| wb.insert_rows("Sheet1", 2, 1), ["E3", "E4", "A3"]),
        (|wb| wb.insert_cols("Sheet1", "A", 1), ["F2", "F3", "B2"]),
        (|wb| wb.remove_row("Sheet1", 1), ["E1", "E2", "A1"]),
        (|wb| wb.remove_col("Sheet1", "B"), ["D2", "D3", "A2"]),
    ];
    for (edit, [external, local, target]) in cases {
        for (mode, saved) in edited(&input, edit) {
            let sheet = part_text(&saved, DATA);
            let links: Vec<&str> = sheet.split("<hyperlink ").skip(1).collect();
            assert_contains(
                mode,
                links[0],
                &[&format!("ref=\"{external}\""), "location=\"Sheet1!A2\""],
            );
            assert_contains(
                mode,
                links[1],
                &[
                    &format!("ref=\"{local}\""),
                    &format!("location=\"Sheet1!{target}\""),
                ],
            );
        }
    }
}

/// A view keeps showing the cells that it showed, like its panes and selections.
#[test]
fn the_first_visible_cell_moves_with_its_cells() {
    let views = |cell: &str| {
        format!(
            concat!(
                r#"<sheetViews><sheetView workbookViewId="0" topLeftCell="{0}"><selection activeCell="{0}" sqref="{0}"/></sheetView></sheetViews>"#,
                r#"<sheetData/><customSheetViews><customSheetView guid="{{00000000-0000-0000-0000-0000000000A1}}" topLeftCell="{0}"/></customSheetViews>"#,
            ),
            cell
        )
    };
    let cases: [(&str, Edit, &str); 5] = [
        ("B8", |wb| wb.insert_rows("Sheet1", 2, 2), "B10"),
        ("B8", |wb| wb.insert_cols("Sheet1", "A", 1), "C8"),
        ("B8", |wb| wb.remove_rows("Sheet1", 2, 3), "B5"),
        ("B8", |wb| wb.remove_col("Sheet1", "B"), "B8"),
        (
            "XFD1048576",
            |wb| wb.insert_rows("Sheet1", 2, 2),
            "XFD1048576",
        ),
    ];
    for (before, edit, after) in cases {
        for (mode, saved) in edited(&sheet_package(&views(before)), edit) {
            let sheet = part_text(&saved, DATA);
            let expected = format!("topLeftCell=\"{after}\"");
            assert_eq!(sheet.matches(&expected).count(), 2, "{mode}: {sheet}");
            assert_contains(mode, &sheet, &[&format!("activeCell=\"{after}\"")]);
        }
    }
}

#[test]
fn a_link_to_the_last_row_survives_an_insertion() {
    let mut wb = Workbook::new();
    let target = HyperlinkType::Internal("Sheet1!B1048576".into());
    wb.set_cell_hyperlink("Sheet1", "A1", target.clone(), None, None)
        .unwrap();
    wb.insert_rows("Sheet1", 2, 1).unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    let link = reopened.get_cell_hyperlink("Sheet1", "A1").unwrap();
    assert_eq!(link.unwrap().link_type, target);
}

/// A refused edit of an opened workbook changes no part, in memory or saved.
#[test]
fn a_refused_edit_changes_nothing() {
    let input = rich_workbook();
    let header_row: Edit = |wb| wb.remove_rows(DATA_SHEET, 1, 1);
    let all_columns: Edit = |wb| wb.remove_cols(DATA_SHEET, "H", 3);
    let off_grid: Edit = |wb| wb.insert_rows(DATA_SHEET, 1, 1_048_570);
    for (mode, options) in modes() {
        for edit in [header_row, all_columns, off_grid] {
            let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
            let before = wb.save_to_buffer().unwrap();
            edit(&mut wb).unwrap_err();
            assert_same_parts(mode, &wb.save_to_buffer().unwrap(), &before);
        }
    }
}

/// Rows with values, formulas, a note, a link, a break and a validation each.
fn dense_workbook(rows: u32) -> Workbook {
    let mut wb = workbook_with(&[
        ("Sheet1", "A1", "head"),
        ("Other", "A1", "=SUM(Sheet1!A2:A9)"),
    ]);
    for row in 2..=rows {
        wb.set_cell_value("Sheet1", &format!("A{row}"), f64::from(row))
            .unwrap();
        wb.set_cell_formula(
            "Sheet1",
            &format!("B{row}"),
            &format!("A{row}+B{}", row - 1),
        )
        .unwrap();
        wb.insert_page_break("Sheet1", row).unwrap();
        let cell = format!("C{row}");
        wb.add_comment(
            "Sheet1",
            &CommentConfig {
                cell: cell.clone(),
                author: "Ann".into(),
                text: cell.clone(),
            },
        )
        .unwrap();
        let target = HyperlinkType::External(format!("https://example.com/{row}"));
        wb.set_cell_hyperlink("Sheet1", &cell, target, None, None)
            .unwrap();
        let validation = DataValidationConfig::whole_number(&format!("D{row}"), 1, 9);
        wb.add_data_validation("Sheet1", &validation).unwrap();
        wb.merge_cells("Sheet1", &format!("E{row}"), &format!("F{row}"))
            .unwrap();
    }
    wb
}

#[test]
fn a_band_is_removed_like_its_rows_and_columns_one_by_one() {
    type Pair = (Edit, Edit);
    let rows: Pair = (
        |wb| wb.remove_rows("Sheet1", 5, 7),
        |wb| (0..7).try_for_each(|_| wb.remove_row("Sheet1", 5)),
    );
    let past_the_end: Pair = (
        |wb| wb.remove_rows("Sheet1", 10, 1_048_576),
        |wb| (0..11).try_for_each(|_| wb.remove_row("Sheet1", 10)),
    );
    let columns: Pair = (
        |wb| wb.remove_cols("Sheet1", "B", 4),
        |wb| (0..4).try_for_each(|_| wb.remove_col("Sheet1", "B")),
    );
    let bytes = dense_workbook(20).save_to_buffer().unwrap();
    for (band, single) in [rows, past_the_end, columns] {
        for ((mode, band), (_, single)) in
            edited(&bytes, band).into_iter().zip(edited(&bytes, single))
        {
            assert_same_parts(mode, &band, &single);
        }
    }

    let mut wb = Workbook::open_from_buffer(&bytes).unwrap();
    let before = wb.save_to_buffer().unwrap();
    wb.remove_rows("Sheet1", 5, 0).unwrap();
    wb.remove_cols("Sheet1", "B", 0).unwrap();
    assert_same_parts("no rows", &wb.save_to_buffer().unwrap(), &before);
    assert!(matches!(
        wb.remove_rows("Sheet1", 0, 2),
        Err(Error::InvalidRowNumber(0))
    ));
    assert!(matches!(
        wb.remove_rows("Missing", 1, 1),
        Err(Error::SheetNotFound { .. })
    ));
}

/// `rows` rows of ten numbers on the sheet `Data` beside an empty `Sheet1`.
fn number_sheet(rows: u32) -> Workbook {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    let row = vec![CellValue::Number(1.0); 10];
    wb.set_sheet_data("Data", vec![row; rows as usize], 1, 1)
        .unwrap();
    wb
}

fn fastest(runs: usize, mut operation: impl FnMut()) -> Duration {
    (0..runs)
        .map(|_| {
            let start = Instant::now();
            operation();
            start.elapsed()
        })
        .min()
        .unwrap()
}

#[test]
fn a_band_is_removed_much_faster_than_its_rows() {
    let mut wb = number_sheet(10_000);
    let one_by_one = fastest(1, || {
        for _ in 0..50 {
            wb.remove_row("Data", 5).unwrap();
        }
    });
    let band = fastest(3, || wb.remove_rows("Data", 5, 50).unwrap());
    assert!(band * 10 < one_by_one, "{band:?}, {one_by_one:?}");
}

/// The first edit looks once at the other sheets for formulas that name a
/// sheet. The following ones do not read their cells again.
#[test]
fn an_edit_does_not_scan_unrelated_sheets() {
    let time = |rows: u32| {
        let mut wb = number_sheet(rows);
        wb.insert_rows("Sheet1", 1, 1).unwrap();
        fastest(5, || wb.insert_rows("Sheet1", 1, 1).unwrap())
    };
    let (small, large) = (time(5_000), time(40_000));
    let floor = Duration::from_micros(500);
    assert!(large < small.max(floor) * 3 / 2, "{small:?}, {large:?}");
}

/// The anchors of a drawing honour their own settings; see
/// `drawing_roundtrip.rs` for all of them.
#[test]
fn drawing_anchors_follow_a_removed_band() {
    let edit: Edit = |wb| wb.remove_rows(DRAWING_SHEET, 2, 3);
    for (mode, saved) in edited(&rich_workbook(), edit) {
        let drawing = part_text(&saved, "xl/drawings/drawing1.xml");
        // The group covered rows 8 to 10.
        assert_contains(mode, &drawing, &[
            "<xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col>",
        ]);
    }
}
