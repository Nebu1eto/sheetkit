//! What an open accepts, preserves and rejects at the package level: sheets
//! that are not worksheets, a missing styles part, missing parts in general,
//! the cost of resolving relationships, and compound files.

mod support;

use std::collections::BTreeMap;
use std::io::{Cursor, Write as _};
use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::comment::CommentConfig;
use sheetkit_core::control::FormControlConfig;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::image::{ImageConfig, ImageFormat};
use sheetkit_core::shape::{ShapeConfig, ShapeType};
use sheetkit_core::sheet::SheetVisibility;
use sheetkit_core::slicer::SlicerConfig;
use sheetkit_core::sparkline::SparklineConfig;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};

use support::package::{
    assert_package_consistent, content_type, package_problems, part_text, parts, relationships,
    rezip,
};
use support::rich_fixture::{chart_sheet_workbook, rich_workbook};

type Parts = BTreeMap<String, Vec<u8>>;

const CHART_SHEET: &str = "xl/chartsheets/sheet1.xml";
const CHART_SHEET_DRAWING: &str = "xl/drawings/drawing1.xml";
const CHART_SHEET_CHART: &str = "xl/charts/chart1.xml";
const CONTENT_TYPES: &str = "[Content_Types].xml";
const WORKBOOK: &str = "xl/workbook.xml";
const WORKBOOK_RELS: &str = "xl/_rels/workbook.xml.rels";
const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIP_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORKSHEET_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

/// Every way to open a workbook without a password.
fn modes() -> [(&'static str, OpenOptions); 5] {
    let options = |mode| OpenOptions::new().read_mode(mode);
    [
        ("Lazy", options(ReadMode::Lazy)),
        ("Eager", options(ReadMode::Eager)),
        (
            "Eager with EagerLoad",
            options(ReadMode::Eager).aux_parts(AuxParts::EagerLoad),
        ),
        (
            "Lazy with EagerLoad",
            options(ReadMode::Lazy).aux_parts(AuxParts::EagerLoad),
        ),
        ("Stream", options(ReadMode::Stream)),
    ]
}

fn open(bytes: &[u8], options: &OpenOptions) -> Workbook {
    Workbook::open_from_buffer_with_options(bytes, options).unwrap()
}

/// Error of an open that must fail.
fn open_error(bytes: &[u8]) -> Error {
    match Workbook::open_from_buffer(bytes) {
        Ok(_) => panic!("the package must not open"),
        Err(error) => error,
    }
}

/// Replaces the only occurrence of `from` in a text part.
fn replace(parts: &mut Parts, path: &str, from: &str, to: &str) {
    let text = String::from_utf8(parts[path].clone()).unwrap();
    assert_eq!(text.matches(from).count(), 1, "{path}: {from}");
    parts.insert(path.to_string(), text.replace(from, to).into_bytes());
}

fn add_part(parts: &mut Parts, path: &str, content_type: &str, content: &str) {
    parts.insert(path.to_string(), content.as_bytes().to_vec());
    replace(
        parts,
        CONTENT_TYPES,
        "</Types>",
        &format!("<Override PartName=\"/{path}\" ContentType=\"{content_type}\"/></Types>"),
    );
}

/// The chart sheet "Chart1" between the worksheets "Data" and "Tail", with
/// the name "Local" scoped to "Tail".
fn chart_sheet_between_worksheets() -> Vec<u8> {
    let mut parts = parts(&chart_sheet_workbook());
    add_part(
        &mut parts,
        "xl/worksheets/sheet2.xml",
        WORKSHEET_TYPE,
        &format!(
            "<worksheet xmlns=\"{MAIN_NS}\"><sheetData><row r=\"1\"><c r=\"A1\">\
             <f>SUM(Data!B2:B4)</f><v>0</v></c></row></sheetData></worksheet>"
        ),
    );
    replace(
        &mut parts,
        WORKBOOK,
        "</sheets>",
        "<sheet name=\"Tail\" sheetId=\"3\" r:id=\"rId9\"/></sheets><definedNames>\
         <definedName name=\"Local\" localSheetId=\"2\">Tail!$A$1</definedName></definedNames>",
    );
    replace(
        &mut parts,
        WORKBOOK_RELS,
        "</Relationships>",
        &format!(
            "<Relationship Id=\"rId9\" Type=\"{RELATIONSHIP_NS}/worksheet\" \
             Target=\"worksheets/sheet2.xml\"/></Relationships>"
        ),
    );
    rezip(&parts)
}

/// Asserts that `output` holds the listed parts of `input` byte for byte.
fn assert_same_parts(input: &[u8], output: &[u8], paths: &[&str], context: &str) {
    let (input, output) = (parts(input), parts(output));
    for path in paths {
        assert!(
            input[*path] == output[*path],
            "{context}: {path} changed to {}",
            String::from_utf8_lossy(&output[*path])
        );
    }
}

/// Asserts that the chart sheet of the fixture survived a save.
fn assert_chart_sheet_kept(input: &[u8], output: &[u8], context: &str) {
    assert_same_parts(input, output, &[CHART_SHEET, CHART_SHEET_DRAWING], context);
    let (input, output_parts) = (parts(input), parts(output));
    assert_eq!(
        relationships(&input, CHART_SHEET),
        relationships(&output_parts, CHART_SHEET),
        "{context}"
    );
    assert_eq!(
        content_type(&input, CHART_SHEET),
        content_type(&output_parts, CHART_SHEET),
        "{context}"
    );
    assert_package_consistent(output);
}

fn assert_opaque<T>(result: Result<T>, sheet: &str, kind: &str, context: &str) {
    match result {
        Err(Error::InvalidArgument(message)) => assert_eq!(
            message,
            format!("sheet '{sheet}' is a {kind} and cannot be read or edited"),
            "{context}"
        ),
        Err(error) => panic!("{context}: {error}"),
        Ok(_) => panic!("{context}: must be rejected"),
    }
}

#[test]
fn chart_sheet_opens_in_every_mode_and_survives_an_edit() {
    let input = chart_sheet_workbook();
    for (mode, options) in modes() {
        let untouched = open(&input, &options).save_to_buffer().unwrap();
        assert_chart_sheet_kept(&input, &untouched, mode);

        let mut workbook = open(&input, &options);
        assert_eq!(workbook.sheet_names(), ["Data", "Chart1"], "{mode}");
        assert_opaque(
            workbook.get_cell_value("Chart1", "A1"),
            "Chart1",
            "chart sheet",
            mode,
        );
        workbook.set_cell_value("Data", "A1", "edited").unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_chart_sheet_kept(&input, &output, mode);
        assert_same_parts(&input, &output, &[CHART_SHEET_CHART], mode);

        let reopened = open(&output, &options);
        assert_eq!(reopened.sheet_names(), ["Data", "Chart1"], "{mode}");
        assert_eq!(
            reopened.get_cell_value("Data", "A1").unwrap(),
            CellValue::String("edited".to_string()),
            "{mode}"
        );
    }
}

#[test]
fn chart_sheet_can_be_renamed_hidden_activated_and_used_as_a_scope() {
    let input = chart_sheet_between_worksheets();
    for (mode, options) in modes() {
        let mut workbook = open(&input, &options);
        workbook.set_sheet_name("Chart1", "Sales").unwrap();
        workbook.set_active_sheet("Sales").unwrap();
        workbook
            .set_defined_name("OnChart", "Data!$B$1", Some("Sales"), None)
            .unwrap();
        workbook.set_active_sheet("Tail").unwrap();
        workbook
            .set_sheet_visibility("Sales", SheetVisibility::Hidden)
            .unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_chart_sheet_kept(&input, &output, mode);
        assert_same_parts(
            &input,
            &output,
            &[CHART_SHEET_CHART, "xl/worksheets/sheet1.xml"],
            mode,
        );
        // The active sheet is the only one with a selected tab.
        let view = "<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews>";
        let mut tail = parts(&output);
        replace(&mut tail, "xl/worksheets/sheet2.xml", view, "");
        assert_same_parts(&input, &rezip(&tail), &["xl/worksheets/sheet2.xml"], mode);

        let reopened = open(&output, &options);
        assert_eq!(reopened.sheet_names(), ["Data", "Sales", "Tail"], "{mode}");
        assert_eq!(reopened.get_active_sheet(), "Tail", "{mode}");
        assert_eq!(
            reopened.get_sheet_visibility("Sales").unwrap(),
            SheetVisibility::Hidden,
            "{mode}"
        );
        for (name, sheet) in [("Local", "Tail"), ("OnChart", "Sales")] {
            let found = reopened.get_defined_name(name, Some(sheet)).unwrap();
            assert!(found.is_some(), "{mode}: {name} left {sheet}");
        }
    }
}

#[test]
fn every_edit_of_a_chart_sheet_is_rejected_without_a_trace() {
    type Edit = (&'static str, fn(&mut Workbook) -> Result<()>);
    let edits: &[Edit] = &[
        ("set_cell_value", |w| w.set_cell_value("Chart1", "A1", 1.0)),
        ("set_cell_formula", |w| {
            w.set_cell_formula("Chart1", "A1", "1+1")
        }),
        ("set_row_height", |w| w.set_row_height("Chart1", 1, 20.0)),
        ("set_col_width", |w| w.set_col_width("Chart1", "A", 20.0)),
        ("insert_rows", |w| w.insert_rows("Chart1", 1, 1)),
        ("remove_col", |w| w.remove_col("Chart1", "A")),
        ("merge_cells", |w| w.merge_cells("Chart1", "A1", "B2")),
        ("insert_page_break", |w| w.insert_page_break("Chart1", 5)),
        ("set_auto_filter", |w| w.set_auto_filter("Chart1", "A1:B2")),
        ("unprotect_sheet", |w| w.unprotect_sheet("Chart1")),
        ("add_comment", |w| {
            w.add_comment(
                "Chart1",
                &CommentConfig {
                    cell: "A1".to_string(),
                    author: "Ann".to_string(),
                    text: "note".to_string(),
                },
            )
        }),
        ("remove_comment", |w| w.remove_comment("Chart1", "A1")),
        ("add_threaded_comment", |w| {
            w.add_threaded_comment(
                "Chart1",
                "A1",
                &ThreadedCommentInput {
                    author: "Ann".to_string(),
                    text: "thread".to_string(),
                    parent_id: None,
                },
            )
            .map(drop)
        }),
        ("add_table", |w| {
            w.add_table(
                "Chart1",
                &TableConfig {
                    name: "Sales".to_string(),
                    display_name: "Sales".to_string(),
                    range: "A1:A3".to_string(),
                    columns: vec![TableColumn {
                        name: "Amount".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    }],
                    ..TableConfig::default()
                },
            )
        }),
        ("add_sparkline", |w| {
            w.add_sparkline("Chart1", &SparklineConfig::new("Data!B2:B4", "A1"))
        }),
        ("add_form_control", |w| {
            w.add_form_control("Chart1", FormControlConfig::button("A1", "Run"))
        }),
        ("add_slicer", |w| {
            w.add_slicer(
                "Chart1",
                &SlicerConfig {
                    name: "Pick".to_string(),
                    cell: "A1".to_string(),
                    table_name: "Sales".to_string(),
                    column_name: "Amount".to_string(),
                    caption: None,
                    style: None,
                    width: None,
                    height: None,
                    show_caption: None,
                    column_count: None,
                },
            )
        }),
        ("add_image", |w| {
            w.add_image(
                "Chart1",
                &ImageConfig {
                    data: vec![0x89, b'P', b'N', b'G'],
                    format: ImageFormat::Png,
                    from_cell: "A1".to_string(),
                    width_px: 10,
                    height_px: 10,
                },
            )
        }),
        ("add_shape", |w| {
            w.add_shape(
                "Chart1",
                &ShapeConfig {
                    shape_type: ShapeType::Rect,
                    from_cell: "A1".to_string(),
                    to_cell: "B2".to_string(),
                    text: None,
                    fill_color: None,
                    line_color: None,
                    line_width: None,
                },
            )
        }),
        ("add_chart", |w| {
            w.add_chart(
                "Chart1",
                "A1",
                "F9",
                &ChartConfig {
                    chart_type: ChartType::Col,
                    title: None,
                    series: vec![ChartSeries {
                        name: "Amount".to_string(),
                        categories: String::new(),
                        values: "Data!$B$2:$B$4".to_string(),
                        x_values: None,
                        bubble_sizes: None,
                    }],
                    show_legend: false,
                    view_3d: None,
                },
            )
        }),
        ("delete_chart", |w| w.delete_chart("Chart1", "A1")),
        ("delete_sheet", |w| w.delete_sheet("Chart1")),
        ("copy_sheet", |w| w.copy_sheet("Chart1", "Copy").map(drop)),
    ];

    let input = chart_sheet_between_worksheets();
    for (mode, options) in modes() {
        let untouched = open(&input, &options).save_to_buffer().unwrap();
        for (name, edit) in edits {
            let mut workbook = open(&input, &options);
            let context = format!("{name} in {mode}");
            assert_opaque(edit(&mut workbook), "Chart1", "chart sheet", &context);
            assert_eq!(workbook.sheet_names(), ["Data", "Chart1", "Tail"]);
            assert!(
                parts(&workbook.save_to_buffer().unwrap()) == parts(&untouched),
                "{context} changed the workbook"
            );
        }

        let mut workbook = open(&input, &options);
        let kind = "chart sheet";
        assert_opaque(workbook.get_rows("Chart1"), "Chart1", kind, mode);
        assert_opaque(workbook.get_comments("Chart1"), "Chart1", kind, mode);
        assert_opaque(workbook.get_sparklines("Chart1"), "Chart1", kind, mode);
        assert_opaque(workbook.worksheet_xml_ref("Chart1"), "Chart1", kind, mode);
        assert_opaque(workbook.open_sheet_reader("Chart1"), "Chart1", kind, mode);
        assert_opaque(
            workbook.open_sheet_reader_owned("Chart1"),
            "Chart1",
            kind,
            mode,
        );
    }
}

#[test]
fn edits_that_visit_every_sheet_pass_over_a_chart_sheet() {
    let input = chart_sheet_between_worksheets();
    for (mode, options) in modes() {
        let mut workbook = open(&input, &options);
        workbook.calculate_all().unwrap();
        assert_eq!(
            workbook.evaluate_formula("Data", "SUM(B2:B4)").unwrap(),
            CellValue::Number(60.0),
            "{mode}"
        );
        workbook.insert_rows("Data", 1, 1).unwrap();
        workbook.set_cell_value("Data", "B3", 100.0).unwrap();
        workbook.calculate_all().unwrap();

        let output = workbook.save_to_buffer().unwrap();
        assert_chart_sheet_kept(&input, &output, mode);
        assert!(
            part_text(&output, CHART_SHEET_CHART).contains("Data!$B$3:$B$5"),
            "{mode}: the chart did not follow its data"
        );
        let reopened = open(&output, &options);
        let CellValue::Formula { expr, result } = reopened.get_cell_value("Tail", "A1").unwrap()
        else {
            panic!("{mode}: Tail!A1 lost its formula");
        };
        assert_eq!(expr, "SUM(Data!B3:B5)", "{mode}");
        assert_eq!(result.as_deref(), Some(&CellValue::Number(150.0)), "{mode}");
    }
}

#[test]
fn sheet_lifecycle_around_a_chart_sheet_keeps_every_part_with_its_sheet() {
    let input = chart_sheet_between_worksheets();
    for (mode, options) in modes() {
        let mut workbook = open(&input, &options);
        workbook.new_sheet("New").unwrap();
        workbook.set_cell_value("New", "A1", "new").unwrap();
        workbook.copy_sheet("Data", "Copy").unwrap();
        workbook.set_cell_value("Copy", "A1", "copy").unwrap();
        let mut writer = workbook.new_stream_writer("Streamed").unwrap();
        writer
            .write_row(1, &[CellValue::String("streamed".to_string())])
            .unwrap();
        workbook.apply_stream_writer(writer).unwrap();
        workbook.set_sheet_name("Tail", "End").unwrap();
        workbook.delete_sheet("Data").unwrap();
        workbook.delete_sheet("New").unwrap();
        workbook.new_sheet("Again").unwrap();
        workbook.set_cell_value("Again", "A1", "again").unwrap();

        let output = workbook.save_to_buffer().unwrap();
        let reopened = open(&output, &options);
        // It replaces the deleted active sheet, so its tab is selected.
        assert_eq!(reopened.get_active_sheet(), "Chart1", "{mode}");
        let mut unselected = parts(&output);
        replace(&mut unselected, CHART_SHEET, " tabSelected=\"1\"", "");
        assert_chart_sheet_kept(&input, &rezip(&unselected), mode);
        assert_eq!(
            reopened.sheet_names(),
            ["Chart1", "End", "Copy", "Streamed", "Again"],
            "{mode}"
        );
        for (sheet, text) in [
            ("Copy", "copy"),
            ("Streamed", "streamed"),
            ("Again", "again"),
        ] {
            assert_eq!(
                reopened.get_cell_value(sheet, "A1").unwrap(),
                CellValue::String(text.to_string()),
                "{mode}: {sheet}"
            );
        }
        let local = reopened.get_defined_name("Local", Some("End")).unwrap();
        assert!(local.is_some(), "{mode}: the name left its sheet");
    }
}

#[test]
fn a_chart_sheet_may_be_filtered_active_or_the_only_visible_sheet() {
    let mut parts = parts(&chart_sheet_between_worksheets());
    replace(
        &mut parts,
        WORKBOOK,
        "name=\"Data\"",
        "name=\"Data\" state=\"hidden\"",
    );
    replace(
        &mut parts,
        WORKBOOK,
        "name=\"Tail\"",
        "name=\"Tail\" state=\"hidden\"",
    );
    replace(
        &mut parts,
        WORKBOOK,
        "windowHeight=\"9000\"",
        "windowHeight=\"9000\" activeTab=\"1\"",
    );
    let input = rezip(&parts);
    for (mode, options) in modes() {
        let options = options.sheets(vec!["Chart1".to_string()]).sheet_rows(1);
        let mut workbook = open(&input, &options);
        assert_eq!(workbook.get_active_sheet(), "Chart1", "{mode}");
        assert_opaque(
            workbook.get_cell_value("Chart1", "A1"),
            "Chart1",
            "chart sheet",
            mode,
        );
        assert!(
            workbook
                .set_sheet_visibility("Chart1", SheetVisibility::Hidden)
                .is_err(),
            "{mode}: the last visible sheet was hidden"
        );
        let output = workbook.save_to_buffer().unwrap();
        assert_chart_sheet_kept(&input, &output, mode);
        assert_same_parts(
            &input,
            &output,
            &["xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"],
            mode,
        );
    }
}

/// "Data" with a note, "Extra" with a note, and the sheet "Special" with a
/// note, whose relationship type and content type the caller chooses. The
/// VML relationship of "Special" has the id rId7, which no save would
/// allocate.
fn special_sheet_workbook(root: &str, relationship: &str, sheet_type: &str) -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", "Data").unwrap();
    for sheet in ["Extra", "Special"] {
        workbook.new_sheet(sheet).unwrap();
    }
    for sheet in ["Data", "Extra", "Special"] {
        let note = CommentConfig {
            cell: "A1".to_string(),
            author: "Ann".to_string(),
            text: format!("note on {sheet}"),
        };
        workbook.add_comment(sheet, &note).unwrap();
    }
    let mut parts = parts(&workbook.save_to_buffer().unwrap());

    let special = "xl/worksheets/sheet3.xml";
    let rels = "xl/worksheets/_rels/sheet3.xml.rels";
    let vml = relationships(&parts, special)
        .into_iter()
        .find(|relationship| relationship.rel_type.ends_with("/vmlDrawing"))
        .unwrap();
    replace(
        &mut parts,
        rels,
        &format!("Id=\"{}\"", vml.id),
        "Id=\"rId7\"",
    );
    parts.insert(
        special.to_string(),
        format!(
            "<{root} xmlns=\"{MAIN_NS}\" xmlns:r=\"{RELATIONSHIP_NS}\">\
             <legacyDrawing r:id=\"rId7\"/></{root}>"
        )
        .into_bytes(),
    );
    replace(
        &mut parts,
        CONTENT_TYPES,
        &format!("PartName=\"/{special}\" ContentType=\"{WORKSHEET_TYPE}\""),
        &format!("PartName=\"/{special}\" ContentType=\"{sheet_type}\""),
    );
    let target = "Target=\"worksheets/sheet3.xml\"";
    let text = String::from_utf8(parts[WORKBOOK_RELS].clone()).unwrap();
    let entry = text
        .split_inclusive('>')
        .find(|entry| entry.contains(target))
        .unwrap();
    let retyped = entry.replace(&format!("{RELATIONSHIP_NS}/worksheet"), relationship);
    assert_ne!(entry, retyped);
    parts.insert(
        WORKBOOK_RELS.to_string(),
        text.replace(entry, &retyped).into_bytes(),
    );
    rezip(&parts)
}

#[test]
fn dialog_and_macro_sheets_keep_their_notes_when_other_sheets_change() {
    const DIALOG_TYPE: &str =
        "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml";
    let microsoft = "http://schemas.microsoft.com/office/2006/relationships";
    let strict = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    let cases = [
        (
            "dialogsheet",
            format!("{RELATIONSHIP_NS}/dialogsheet"),
            DIALOG_TYPE,
            "dialog sheet",
        ),
        (
            "dialogsheet",
            format!("{strict}/dialogsheet"),
            DIALOG_TYPE,
            "dialog sheet",
        ),
        (
            "macrosheet",
            format!("{microsoft}/xlMacrosheet"),
            "application/vnd.ms-excel.macrosheet+xml",
            "macro sheet",
        ),
        (
            "macrosheet",
            format!("{microsoft}/xlIntlMacrosheet"),
            "application/vnd.ms-excel.intlmacrosheet+xml",
            "macro sheet",
        ),
    ];
    for (root, relationship, sheet_type, kind) in cases {
        let input = special_sheet_workbook(root, &relationship, sheet_type);
        for (mode, options) in modes() {
            let context = format!("{relationship} in {mode}");
            let mut workbook = open(&input, &options);
            assert_opaque(
                workbook.get_cell_value("Special", "A1"),
                "Special",
                kind,
                &context,
            );
            // Loads the notes of "Data" only.
            let notes = workbook.get_comments("Data").unwrap();
            assert_eq!(notes[0].text, "note on Data", "{context}");
            assert_special_kept(&input, &workbook.save_to_buffer().unwrap(), &context);
            // Loads the notes of every worksheet.
            workbook.delete_sheet("Extra").unwrap();
            let output = workbook.save_to_buffer().unwrap();
            assert_special_kept(&input, &output, &format!("{context} after a deletion"));
            assert_eq!(
                open(&output, &options).get_comments("Data").unwrap()[0].text,
                "note on Data",
                "{context}"
            );
        }
    }

    fn assert_special_kept(input: &[u8], output: &[u8], context: &str) {
        let special = "xl/worksheets/sheet3.xml";
        let (before, after) = (parts(input), parts(output));
        let kept = relationships(&before, special);
        assert_eq!(kept, relationships(&after, special), "{context}");
        for part in kept.iter().map(|relationship| relationship.target.as_str()) {
            assert!(before[part] == after[part], "{context}: {part} changed");
            assert_eq!(
                content_type(&before, part),
                content_type(&after, part),
                "{context}: {part}"
            );
        }
        assert_same_parts(input, output, &[special], context);
        assert_eq!(
            content_type(&before, special),
            content_type(&after, special)
        );
    }
}

#[test]
fn a_sheet_part_of_another_content_type_is_rejected() {
    let mut parts = parts(&chart_sheet_workbook());
    replace(
        &mut parts,
        WORKBOOK_RELS,
        "chartsheets/sheet1.xml",
        "charts/chart1.xml",
    );
    let error = open_error(&rezip(&parts));
    assert!(
        matches!(&error, Error::InvalidArgument(message)
            if message.ends_with("is not a chart sheet part: xl/charts/chart1.xml")),
        "{error}"
    );
}

#[test]
fn a_package_without_styles_uses_the_default_stylesheet() {
    let mut parts = parts(&chart_sheet_workbook());
    parts.remove("xl/styles.xml");
    let style_entry = |text: &str, name: &str| {
        text.split_inclusive('>')
            .find(|entry| entry.contains(name))
            .unwrap()
            .to_string()
    };
    let types = String::from_utf8(parts[CONTENT_TYPES].clone()).unwrap();
    replace(
        &mut parts,
        CONTENT_TYPES,
        &style_entry(&types, "/xl/styles.xml"),
        "",
    );
    let rels = String::from_utf8(parts[WORKBOOK_RELS].clone()).unwrap();
    replace(
        &mut parts,
        WORKBOOK_RELS,
        &style_entry(&rels, "\"styles.xml\""),
        "",
    );
    let input = rezip(&parts);

    for (mode, options) in modes() {
        let mut workbook = open(&input, &options);
        assert_eq!(
            workbook.get_cell_value("Data", "B2").unwrap(),
            CellValue::Number(10.0),
            "{mode}"
        );
        let date = CellValue::Date(45000.0);
        workbook.set_cell_value("Data", "C1", date.clone()).unwrap();
        let output = workbook.save_to_buffer().unwrap();
        assert_package_consistent(&output);
        assert_eq!(
            open(&output, &options)
                .get_cell_value("Data", "C1")
                .unwrap(),
            date,
            "{mode}"
        );
    }
}

#[test]
fn an_error_for_a_missing_part_names_the_part_and_its_owner() {
    let without = |path: &str| {
        let mut parts = parts(&chart_sheet_workbook());
        parts.remove(path).unwrap();
        parts
    };
    let message = |parts: &Parts| match open_error(&rezip(parts)) {
        Error::Zip(message) => message,
        error => panic!("{error}"),
    };

    assert_eq!(
        message(&without("xl/styles.xml")),
        "missing part 'xl/styles.xml' referenced by 'xl/workbook.xml'"
    );
    assert_eq!(
        message(&without(WORKBOOK)),
        "missing part 'xl/workbook.xml' referenced by '_rels/.rels'"
    );
    assert_eq!(
        message(&without(WORKBOOK_RELS)),
        "missing part 'xl/_rels/workbook.xml.rels' referenced by 'xl/workbook.xml'"
    );
    assert_eq!(
        message(&without(CONTENT_TYPES)),
        "missing part '[Content_Types].xml'"
    );

    let mut elsewhere = without(WORKBOOK);
    replace(
        &mut elsewhere,
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/workbook22.xml",
    );
    assert_eq!(
        message(&elsewhere),
        "missing part 'xl/workbook22.xml' referenced by '_rels/.rels'"
    );
    // The part exists under another name: the reason is the name.
    elsewhere.insert("xl/workbook22.xml".to_string(), b"<workbook/>".to_vec());
    let error = open_error(&rezip(&elsewhere));
    assert!(
        matches!(&error, Error::InvalidArgument(message)
            if message.contains("xl/workbook22.xml") && message.contains("must be xl/workbook.xml")),
        "{error}"
    );
}

/// A package with `sheets` empty worksheets whose workbook also has `extra`
/// relationships that no sheet uses, listed first.
fn package_with_relationships(sheets: usize, extra: usize) -> Vec<u8> {
    let mut parts = parts(&chart_sheet_workbook());
    parts.retain(|path, _| {
        !["chart", "draw", "worksheets"]
            .iter()
            .any(|s| path.contains(s))
    });
    let mut types = String::new();
    let mut entries = String::new();
    let mut rels: String = (0..extra)
        .map(|index| format!("<Relationship Id=\"x{index}\" Type=\"urn:x\" Target=\"x\"/>"))
        .collect();
    for sheet in 1..=sheets {
        let path = format!("worksheets/s{sheet}.xml");
        parts.insert(
            format!("xl/{path}"),
            format!("<worksheet xmlns=\"{MAIN_NS}\"><sheetData/></worksheet>").into_bytes(),
        );
        types += &format!("<Override PartName=\"/xl/{path}\" ContentType=\"{WORKSHEET_TYPE}\"/>");
        entries += &format!("<sheet name=\"S{sheet}\" sheetId=\"{sheet}\" r:id=\"s{sheet}\"/>");
        rels += &format!(
            "<Relationship Id=\"s{sheet}\" Type=\"{RELATIONSHIP_NS}/worksheet\" Target=\"{path}\"/>"
        );
    }
    parts.insert(
        WORKBOOK.to_string(),
        format!(
            "<workbook xmlns=\"{MAIN_NS}\" xmlns:r=\"{RELATIONSHIP_NS}\">\
             <sheets>{entries}</sheets></workbook>"
        )
        .into_bytes(),
    );
    parts.insert(
        WORKBOOK_RELS.to_string(),
        format!(
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\
             <Relationship Id=\"st\" Type=\"{RELATIONSHIP_NS}/styles\" Target=\"styles.xml\"/>\
             {rels}</Relationships>"
        )
        .into_bytes(),
    );
    parts.insert(
        CONTENT_TYPES.to_string(),
        format!(
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
             <Default Extension=\"rels\" \
             ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
             <Default Extension=\"xml\" ContentType=\"application/xml\"/>{types}</Types>"
        )
        .into_bytes(),
    );
    rezip(&parts)
}

#[test]
fn open_and_save_do_not_scan_all_relationships_for_every_sheet() {
    fn cost(package: &[u8]) -> Duration {
        let started = Instant::now();
        let workbook = Workbook::open_from_buffer(package).unwrap();
        workbook.save_to_buffer().unwrap();
        started.elapsed()
    }
    const SHEETS: usize = 1_500;
    const RELATIONSHIPS: usize = 60_000;
    let packages = [
        package_with_relationships(SHEETS, 0),
        package_with_relationships(1, RELATIONSHIPS),
        package_with_relationships(SHEETS, RELATIONSHIPS),
    ];
    // Linear work costs about as much together as apart. A scan per sheet
    // adds sheets times relationships, 90 million steps for each pass, and
    // makes the last package three times as expensive as the others together.
    // Only the fastest of up to three rounds counts, as other load only adds
    // time.
    let mut fastest = [Duration::MAX; 3];
    for _ in 0..3 {
        for (fastest, package) in fastest.iter_mut().zip(&packages) {
            *fastest = (*fastest).min(cost(package));
        }
        let [sheets, relationships, both] = fastest;
        if both < (sheets + relationships) * 2 {
            return;
        }
    }
    panic!("sheets, relationships, both: {fastest:?}");
}

/// A compound file with one stream of 5,000 bytes.
fn compound_file(stream: &str) -> Vec<u8> {
    let mut compound = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
    let mut content = compound.create_stream(stream).unwrap();
    content.write_all(&[7; 5_000]).unwrap();
    drop(content);
    compound.flush().unwrap();
    compound.into_inner().into_inner()
}

/// The errors of opening `bytes` from memory and from a file.
fn both_open_errors(bytes: &[u8]) -> [Error; 2] {
    let mut file = tempfile::NamedTempFile::new().unwrap();
    file.write_all(bytes).unwrap();
    let from_file = match Workbook::open(file.path()) {
        Ok(_) => panic!("the file must not open"),
        Err(error) => error,
    };
    [open_error(bytes), from_file]
}

#[test]
fn a_legacy_compound_file_is_not_reported_as_encrypted() {
    for error in both_open_errors(&compound_file("/Workbook")) {
        assert!(
            matches!(&error, Error::Zip(message) if message
                == "not an OOXML package: legacy compound file without EncryptionInfo \
                    (for example .xls)"),
            "{error}"
        );
    }

    let mut damaged = compound_file("/Workbook");
    damaged.truncate(600);
    for error in both_open_errors(&damaged) {
        assert!(
            matches!(&error, Error::Zip(message)
                if message == "not an OOXML package: damaged compound file container"),
            "{error}"
        );
    }
}

#[test]
fn an_encrypted_compound_file_is_recognized_in_every_build() {
    for error in both_open_errors(&compound_file("/EncryptionInfo")) {
        #[cfg(feature = "encryption")]
        assert!(matches!(error, Error::FileEncrypted), "{error}");
        #[cfg(not(feature = "encryption"))]
        assert!(
            matches!(&error, Error::UnsupportedEncryption(message)
                if message == "this build has no encryption support"),
            "{error}"
        );
    }
}

/// Makes the XML of a part malformed right before its last tag.
fn break_part(parts: &mut Parts, path: &str) {
    let content = parts.get_mut(path).unwrap();
    let end = content.iter().rposition(|byte| *byte == b'<').unwrap();
    content.splice(end..end, b"<broken <".iter().copied());
}

/// Breaks every auxiliary part of `healthy`, one at a time, and asserts that a
/// complete open and a save, untouched or with an edited cell on each sheet,
/// keep all parts, their links and their content types.
fn assert_an_unreadable_part_costs_nothing(healthy: &Parts) {
    // An edit drops the calculation chain, and a loaded person list gets the
    // relationship that it lacks.
    const CALC_CHAIN: &str = "xl/calcChain.xml";
    let core = [
        CONTENT_TYPES,
        WORKBOOK,
        "xl/styles.xml",
        "xl/sharedStrings.xml",
        CALC_CHAIN,
    ];
    let breakable = healthy.keys().filter(|path| {
        (path.ends_with(".xml") || path.ends_with(".vml"))
            && !path.starts_with("xl/worksheets/")
            && !core.contains(&path.as_str())
    });
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    for broken in breakable {
        let mut input = healthy.clone();
        break_part(&mut input, broken);
        let problems = package_problems(&input);
        for is_edited in [false, true] {
            let context = format!("{broken}, edited: {is_edited}");
            let mut workbook = open(&rezip(&input), &options);
            if is_edited {
                for sheet in ["Data", "Notes", "Drawing", "Pivot"] {
                    workbook.set_cell_value(sheet, "Z99", 1.0).unwrap();
                }
            }
            let output = parts(&workbook.save_to_buffer().unwrap());
            assert!(input[broken] == output[broken], "{context}: it changed");
            for path in input.keys().filter(|path| *path != CALC_CHAIN) {
                assert!(output.contains_key(path), "{context}: lost {path}");
                let types = [&input, &output].map(|parts| content_type(parts, path));
                assert_eq!(types[0], types[1], "{context}: {path}");
                if path.ends_with(".rels") {
                    continue;
                }
                let kept = relationships(&output, path);
                for link in relationships(&input, path) {
                    let is_kept = kept.iter().any(|kept| {
                        (&kept.rel_type, &kept.target) == (&link.rel_type, &link.target)
                    });
                    assert!(
                        is_kept || link.target == CALC_CHAIN,
                        "{context}: {path} lost {link:?}"
                    );
                }
            }
            for problem in package_problems(&output) {
                assert!(problems.contains(&problem), "{context}: {problem:?}");
            }
        }
    }
}

#[test]
fn an_unreadable_part_does_not_cost_a_complete_open_other_parts() {
    let mut healthy = parts(&rich_workbook());
    assert_an_unreadable_part_costs_nothing(&healthy);

    // Without its relationship the person list is found by its usual name.
    let rels = String::from_utf8(healthy[WORKBOOK_RELS].clone()).unwrap();
    let start = rels.find("<Relationship Id=\"rId12\"").unwrap();
    let end = start + rels[start..].find("/>").unwrap() + 2;
    assert!(rels[start..end].contains("persons/person.xml"));
    let rels = format!("{}{}", &rels[..start], &rels[end..]);
    healthy.insert(WORKBOOK_RELS.to_string(), rels.into_bytes());
    assert_an_unreadable_part_costs_nothing(&healthy);
}

#[test]
fn a_pivot_table_is_deleted_with_the_cache_parts_that_cannot_be_read() {
    let healthy = parts(&rich_workbook());
    for broken in [
        "xl/pivotCache/pivotCacheDefinition1.xml",
        "xl/pivotCache/pivotCacheRecords1.xml",
    ] {
        let mut input = healthy.clone();
        break_part(&mut input, broken);
        for (mode, options) in modes() {
            let mut workbook = open(&rezip(&input), &options);
            workbook.delete_pivot_table("PivotTable1").unwrap();
            let output = workbook.save_to_buffer().unwrap();
            assert!(!parts(&output).contains_key(broken), "{mode}: {broken}");
            assert_package_consistent(&output);
        }
    }
}
