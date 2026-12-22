//! What renaming, deleting, copying and activating a sheet does to everything
//! that names the sheet, and which operations are refused without a change.

mod support;

use std::collections::BTreeMap;
use std::io::Write as _;

use sheetkit_core::cell::CellValue;
use sheetkit_core::chart::{ChartConfig, ChartSeries, ChartType};
use sheetkit_core::control::FormControlConfig;
use sheetkit_core::error::Error;
use sheetkit_core::hyperlink::HyperlinkType;
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::sheet::SheetVisibility;
use sheetkit_core::sparkline::SparklineConfig;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::threaded_comment::ThreadedCommentInput;
use sheetkit_core::validation::DataValidationConfig;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{
    assert_package_consistent, edit_part, part_text, parts, relationships, replaced, replaced_once,
    with_part, REFERENCE_NS,
};
use support::rich_fixture::{
    chart_sheet_workbook, rich_workbook, DATA_SHEET, DRAWING_SHEET, NOTES_SHEET, PIVOT_SHEET,
};
use support::xml_tree::{parse_xml, Element};

const DATA: &str = "xl/worksheets/sheet1.xml";
const NOTES: &str = "xl/worksheets/sheet2.xml";
const DRAWING: &str = "xl/worksheets/sheet3.xml";
const TABLE: &str = "xl/tables/table1.xml";
const CHART: &str = "xl/charts/chart1.xml";
const WORKBOOK: &str = "xl/workbook.xml";
const CONTROL_VML: &str = "xl/drawings/vmlDrawing1.vml";
const CONTROL_PROPERTIES: &str = "xl/ctrlProps/ctrlProp1.xml";
const PIVOT_CACHE: &str = "xl/pivotCache/pivotCacheDefinition1.xml";

fn modes() -> [(&'static str, OpenOptions); 4] {
    let options = |mode, parts| OpenOptions::new().read_mode(mode).aux_parts(parts);
    [
        ("lazy", options(ReadMode::Lazy, AuxParts::Deferred)),
        ("lazy-aux", options(ReadMode::Lazy, AuxParts::EagerLoad)),
        ("eager", options(ReadMode::Eager, AuxParts::Deferred)),
        ("eager-aux", options(ReadMode::Eager, AuxParts::EagerLoad)),
    ]
}

/// `bytes` opened in every read mode.
fn opened(bytes: &[u8]) -> Vec<(&'static str, Workbook)> {
    modes()
        .into_iter()
        .map(|(mode, options)| {
            let wb = Workbook::open_from_buffer_with_options(bytes, &options).unwrap();
            (mode, wb)
        })
        .collect()
}

/// The package of `wb`, which must be consistent.
fn saved(wb: &Workbook) -> Vec<u8> {
    let bytes = wb.save_to_buffer().unwrap();
    assert_package_consistent(&bytes);
    bytes
}

fn assert_contains(label: &str, text: &str, expected: &[&str]) {
    for expected in expected {
        assert!(text.contains(expected), "{label}: {expected} in {text}");
    }
}

/// Checks that two packages have the same parts with the same bytes, apart from
/// the content types, whose form depends on the parts that were loaded.
fn assert_same_parts(label: &str, left: &[u8], right: &[u8]) {
    let texts = |bytes: &[u8]| -> BTreeMap<String, String> {
        let parts = parts(bytes).into_iter();
        parts
            .filter(|(name, _)| name != "[Content_Types].xml")
            .map(|(name, part)| (name, String::from_utf8_lossy(&part).into_owned()))
            .collect()
    };
    assert_eq!(texts(left), texts(right), "{label}");
}

fn formula(wb: &Workbook, sheet: &str, cell: &str) -> String {
    match wb.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula { expr, .. } => expr,
        other => panic!("{sheet}!{cell}: {other:?}"),
    }
}

fn name_value(wb: &Workbook, name: &str, scope: Option<&str>) -> String {
    let info = wb.get_defined_name(name, scope).unwrap();
    info.unwrap_or_else(|| panic!("no name {name} in {scope:?}"))
        .value
}

/// The sheets whose tab is selected in a saved package, by part path.
fn selected_tabs(bytes: &[u8]) -> Vec<String> {
    let parts = parts(bytes).into_iter();
    parts
        .filter(|(path, _)| path.starts_with("xl/worksheets/s") || path.contains("chartsheets/s"))
        .filter(|(_, part)| {
            let text = String::from_utf8_lossy(part);
            let view = text.split_once("<sheetView ").map_or("", |(_, rest)| rest);
            let view = view.split_once('>').map_or("", |(view, _)| view);
            view.contains("tabSelected=\"1\"") || view.contains("tabSelected=\"true\"")
        })
        .map(|(path, _)| path)
        .collect()
}

fn chart_of(sheet: &str) -> ChartConfig {
    ChartConfig {
        chart_type: ChartType::Col,
        title: None,
        series: vec![ChartSeries {
            name: format!("{sheet}!$B$1"),
            categories: format!("{sheet}!$A$2:$A$4"),
            values: format!("{sheet}!$B$2:$B$4"),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: false,
        view_3d: None,
    }
}

/// The sheets `Report`, `Data` and `Other`. The first one names `Data` in every
/// way that the API offers.
fn workbook_with_references() -> Workbook {
    let mut wb = Workbook::new();
    wb.set_sheet_name("Sheet1", "Report").unwrap();
    wb.new_sheet("Data").unwrap();
    wb.new_sheet("Other").unwrap();
    let rows = [
        ("Region", "Amount"),
        ("North", "7"),
        ("South", "8"),
        ("West", "9"),
    ];
    for (row, (region, amount)) in (1..).zip(rows) {
        wb.set_cell_value("Data", &format!("A{row}"), region)
            .unwrap();
        let amount = amount
            .parse()
            .map_or_else(|_| CellValue::from(amount), CellValue::Number);
        wb.set_cell_value("Data", &format!("B{row}"), amount)
            .unwrap();
    }
    for (cell, formula) in [
        ("A1", "Data!B2*2"),
        ("A2", "SUM('data'!$B$2:$B$4)"),
        ("A3", "SUM(Data:Other!B2)"),
        ("A4", "\"Data!B2\"&[1]Data!A1&Data2!A1"),
        ("A5", "Other!A1"),
    ] {
        wb.set_cell_formula("Report", cell, formula).unwrap();
    }
    wb.set_defined_name("Amounts", "Data!$B$2:$B$4", None, None)
        .unwrap();
    wb.set_defined_name("Mixed", "Data!$B$2+Other!$A$1", None, None)
        .unwrap();
    let mut validation = DataValidationConfig::dropdown("D1", &["x"]);
    validation.formula1 = Some("Data!$A$2:$A$4".to_string());
    wb.add_data_validation("Report", &validation).unwrap();
    let link = HyperlinkType::Internal("Data!A1".to_string());
    wb.set_cell_hyperlink("Report", "D2", link, None, None)
        .unwrap();
    wb.add_sparkline("Report", &SparklineConfig::new("Data!B2:B4", "D3"))
        .unwrap();

    wb.add_chart("Report", "F1", "L10", &chart_of("Data"))
        .unwrap();
    wb
}

fn add_pivot(wb: &mut Workbook) {
    wb.add_pivot_table(&PivotTableConfig {
        name: "Totals".to_string(),
        source_sheet: "Data".to_string(),
        source_range: "A1:B4".to_string(),
        target_sheet: "Other".to_string(),
        target_cell: "D1".to_string(),
        rows: vec![PivotField {
            name: "Region".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Amount".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    })
    .unwrap();
}

/// What `Report` says about the sheet that was called `Data`.
fn assert_report(label: &str, wb: &Workbook, name: &str) {
    let whole = |range: &str| format!("{name}!{range}");
    let cells = [
        ("A1", format!("{}*2", whole("B2"))),
        ("A2", format!("SUM({})", whole("$B$2:$B$4"))),
        ("A4", "\"Data!B2\"&[1]Data!A1&Data2!A1".to_string()),
        ("A5", "Other!A1".to_string()),
    ];
    for (cell, expected) in cells {
        assert_eq!(formula(wb, "Report", cell), expected, "{label}: {cell}");
    }
    assert_eq!(name_value(wb, "Amounts", None), whole("$B$2:$B$4"));
    assert_eq!(
        name_value(wb, "Mixed", None),
        format!("{}+Other!$A$1", whole("$B$2"))
    );
    let validations = wb.get_data_validations("Report").unwrap();
    let expected = whole("$A$2:$A$4");
    assert_eq!(validations[0].formula1.as_deref(), Some(&*expected));
    let link = wb.get_cell_hyperlink("Report", "D2").unwrap().unwrap();
    assert_eq!(link.link_type, HyperlinkType::Internal(whole("A1")));
    let sparklines = wb.get_sparklines("Report").unwrap();
    assert_eq!(sparklines[0].data_range, whole("B2:B4"));
}

/// The finding: the renamed sheet read as empty, and the next calculation stored
/// zeros.
#[test]
fn references_follow_a_renamed_sheet() {
    let mut created = workbook_with_references();
    add_pivot(&mut created);
    let bytes = saved(&created);
    let mut workbooks = opened(&bytes);
    workbooks.push(("created", created));
    for (mode, mut wb) in workbooks {
        wb.set_sheet_name("Data", "Q1 'Sales'x").unwrap();
        let name = "'Q1 ''Sales''x'";
        assert_report(mode, &wb, name);
        assert_eq!(
            formula(&wb, "Report", "A3"),
            "SUM('Q1 ''Sales''x:Other'!B2)"
        );
        let value = wb.evaluate_formula("Report", &format!("{name}!B2*2"));
        assert_eq!(value.unwrap(), CellValue::Number(14.0));
        wb.set_cell_formula("Report", "A3", "1").unwrap();
        wb.set_cell_formula("Report", "A4", "1").unwrap();
        wb.calculate_all().unwrap();
        let CellValue::Formula { result, .. } = wb.get_cell_value("Report", "A1").unwrap() else {
            panic!("{mode}: no formula");
        };
        assert_eq!(result.as_deref(), Some(&CellValue::Number(14.0)), "{mode}");
        assert_eq!(wb.get_pivot_tables()[0].source_sheet, "Q1 'Sales'x");

        let bytes = saved(&wb);
        let chart = part_text(&bytes, CHART).replace("&apos;", "'");
        assert_contains(
            mode,
            &chart,
            &[&format!("{name}!$B$1<"), &format!("{name}!$B$2:$B$4<")],
        );
        assert!(!chart.contains("Data!"), "{mode}: {chart}");
        let reopened = Workbook::open_from_buffer(&bytes).unwrap();
        assert_eq!(formula(&reopened, "Report", "A1"), format!("{name}!B2*2"));
        assert_eq!(reopened.get_pivot_tables()[0].source_sheet, "Q1 'Sales'x");
    }
}

/// Parts from Excel that the model covers only in part. Every other byte of the
/// pivot cache, the chart, the control and the unrelated sheets stays.
#[test]
fn a_rename_of_an_opened_workbook_changes_only_the_names() {
    let input = replaced(&rich_workbook(), CONTROL_PROPERTIES, "$F$5", "Notes!$A$3");
    let input = replaced(&input, TABLE, "ROW()*10", "Notes!$A$3*10");
    let input = replaced(&input, DATA, "TODAY()-A1&lt;7", "Notes!$A$3&lt;7");
    let input = replaced(
        &input,
        CONTROL_VML,
        "<x:Checked>1</x:Checked>",
        "<x:FmlaLink>Notes!$A$3</x:FmlaLink><x:Checked>1</x:Checked>",
    );
    let consolidate = concat!(
        "</customSheetViews><dataConsolidate><dataRefs count=\"2\"><dataRef ref=\"A1\" sheet=\"notes\"/>",
        "<dataRef ref=\"A1\" sheet=\"Pivot\"/></dataRefs></dataConsolidate>"
    );
    // The schema puts it before the views.
    let input = replaced(
        &input,
        DATA,
        "<customSheetViews>",
        &format!(
            "{}<customSheetViews>",
            &consolidate["</customSheetViews>".len()..]
        ),
    );
    for (mode, mut wb) in opened(&input) {
        wb.set_sheet_name(NOTES_SHEET, "Memo").unwrap();
        wb.set_sheet_name(DATA_SHEET, "A&B").unwrap();
        let output = saved(&wb);
        assert_contains(
            mode,
            &part_text(&output, DATA),
            &[
                "<xm:f>Memo!$A$1:$A$3</xm:f>",
                "<xm:f>'A&amp;B'!B2:B4</xm:f>",
                "location=\"Memo!A1\"",
                "<formula>Memo!$A$3&lt;7</formula>",
                "<dataRef ref=\"A1\" sheet=\"Memo\"/><dataRef ref=\"A1\" sheet=\"Pivot\"/>",
            ],
        );
        assert_contains(mode, &part_text(&output, TABLE), &["Memo!$A$3*10"]);
        assert_contains(
            mode,
            &part_text(&output, WORKBOOK),
            &["'A&amp;B'!$A$1:$B$4<", "'A&amp;B'!$A$1<"],
        );
        for (path, from, to) in [
            (PIVOT_CACHE, "sheet=\"Data\"", "sheet=\"A&amp;B\""),
            (CONTROL_PROPERTIES, "Notes!", "Memo!"),
            (CONTROL_VML, "Notes!", "Memo!"),
            (NOTES, "", ""),
            (DRAWING, "", ""),
            ("xl/pivotTables/pivotTable1.xml", "", ""),
            ("xl/pivotCache/pivotCacheRecords1.xml", "", ""),
            ("xl/drawings/drawing1.xml", "", ""),
            ("xl/comments1.xml", "", ""),
        ] {
            let expected = part_text(&input, path).replace(from, to);
            assert_eq!(part_text(&output, path), expected, "{mode}: {path}");
        }
        // The sheet of the pivot table. Rewriting it can move the namespaces of its
        // sparklines from the root to the extension.
        let pivot_sheet = |package: &[u8]| {
            let text = part_text(package, "xl/worksheets/sheet4.xml");
            let (_, cells) = text.split_once("<dimension").unwrap();
            let (cells, extension) = cells.split_once("<ext ").unwrap();
            let (_, sparklines) = extension.split_once("<x14:sparklineGroups>").unwrap();
            [cells.to_string(), sparklines.replace("&apos;", "'")]
        };
        let expected = pivot_sheet(&input).map(|text| text.replace("Data!", "'A&amp;B'!"));
        assert_eq!(pivot_sheet(&output), expected, "{mode}");
        let chart = part_text(&output, CHART).replace("&apos;", "'");
        let expected = part_text(&input, CHART).replace("Data!", "'A&amp;B'!");
        assert_eq!(chart, expected, "{mode}");
    }
}

/// The name in a pivot cache that was read before the rename, and one of another
/// workbook.
#[test]
fn a_loaded_pivot_cache_is_renamed_in_its_text_and_model() {
    let input = replaced(
        &rich_workbook(),
        PIVOT_CACHE,
        "sheet=\"Data\"",
        "sheet='DATA'",
    );
    for (mode, mut wb) in opened(&input) {
        wb.delete_pivot_table("Missing").unwrap_err();
        wb.set_sheet_name(DATA_SHEET, "Sales").unwrap();
        assert_eq!(wb.get_pivot_tables()[0].source_sheet, "Sales", "{mode}");
        let expected = part_text(&input, PIVOT_CACHE).replace("'DATA'", "'Sales'");
        assert_eq!(part_text(&saved(&wb), PIVOT_CACHE), expected, "{mode}");
    }

    let external = replaced(
        &rich_workbook(),
        PIVOT_CACHE,
        "sheet=\"Data\"",
        "sheet=\"Data\" r:id=\"rId1\"",
    );
    for (mode, mut wb) in opened(&external) {
        wb.delete_pivot_table("Missing").unwrap_err();
        wb.set_sheet_name(DATA_SHEET, "Sales").unwrap();
        let output = wb.save_to_buffer().unwrap();
        let expected = part_text(&external, PIVOT_CACHE);
        assert_eq!(part_text(&output, PIVOT_CACHE), expected, "{mode}");
    }
}

#[test]
fn shared_formulas_follow_a_rename_and_stay_shared() {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    let rows = concat!(
        "<sheetData><row r=\"1\"><c r=\"A1\"><f t=\"shared\" ref=\"A1:A2\" si=\"0\">Data!B1*2</f><v>0</v></c></row>",
        "<row r=\"2\"><c r=\"A2\"><f t=\"shared\" si=\"0\"/><v>0</v></c></row></sheetData>",
    );
    let input = replaced(&saved(&wb), DATA, "<sheetData/>", rows);
    for (mode, mut wb) in opened(&input) {
        assert_eq!(formula(&wb, "Sheet1", "A2"), "Data!B2*2");
        wb.set_sheet_name("Data", "Sales").unwrap();
        assert_eq!(formula(&wb, "Sheet1", "A2"), "Sales!B2*2", "{mode}");
        let output = saved(&wb);
        assert_contains(
            mode,
            &part_text(&output, DATA),
            &[">Sales!B1*2</f>", "<f t=\"shared\" si=\"0\"/>"],
        );
        wb.delete_sheet("Sales").unwrap();
        assert_eq!(formula(&wb, "Sheet1", "A2"), "#REF!*2", "{mode}");
    }
}

#[test]
fn references_to_a_deleted_sheet_become_errors() {
    let bytes = saved(&workbook_with_references());
    let mut workbooks = opened(&bytes);
    workbooks.push(("created", workbook_with_references()));
    for (mode, mut wb) in workbooks {
        wb.set_defined_name("Local", "Data!$A$1", Some("Data"), None)
            .unwrap();
        wb.delete_sheet("Data").unwrap();
        for wb in [&wb.save_to_buffer().map(reopen).unwrap(), &wb] {
            for (cell, expected) in [
                ("A1", "#REF!*2"),
                ("A2", "SUM(#REF!)"),
                ("A3", "SUM(Other!B2)"),
                ("A4", "\"Data!B2\"&[1]Data!A1&Data2!A1"),
                ("A5", "Other!A1"),
            ] {
                assert_eq!(formula(wb, "Report", cell), expected, "{mode}: {cell}");
            }
            assert_eq!(name_value(wb, "Amounts", None), "#REF!");
            assert_eq!(name_value(wb, "Mixed", None), "#REF!+Other!$A$1");
            let names = wb.get_all_defined_names();
            assert!(names.iter().all(|info| info.name != "Local"), "{mode}");
            let validations = wb.get_data_validations("Report").unwrap();
            assert_eq!(validations[0].formula1.as_deref(), Some("#REF!"));
            let sparklines = wb.get_sparklines("Report").unwrap();
            assert_eq!(sparklines[0].data_range, "#REF!");
        }
        let output = saved(&wb);
        assert_contains(mode, &part_text(&output, CHART), &["<c:f>#REF!</c:f>"]);
        assert!(!part_text(&output, CHART).contains("Data!"), "{mode}");
        let value = wb.evaluate_formula("Report", "A1").unwrap();
        assert_eq!(value, CellValue::Error("#REF!".to_string()), "{mode}");
    }
}

fn reopen(bytes: Vec<u8>) -> Workbook {
    Workbook::open_from_buffer(&bytes).unwrap()
}

/// The names of a workbook go with its only sheet that has some.
#[test]
fn a_deleted_sheet_takes_an_empty_name_list_along() {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    wb.set_defined_name("Local", "Data!$A$1", Some("Data"), None)
        .unwrap();
    wb.delete_sheet("Data").unwrap();
    assert!(!part_text(&saved(&wb), WORKBOOK).contains("definedNames"));
}

#[test]
fn the_last_visible_sheet_stays() {
    let mut wb = Workbook::new();
    wb.new_sheet("Hidden").unwrap();
    wb.new_sheet("Extra").unwrap();
    for (sheet, state) in [
        ("Hidden", SheetVisibility::Hidden),
        ("Extra", SheetVisibility::VeryHidden),
    ] {
        wb.set_sheet_visibility(sheet, state).unwrap();
    }
    let error = wb.delete_sheet("Sheet1").unwrap_err();
    assert!(matches!(error, Error::InvalidArgument(_)), "{error}");
    assert_eq!(wb.sheet_names(), ["Sheet1", "Hidden", "Extra"]);
    wb.delete_sheet("Hidden").unwrap();
    wb.set_sheet_visibility("Extra", SheetVisibility::Visible)
        .unwrap();
    wb.delete_sheet("Sheet1").unwrap();
    assert_eq!(wb.sheet_names(), ["Extra"]);
}

/// Excel edits all sheets with a selected tab together.
#[test]
fn only_the_active_sheet_is_selected() {
    let input = rich_workbook();
    assert_eq!(selected_tabs(&input), [NOTES]);
    for (mode, mut wb) in opened(&input) {
        wb.set_active_sheet(DATA_SHEET).unwrap();
        let output = saved(&wb);
        assert_eq!(selected_tabs(&output), [DATA], "{mode}");
        // The sheets are otherwise the same, byte for byte.
        let view = "<sheetView tabSelected=\"1\" showFormulas";
        let expected = part_text(&input, DATA).replace("<sheetView showFormulas", view);
        assert_eq!(part_text(&output, DATA), expected, "{mode}");
        let expected = part_text(&input, NOTES).replace(" tabSelected=\"1\"", "");
        assert_eq!(part_text(&output, NOTES), expected, "{mode}");
        for path in [DRAWING, "xl/worksheets/sheet4.xml", "xl/calcChain.xml"] {
            assert_eq!(part_text(&output, path), part_text(&input, path), "{mode}");
        }

        // A later edit reads the changed sheets, and a second call finds them.
        wb.insert_rows(DATA_SHEET, 1, 1).unwrap();
        wb.set_cell_value(NOTES_SHEET, "B1", 1.0).unwrap();
        assert_eq!(selected_tabs(&saved(&wb)), [DATA], "{mode}");
        wb.set_active_sheet(DRAWING_SHEET).unwrap();
        wb.set_active_sheet(PIVOT_SHEET).unwrap();
        wb.set_active_sheet(DRAWING_SHEET).unwrap();
        assert_eq!(selected_tabs(&saved(&wb)), [DRAWING], "{mode}");
    }
}

#[test]
fn a_visible_sheet_replaces_a_deleted_active_one() {
    use SheetVisibility::{Hidden, VeryHidden, Visible};
    let shown = [Visible; 5];
    let after = [Visible, Visible, Hidden, VeryHidden, Visible];
    let before = [Visible, Hidden, VeryHidden, Visible, Hidden];
    // The states of S0 to S4, the active and the deleted sheet, the new active one.
    for (states, active, deleted, expected) in [
        (shown, "S1", "S1", "S2"),
        (shown, "S4", "S4", "S3"),
        (after, "S1", "S1", "S4"),
        (before, "S3", "S3", "S0"),
        (
            [Visible, Hidden, Visible, Visible, Visible],
            "S0",
            "S0",
            "S2",
        ),
        (after, "S4", "S2", "S4"),
        (after, "S0", "S1", "S0"),
    ] {
        let label = format!("{states:?} {deleted}");
        let mut wb = Workbook::new();
        wb.set_sheet_name("Sheet1", "S0").unwrap();
        for (index, state) in states.into_iter().enumerate() {
            let name = format!("S{index}");
            if index > 0 {
                wb.new_sheet(&name).unwrap();
            }
            wb.set_cell_value(&name, "A1", name.as_str()).unwrap();
            wb.set_sheet_visibility(&name, state).unwrap();
        }
        wb.set_active_sheet(active).unwrap();
        let view = format!("activeTab=\"{}\"", &active[1..]);
        // The second window shows S4.
        let text = part_text(&saved(&wb), WORKBOOK);
        let start = text.find("<workbookView ").unwrap();
        let end = start + text[start..].find("/>").unwrap() + 2;
        assert!(text[start..end].contains(&view), "{text}");
        let second = r#"<workbookView activeTab="4"/>"#;
        let text = format!("{}{second}{}", &text[..end], &text[end..]);
        let input = with_part(&saved(&wb), WORKBOOK, text);

        for (mode, mut opened) in opened(&input) {
            opened.delete_sheet(deleted).unwrap();
            assert_eq!(opened.get_active_sheet(), expected, "{label} {mode}");
            let output = saved(&opened);
            let wb = reopen(output.clone());
            assert_eq!(wb.get_active_sheet(), expected, "{label} {mode}");
            let number: usize = expected[1..].parse().unwrap();
            let selected = format!("xl/worksheets/sheet{}.xml", number + 1);
            assert_eq!(selected_tabs(&output), [selected], "{label} {mode}");

            let text = part_text(&output, WORKBOOK);
            let window = text.rsplit_once("activeTab=\"").unwrap().1;
            let tab: usize = window.split_once('"').unwrap().0.parse().unwrap();
            let shown = if deleted == "S4" { expected } else { "S4" };
            assert_eq!(wb.sheet_names()[tab], shown, "{label} {mode}");
        }
    }
}

/// The active sheet of every workbook window. Checks that the windows agree with
/// the sheets: the active one and a stated first one are visible, and the active
/// one is the only sheet that the window selects.
fn active_sheets(label: &str, bytes: &[u8]) -> Vec<String> {
    let parts = parts(bytes);
    let root = |path: &str| parse_xml(&parts[path]).unwrap();
    let workbook = root(WORKBOOK);
    let list = |name: &str| {
        let list = workbook.children.iter().find(|child| child.local == name);
        list.map_or(&[][..], |list| &list.children[..])
    };
    let number = |element: &Element, name: &str| -> Option<usize> {
        element
            .attribute("", name)
            .map(|text| text.parse().unwrap())
    };
    let sheets = list("sheets");
    let is_visible = |index: usize| {
        let state = sheets[index].attribute("", "state");
        state.unwrap_or("visible") == "visible"
    };
    let targets = relationships(&parts, WORKBOOK);
    let part_of = |sheet: &Element| {
        let id = sheet.attribute(REFERENCE_NS, "id").unwrap();
        let target = targets.iter().find(|target| target.id == id).unwrap();
        root(&target.target)
    };
    let mut active = Vec::new();
    for (window, view) in list("bookViews").iter().enumerate() {
        let tab = number(view, "activeTab").unwrap_or(0);
        assert!(is_visible(tab), "{label}: window {window} shows {tab}");
        if let Some(first) = number(view, "firstSheet") {
            assert!(is_visible(first), "{label}: window {window} from {first}");
        }
        let mut selected = Vec::new();
        for (index, sheet) in sheets.iter().enumerate() {
            part_of(sheet).walk(&mut |element| {
                let is_view = element.local == "sheetView"
                    && number(element, "workbookViewId") == Some(window)
                    && matches!(element.attribute("", "tabSelected"), Some("1" | "true"));
                if is_view {
                    selected.push(index);
                }
            });
        }
        assert_eq!(selected, [tab], "{label}: window {window}");
        active.push(sheets[tab].attribute("", "name").unwrap().to_string());
    }
    active
}

/// The sheets S0 to S4 in three windows: the first two show S2 and begin with it,
/// the third shows S0. S3 is hidden, and S4 has no views yet.
fn three_windows() -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.set_sheet_name("Sheet1", "S0").unwrap();
    for name in ["S1", "S2", "S3", "S4"] {
        wb.new_sheet(name).unwrap();
    }
    wb.set_sheet_visibility("S3", SheetVisibility::Hidden)
        .unwrap();
    let mut bytes = saved(&wb);
    for (number, selected) in [(1, "2"), (2, ""), (3, "01"), (4, "")] {
        let views: String = ["0", "1", "2"]
            .iter()
            .map(|window| match selected.contains(window) {
                true => format!("<sheetView tabSelected=\"1\" workbookViewId=\"{window}\"/>"),
                false => format!("<sheetView workbookViewId=\"{window}\"><selection/></sheetView>"),
            })
            .collect();
        let path = format!("xl/worksheets/sheet{number}.xml");
        let views = format!("<sheetViews>{views}</sheetViews><sheetData");
        bytes = replaced(&bytes, &path, "<sheetData", &views);
    }
    let text = part_text(&bytes, WORKBOOK);
    let start = text.find("<bookViews>").unwrap();
    let end = text.find("</bookViews>").unwrap();
    let views = r#"<bookViews><workbookView firstSheet="2" activeTab="2"/><workbookView firstSheet="2" activeTab="2"/><workbookView/>"#;
    let text = format!("{}{views}{}", &text[..start], &text[end..]);
    with_part(&bytes, WORKBOOK, text)
}

#[test]
fn a_visible_sheet_replaces_a_hidden_active_one_in_every_window() {
    type Edit = fn(&mut Workbook) -> sheetkit_core::error::Result<()>;
    let cases: [(&str, Edit, [&str; 3]); 6] = [
        (
            "hide",
            |wb| wb.set_sheet_visibility("S2", SheetVisibility::Hidden),
            ["S4", "S4", "S0"],
        ),
        (
            "hide deeply",
            |wb| wb.set_sheet_visibility("S2", SheetVisibility::VeryHidden),
            ["S4", "S4", "S0"],
        ),
        (
            "hide the last ones",
            |wb| {
                wb.set_sheet_visibility("S4", SheetVisibility::Hidden)?;
                wb.set_sheet_visibility("S2", SheetVisibility::Hidden)
            },
            ["S1", "S1", "S0"],
        ),
        (
            "hide the first one",
            |wb| wb.set_sheet_visibility("S0", SheetVisibility::Hidden),
            ["S2", "S2", "S1"],
        ),
        (
            "hide and show",
            |wb| {
                wb.set_sheet_visibility("S2", SheetVisibility::Hidden)?;
                wb.set_sheet_visibility("S2", SheetVisibility::Visible)
            },
            ["S4", "S4", "S0"],
        ),
        ("delete", |wb| wb.delete_sheet("S2"), ["S4", "S4", "S0"]),
    ];
    let input = three_windows();
    assert_eq!(active_sheets("input", &input), ["S2", "S2", "S0"]);
    for (label, edit, expected) in cases {
        for (mode, mut wb) in opened(&input) {
            let label = format!("{label} {mode}");
            edit(&mut wb).unwrap();
            assert_eq!(wb.get_active_sheet(), expected[0], "{label}");
            assert_eq!(active_sheets(&label, &saved(&wb)), expected, "{label}");
            // The same after an edit of the cells.
            for sheet in ["S0", "S1", "S4"] {
                wb.set_cell_value(sheet, "C3", 1.0).unwrap();
            }
            assert_eq!(active_sheets(&label, &saved(&wb)), expected, "{label}");
        }
    }
}

/// Excel edits all selected sheets together, so a hidden sheet must not be one of
/// them.
#[test]
fn a_hidden_sheet_is_not_selected() {
    let input = replaced(
        &three_windows(),
        NOTES,
        "<sheetView workbookViewId=\"0\">",
        "<sheetView tabSelected=\"1\" workbookViewId=\"0\">",
    );
    for (mode, mut wb) in opened(&input) {
        wb.set_sheet_visibility("S1", SheetVisibility::Hidden)
            .unwrap();
        assert_eq!(active_sheets(mode, &saved(&wb)), ["S2", "S2", "S0"]);
        // The last visible sheet cannot be hidden, and nothing changes then.
        for sheet in ["S2", "S4"] {
            wb.set_sheet_visibility(sheet, SheetVisibility::Hidden)
                .unwrap();
        }
        let before = saved(&wb);
        let error = wb.set_sheet_visibility("S0", SheetVisibility::VeryHidden);
        assert!(matches!(error, Err(Error::InvalidArgument(_))), "{mode}");
        assert_eq!(saved(&wb), before, "{mode}");
    }
}

#[test]
fn a_streamed_sheet_replaces_a_hidden_active_one() {
    let mut wb = Workbook::new();
    let mut writer = wb.new_stream_writer("Streamed").unwrap();
    writer.write_row(1, &[CellValue::Number(1.0)]).unwrap();
    wb.apply_stream_writer(writer).unwrap();
    wb.set_sheet_visibility("Sheet1", SheetVisibility::Hidden)
        .unwrap();
    assert_eq!(active_sheets("streamed", &saved(&wb)), ["Streamed"]);
}

#[test]
fn a_chart_sheet_replaces_a_deleted_active_sheet() {
    let input = chart_sheet_workbook();
    for (mode, mut wb) in opened(&input) {
        let sheets: Vec<String> = wb.sheet_names().into_iter().map(String::from).collect();
        for sheet in sheets.iter().filter(|sheet| *sheet != "Chart1") {
            wb.set_active_sheet(sheet).unwrap();
            wb.delete_sheet(sheet).unwrap();
        }
        assert_eq!(wb.get_active_sheet(), "Chart1", "{mode}");
        let output = saved(&wb);
        assert_eq!(
            selected_tabs(&output),
            ["xl/chartsheets/sheet1.xml"],
            "{mode}"
        );
    }
}

#[test]
fn created_copied_and_streamed_sheets_are_selected_one_at_a_time() {
    let mut wb = Workbook::new();
    wb.new_sheet("S2").unwrap();
    wb.set_active_sheet("S2").unwrap();
    wb.copy_sheet("S2", "Copy").unwrap();
    let mut writer = wb.new_stream_writer("Streamed").unwrap();
    writer.set_freeze_panes("A2").unwrap();
    writer.write_row(1, &[CellValue::Number(1.0)]).unwrap();
    wb.apply_stream_writer(writer).unwrap();
    assert_eq!(selected_tabs(&saved(&wb)), [NOTES]);
    wb.set_active_sheet("Streamed").unwrap();
    wb.copy_sheet("Streamed", "Streamed 2").unwrap();
    let output = saved(&wb);
    assert_eq!(selected_tabs(&output), ["xl/worksheets/sheet4.xml"]);
    assert_contains(
        "streamed",
        &part_text(&output, "xl/worksheets/sheet4.xml"),
        &["ySplit=\"1\"", "state=\"frozen\""],
    );
    wb.set_active_sheet("Copy").unwrap();
    assert_eq!(selected_tabs(&saved(&wb)), [DRAWING]);
}

#[test]
fn a_chart_sheet_is_selected_and_cleared() {
    const CHART_SHEET: &str = "xl/chartsheets/sheet1.xml";
    let input = chart_sheet_workbook();
    for (mode, mut wb) in opened(&input) {
        wb.set_active_sheet("Chart1").unwrap();
        let output = saved(&wb);
        assert_eq!(selected_tabs(&output), [CHART_SHEET], "{mode}");
        let mut wb = reopen(output);
        wb.set_active_sheet("Data").unwrap();
        let output = saved(&wb);
        assert_eq!(selected_tabs(&output), [DATA], "{mode}");
        let expected = part_text(&input, CHART_SHEET);
        assert_eq!(part_text(&output, CHART_SHEET), expected, "{mode}");
    }
}

#[test]
fn a_sheet_of_an_uncompressed_package_is_selected() {
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (name, content) in parts(&rich_workbook()) {
        writer.start_file(name, options).unwrap();
        writer.write_all(&content).unwrap();
    }
    let input = writer.finish().unwrap().into_inner();
    for (mode, mut wb) in opened(&input) {
        wb.set_active_sheet(DATA_SHEET).unwrap();
        assert_eq!(selected_tabs(&saved(&wb)), [DATA], "{mode}");
    }
}

#[cfg(feature = "encryption")]
#[test]
fn a_sheet_of_an_encrypted_workbook_is_selected() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("encrypted.xlsx");
    let wb = Workbook::open_from_buffer(&rich_workbook()).unwrap();
    wb.save_with_password(&path, "secret").unwrap();
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb = Workbook::open_with_password_with_options(&path, "secret", &options).unwrap();
    wb.set_active_sheet(DATA_SHEET).unwrap();
    assert_eq!(selected_tabs(&saved(&wb)), [DATA]);
}

/// A sheet that cannot be read keeps its state, and the others change.
#[test]
fn an_unreadable_sheet_does_not_stop_the_activation() {
    let input = replaced(
        &rich_workbook(),
        DRAWING,
        "<dimension ref=\"A1\"/>",
        "<dimension ref=\"A1\">",
    );
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    wb.set_active_sheet(DATA_SHEET).unwrap();
    assert_eq!(wb.get_active_sheet(), DATA_SHEET);
    // The file cannot be saved, before as after.
    wb.save_to_buffer().unwrap_err();
    wb.delete_sheet(DRAWING_SHEET).unwrap_err();
}

/// Rows and sheets that were not read are still in the file afterwards.
#[test]
fn a_partly_read_workbook_loses_no_rows() {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    wb.new_sheet("Plain").unwrap();
    for row in 1..=9 {
        wb.set_cell_value("Data", &format!("A{row}"), f64::from(row))
            .unwrap();
        wb.set_cell_value("Plain", &format!("A{row}"), "Wow!")
            .unwrap();
    }
    wb.set_cell_formula("Sheet1", "A9", "Data!A9").unwrap();
    wb.set_cell_formula("Sheet1", "A8", "1+1").unwrap();
    let input = saved(&wb);

    for mode in [ReadMode::Lazy, ReadMode::Eager] {
        let limited = OpenOptions::new().read_mode(mode).sheet_rows(1);
        let open = || Workbook::open_from_buffer_with_options(&input, &limited).unwrap();
        let mut wb = open();
        wb.set_active_sheet("Data").unwrap();
        wb.set_sheet_name("Plain", "Renamed").unwrap();
        let output = saved(&wb);
        assert_eq!(selected_tabs(&output), [NOTES]);
        let full = reopen(output);
        assert_eq!(
            full.get_cell_value("Data", "A9").unwrap(),
            CellValue::Number(9.0)
        );
        assert_eq!(formula(&full, "Sheet1", "A9"), "Data!A9");

        // A sheet that was left out is read when it names the renamed one.
        let filtered = OpenOptions::new()
            .read_mode(mode)
            .sheets(vec!["Data".to_string()]);
        let mut wb = Workbook::open_from_buffer_with_options(&input, &filtered).unwrap();
        wb.set_active_sheet("Plain").unwrap();
        wb.set_sheet_name("Data", "Sales").unwrap();
        let output = saved(&wb);
        assert_eq!(selected_tabs(&output), [DRAWING]);
        let full = reopen(output);
        assert_eq!(formula(&full, "Sheet1", "A9"), "Sales!A9");
        assert_eq!(
            full.get_cell_value("Plain", "A9").unwrap(),
            CellValue::from("Wow!")
        );
    }
}

/// The sheets that name the changed one are loaded as a whole. The others keep
/// the limit.
#[test]
fn formulas_behind_the_row_limit_follow_a_rename_and_a_deletion() {
    const LAST_ROW: u32 = 60;
    let mut wb = Workbook::new();
    for sheet in ["Data", "Report", "Plain"] {
        wb.new_sheet(sheet).unwrap();
        for row in 1..=LAST_ROW {
            let text = format!("{sheet} {row}!");
            wb.set_cell_value(sheet, &format!("A{row}"), text).unwrap();
        }
    }
    wb.set_cell_formula("Report", "B50", "SUM(Data!A1:A9)+1")
        .unwrap();
    let input = saved(&wb);
    let assert_rows = |label: &str, wb: &Workbook, sheet: &str, text: &str| {
        for row in 1..=LAST_ROW {
            let value = wb.get_cell_value(sheet, &format!("A{row}")).unwrap();
            assert_eq!(value, format!("{text} {row}!").into(), "{label}");
        }
    };

    for mode in [ReadMode::Lazy, ReadMode::Eager, ReadMode::Stream] {
        let limited = OpenOptions::new().read_mode(mode).sheet_rows(5);
        let filtered = limited.clone().sheets(vec!["Data".to_string()]);
        // Reads load the first rows, and an activation changes the kept text.
        for (options, is_read) in [(&limited, false), (&limited, true), (&filtered, false)] {
            let label = format!("{mode:?} {is_read} {:?}", options.sheets);
            let open = || {
                let mut wb = Workbook::open_from_buffer_with_options(&input, options).unwrap();
                if is_read {
                    assert_eq!(wb.get_rows("Report").unwrap().len(), 5, "{label}");
                    wb.set_active_sheet("Report").unwrap();
                }
                wb
            };

            let mut wb = open();
            wb.set_sheet_name("Data", "New Data").unwrap();
            assert_eq!(formula(&wb, "Report", "B50"), "SUM('New Data'!A1:A9)+1");
            if options.sheets.is_none() {
                assert_eq!(wb.get_rows("Plain").unwrap().len(), 5, "{label}");
            }
            let output = saved(&wb);
            assert_eq!(
                selected_tabs(&output).len(),
                usize::from(is_read),
                "{label}"
            );
            let full = reopen(output);
            assert_eq!(formula(&full, "Report", "B50"), "SUM('New Data'!A1:A9)+1");
            for (sheet, text) in [
                ("New Data", "Data"),
                ("Report", "Report"),
                ("Plain", "Plain"),
            ] {
                assert_rows(&label, &full, sheet, text);
            }

            let mut wb = open();
            wb.delete_sheet("Data").unwrap();
            let full = reopen(saved(&wb));
            assert_eq!(formula(&full, "Report", "B50"), "SUM(#REF!)+1");
            for sheet in ["Report", "Plain"] {
                assert_rows(&label, &full, sheet, sheet);
            }
        }
    }
}

/// Streamed rows are written already.
#[test]
fn streamed_formulas_refuse_a_change_of_the_sheet_they_name() {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    wb.set_cell_formula("Sheet1", "A1", "Data!A1").unwrap();
    let mut writer = wb.new_stream_writer("Streamed").unwrap();
    let formula_cell = CellValue::Formula {
        expr: "Data!A1&\"<\"".to_string(),
        result: None,
    };
    writer.write_row(1, &[formula_cell]).unwrap();
    wb.apply_stream_writer(writer).unwrap();
    for result in [wb.set_sheet_name("Data", "Sales"), wb.delete_sheet("Data")] {
        let error = result.unwrap_err();
        assert!(
            matches!(error, Error::StreamedSheetMutation { .. }),
            "{error}"
        );
    }
    assert_eq!(formula(&wb, "Sheet1", "A1"), "Data!A1");
    wb.set_sheet_name("Sheet1", "First").unwrap();
    wb.set_sheet_name("Streamed", "Rows").unwrap();
    wb.delete_sheet("Rows").unwrap();
    wb.set_sheet_name("Data", "Sales").unwrap();
    assert_eq!(formula(&wb, "First", "A1"), "Sales!A1");
}

#[test]
fn a_refused_operation_changes_nothing() {
    // The table cannot be read, and its formula may name the sheet.
    let input = replaced(&rich_workbook(), TABLE, "ROW()*10</", "Notes!A1</x></");
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    let before = wb.save_to_buffer().unwrap();
    wb.set_sheet_name(NOTES_SHEET, "Memo").unwrap_err();
    wb.delete_sheet(NOTES_SHEET).unwrap_err();
    wb.set_sheet_name(NOTES_SHEET, "data").unwrap_err();
    wb.set_sheet_name(NOTES_SHEET, "a/b").unwrap_err();
    assert_eq!(wb.sheet_names(), ["Data", "Notes", "Drawing", "Pivot"]);
    assert_same_parts("refused", &wb.save_to_buffer().unwrap(), &before);
}

/// A chart that cannot be read does not keep a sheet from being renamed, as
/// before; a chart sheet can be renamed too.
#[test]
fn unreadable_charts_and_chart_sheets_do_not_stop_a_rename() {
    let input = replaced(&rich_workbook(), CHART, "</c:chartSpace>", "");
    // Loading all parts reports such a chart on opening.
    for (mode, options) in modes()
        .into_iter()
        .filter(|(mode, _)| !mode.contains("aux"))
    {
        let mut wb = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        wb.set_sheet_name(DATA_SHEET, "Sales").unwrap();
        let output = wb.save_to_buffer().unwrap();
        assert_eq!(
            part_text(&output, CHART),
            part_text(&input, CHART),
            "{mode}"
        );
        assert_contains(mode, &part_text(&output, DATA), &["<xm:f>Sales!B2:B4<"]);
    }
    for (mode, mut wb) in opened(&chart_sheet_workbook()) {
        wb.set_sheet_name("Chart1", "Overview").unwrap();
        wb.set_sheet_name("Data", "Sales").unwrap();
        let output = saved(&wb);
        assert_eq!(reopen(output.clone()).sheet_names(), ["Sales", "Overview"]);
        assert_contains(mode, &part_text(&output, CHART), &["Sales!$B$2:$B$4<"]);
    }
}

/// With a relationship, the location of a link is a place in another workbook,
/// which can have a sheet of the same name.
#[test]
fn a_place_in_another_workbook_keeps_its_sheet() {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    let local = HyperlinkType::Internal("Data!A2".to_string());
    wb.set_cell_hyperlink("Sheet1", "E3", local, None, None)
        .unwrap();
    let url = "https://example.com/book.xlsx".to_string();
    wb.set_cell_hyperlink("Sheet1", "E2", HyperlinkType::External(url), None, None)
        .unwrap();
    let input = replaced_once(
        &saved(&wb),
        DATA,
        "r:id=\"rId1\"",
        "r:id=\"rId1\" location=\"Data!A2\"",
    );

    for (mode, mut wb) in opened(&input) {
        wb.copy_sheet("Sheet1", "Copy").unwrap();
        wb.set_sheet_name("Data", "New").unwrap();
        for (target, remove) in [("New!A2", false), ("#REF!", true)] {
            if remove {
                wb.delete_sheet("New").unwrap();
            }
            let output = saved(&wb);
            let copy = parts(&output)
                .into_keys()
                .rfind(|path| path.starts_with("xl/worksheets/sheet"))
                .unwrap();
            for sheet in [DATA, &copy] {
                let sheet = part_text(&output, sheet);
                assert_eq!(
                    sheet.matches("location=\"Data!A2\"").count(),
                    1,
                    "{mode}: {sheet}"
                );
                assert_contains(mode, &sheet, &[&format!("location=\"{target}\"")]);
            }
        }
    }
}

/// XML may write any character as a reference to its number: also the mark that
/// ends a sheet name, and the letters of the name.
#[test]
fn encoded_sheet_names_in_table_formulas_follow_the_sheet() {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    let column = |name: &str| TableColumn {
        name: name.to_string(),
        totals_row_function: None,
        totals_row_label: None,
    };
    let table = TableConfig {
        name: "Sales".to_string(),
        display_name: "Sales".to_string(),
        range: "A1:B3".to_string(),
        columns: vec![column("Product"), column("Price")],
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &table).unwrap();
    let plain = edit_part(&saved(&wb), TABLE, |xml| {
        let end = xml.rfind("/></tableColumns>").unwrap();
        let formula = "><calculatedColumnFormula>FORMULA</calculatedColumnFormula></tableColumn>";
        format!("{}{formula}{}", &xml[..end], &xml[end + "/>".len()..])
    });
    for formula in [
        "Data&#33;A2",
        "Data&#x21;A2",
        "D&#97;ta&#33;A2",
        "&#x27;Data&#x27;&#x21;A2",
    ] {
        let input = replaced_once(&plain, TABLE, "FORMULA", formula);
        for (mode, mut wb) in opened(&input) {
            wb.set_sheet_name("Data", "New").unwrap();
            let formula = "<calculatedColumnFormula>New!A2</calculatedColumnFormula>";
            assert_contains(mode, &part_text(&saved(&wb), TABLE), &[formula]);
        }
        for (mode, mut wb) in opened(&input) {
            wb.delete_sheet("Data").unwrap();
            let formula = "<calculatedColumnFormula>#REF!</calculatedColumnFormula>";
            assert_contains(mode, &part_text(&saved(&wb), TABLE), &[formula]);
        }
    }
}

#[test]
fn a_copy_gets_the_names_of_its_original() {
    let mut wb = Workbook::new();
    wb.set_sheet_name("Sheet1", "My Data").unwrap();
    wb.new_sheet("Other").unwrap();
    wb.set_cell_value("My Data", "B1", 3.0).unwrap();
    wb.set_cell_formula("My Data", "A1", "Rate*2").unwrap();
    for (name, value) in [
        ("Rate", "'My Data'!$B$1+Other!$A$1"),
        ("_xlnm.Print_Area", "'My Data'!$A$1:$C$9"),
        ("_xlnm.Print_Titles", "'My Data'!$A:$A,'My Data'!$1:$1"),
    ] {
        wb.set_defined_name(name, value, Some("My Data"), Some("note"))
            .unwrap();
    }
    wb.set_defined_name("Global", "'My Data'!$B$1", None, None)
        .unwrap();
    for (mode, mut wb) in opened(&saved(&wb)) {
        wb.copy_sheet("My Data", "Copy").unwrap();
        let wb = reopen(saved(&wb));
        for (name, value) in [
            ("Rate", "Copy!$B$1+Other!$A$1"),
            ("_xlnm.Print_Area", "Copy!$A$1:$C$9"),
            ("_xlnm.Print_Titles", "Copy!$A:$A,Copy!$1:$1"),
        ] {
            assert_eq!(name_value(&wb, name, Some("Copy")), value, "{mode}");
        }
        let original = name_value(&wb, "_xlnm.Print_Area", Some("My Data"));
        assert_eq!(original, "'My Data'!$A$1:$C$9");
        assert_eq!(wb.get_all_defined_names().len(), 7, "{mode}");
    }
}

#[test]
fn a_copy_gets_its_own_printer_settings() {
    const SETTINGS: &str = "xl/printerSettings/printerSettings1.bin";
    let bytes = {
        let mut wb = Workbook::new();
        wb.new_sheet("Other").unwrap();
        saved(&wb)
    };
    let relationship = concat!(
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
        "<Relationship Id=\"rId7\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings\" ",
        "Target=\"../printerSettings/printerSettings1.bin\"/></Relationships>"
    );
    let setup = concat!(
        "<sheetData/><pageSetup xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ",
        "orientation=\"landscape\" r:id=\"rId7\"/>"
    );
    let kind = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";
    let bytes = replaced(&bytes, DATA, "<sheetData/>", setup);
    let bytes = with_part(&bytes, "xl/worksheets/_rels/sheet1.xml.rels", relationship);
    let bytes = with_part(&bytes, SETTINGS, b"\x00printer\xff".to_vec());
    // Excel types the part by its extension, other writers by its name.
    for declaration in [
        format!("<Default Extension=\"bin\" ContentType=\"{kind}\"/>"),
        format!("<Override PartName=\"/{SETTINGS}\" ContentType=\"{kind}\"/>"),
    ] {
        let input = replaced(
            &bytes,
            "[Content_Types].xml",
            "</Types>",
            &format!("{declaration}</Types>"),
        );
        for (mode, mut wb) in opened(&input) {
            wb.copy_sheet("Sheet1", "Copy").unwrap();
            let output = saved(&wb);
            let copied = &parts(&output)["xl/printerSettings/printerSettings2.bin"];
            assert_eq!(copied, b"\x00printer\xff", "{mode}");
            wb.delete_sheet("Sheet1").unwrap();
            let output = saved(&wb);
            assert_contains(mode, &part_text(&output, DRAWING), &["r:id=\"rId7\""]);
            assert!(!parts(&output).contains_key(SETTINGS), "{mode}");
        }
    }
}

/// Excel declares VML only by its extension.
#[test]
fn a_sheet_with_notes_and_threads_can_be_copied_and_saved() {
    for (mode, mut wb) in opened(&rich_workbook()) {
        wb.copy_sheet(NOTES_SHEET, "Copy").unwrap();
        let mut reopened = reopen(saved(&wb));
        for sheet in [NOTES_SHEET, "Copy"] {
            let threads = reopened.get_threaded_comments(sheet).unwrap();
            assert_eq!(threads.len(), 2, "{mode}: {sheet}");
            let notes = reopened.get_comments(sheet).unwrap();
            assert_eq!(notes.len(), 2, "{mode}: {sheet}");
        }
        assert_eq!(reopened.get_persons().len(), 2, "{mode}");
        // The thread of the original keeps what the model lacks.
        let path = "xl/threadedComments/threadedComment1.xml";
        let input = part_text(&rich_workbook(), path);
        assert_eq!(part_text(&saved(&wb), path), input, "{mode}");
        let input = ThreadedCommentInput {
            author: "New".to_string(),
            text: "Later".to_string(),
            parent_id: None,
        };
        reopened.add_threaded_comment("Copy", "D9", &input).unwrap();
        saved(&reopened);
    }
}

#[test]
fn a_sheet_with_form_controls_can_be_copied_in_every_mode() {
    let mut wb = Workbook::new();
    let button = FormControlConfig::button("C3", "Run");
    wb.add_form_control("Sheet1", button).unwrap();
    for (mode, mut wb) in opened(&saved(&wb)) {
        wb.copy_sheet("Sheet1", "Copy")
            .unwrap_or_else(|error| panic!("{mode}: {error}"));
        let mut reopened = reopen(saved(&wb));
        for sheet in ["Sheet1", "Copy"] {
            let controls = reopened.get_form_controls(sheet).unwrap();
            assert_eq!(controls.len(), 1, "{mode}: {sheet}");
        }
    }
}
