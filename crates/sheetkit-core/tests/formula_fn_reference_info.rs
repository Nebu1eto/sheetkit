//! Functions of the family `reference_info` against results measured in Excel 16.118.

mod support;

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::utils::cell_ref::cell_name_to_coordinates;
use sheetkit_core::workbook::Workbook;

use support::excel::{DataFile, Expected};
use support::package::with_parts;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "reference_info.tsv",
    text: include_str!("data/excel/reference_info.tsv"),
};

/// The sheets before the sheet C with the formulas.
const SHEETS: [&str; 6] = ["D", "Jan", "My Sheet", "Hid", "It's", "Tab"];

/// A sheet, a cell, and its value as in a data file. A formula after an equals
/// sign goes into the file as it is, and so does a whole element.
type Cell<'a> = (&'a str, &'a str, &'a str);

fn escaped(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn cell_xml(cell: &str, text: &str) -> String {
    if text.starts_with("<c ") {
        return text.to_string();
    }
    if let Some(formula) = text.strip_prefix('=') {
        return format!("<c r=\"{cell}\"><f>{}</f></c>", escaped(formula));
    }
    if let Some(text) = text.strip_prefix('\'') {
        let text = escaped(text);
        return format!("<c r=\"{cell}\" t=\"inlineStr\"><is><t>{text}</t></is></c>");
    }
    match text {
        "TRUE" => format!("<c r=\"{cell}\" t=\"b\"><v>1</v></c>"),
        _ => format!("<c r=\"{cell}\"><v>{text}</v></c>"),
    }
}

/// A workbook with the `SHEETS` and `cells`, written without SheetKit's rules for
/// formulas.
fn workbook_with(cells: &[Cell]) -> Workbook {
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", SHEETS[0]).unwrap();
    for sheet in &SHEETS[1..] {
        workbook.new_sheet(sheet).unwrap();
    }
    let bytes = workbook.save_to_buffer().unwrap();
    let mut parts = Vec::new();
    for (index, sheet) in SHEETS.iter().enumerate() {
        let mut rows: BTreeMap<u32, BTreeMap<u32, String>> = BTreeMap::new();
        for (_, cell, text) in cells.iter().filter(|(name, ..)| name == sheet) {
            let (col, row) = cell_name_to_coordinates(cell).unwrap();
            rows.entry(row)
                .or_default()
                .insert(col, cell_xml(cell, text));
        }
        let rows: String = rows
            .iter()
            .map(|(row, cells)| {
                let cells: String = cells.values().map(String::as_str).collect();
                format!("<row r=\"{row}\">{cells}</row>")
            })
            .collect();
        let xml = format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet \
             xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
             <sheetData>{rows}</sheetData></worksheet>"
        );
        parts.push((format!("xl/worksheets/sheet{}.xml", index + 1), xml));
    }
    let parts: Vec<_> = parts
        .iter()
        .map(|(path, xml)| (path.as_str(), xml.clone()))
        .collect();
    Workbook::open_from_buffer(&with_parts(&bytes, &parts)).unwrap()
}

/// [`workbook_with`] the cells of a section.
fn workbook_of(section: &str) -> Workbook {
    let cells = EXCEL.section(section).cells;
    let cells: Vec<Cell> = cells
        .iter()
        .map(|(sheet, cell, text)| (sheet.as_str(), cell.as_str(), text.as_str()))
        .collect();
    workbook_with(&cells)
}

/// What FORMULATEXT gives for each of `formulas` in a cell of the sheet D, or the
/// stored result `"kept"`.
fn shown(formulas: &[&str]) -> Vec<String> {
    let mut cells = Vec::new();
    for (index, formula) in formulas.iter().enumerate() {
        let row = index + 1;
        cells.push((format!("ZA{row}"), format!("={formula}")));
        let text =
            format!("<c r=\"ZB{row}\" t=\"str\"><f>_xlfn.FORMULATEXT(ZA{row})</f><v>kept</v></c>");
        cells.push((format!("ZB{row}"), text));
    }
    let cells: Vec<Cell> = cells
        .iter()
        .map(|(cell, text)| ("D", cell.as_str(), text.as_str()))
        .collect();
    let mut workbook = workbook_with(&cells);
    workbook.calculate_all().unwrap();
    let result = |row: usize| match workbook.get_cell_value("D", &format!("ZB{row}")) {
        Ok(CellValue::Formula { result, .. }) => result.map(|value| *value),
        other => panic!("{other:?}"),
    };
    (1..=formulas.len())
        .map(|row| match result(row) {
            Some(CellValue::String(text)) => text,
            other => format!("{other:?}"),
        })
        .collect()
}

const NAMES: [(&str, &str); 5] = [
    ("Rate", "D!$A$1"),
    ("Block", "D!$A$1:$A$3"),
    ("Const", "5"),
    ("Frm", "D!$A$1:$A$3*2"),
    ("Multi", "D!$A$1:$A$2,D!$C$1"),
];

/// Cells, sheets, and formulas.
///
/// Formulas of which Excel looks at the name of the file, or that have a type which is
/// not one of the English names of a type that depends on the cells alone.
#[test]
fn functions_about_cells_give_excels_results() {
    let mut workbook = workbook_of("cases");
    for (name, value) in NAMES {
        workbook.set_defined_name(name, value, None, None).unwrap();
    }
    EXCEL.check_in(workbook, "cases", 1e-14);
}

/// HYPERLINK over arrays, with other cells in B2 and B3.
#[test]
fn hyperlinks_over_arrays_give_excels_results() {
    EXCEL.check_in(workbook_of("links"), "links", 1e-14);
}

/// The rows of the section `name` for which FORMULATEXT gives something else than the text
/// of Excel, or than the stored result if they keep it.
fn differences(name: &str) -> Vec<String> {
    let cases = EXCEL.section(name).cases;
    let formulas: Vec<&str> = cases.iter().map(|case| case.formula.as_str()).collect();
    let rows = cases.iter().zip(shown(&formulas));
    rows.filter_map(|(case, shown)| {
        let expected = match case.expected {
            Expected::Kept => "kept",
            _ => case.excel.strip_prefix('\'').unwrap(),
        };
        let place = format!("{}:{}", EXCEL.name, case.line);
        (shown != expected)
            .then(|| format!("{place}: {} | expected {expected} | {shown}", case.formula))
    })
    .collect()
}

/// Formulas as a file may hold them, and as Excel shows them.
#[test]
fn formulas_are_shown_as_excel_shows_them() {
    let different = differences("shown");
    assert!(different.is_empty(), "{different:#?}");
}

/// Formulas that Excel shows as given here and that SheetKit does not write yet: the
/// cell with FORMULATEXT keeps its result.
#[test]
fn the_text_of_other_formulas_is_kept() {
    let different = differences("not_shown");
    assert!(different.is_empty(), "{different:#?}");
}

/// The value of a cell of the sheet D after the calculation of `cells`.
fn value_of(cells: &[Cell], cell: &str) -> CellValue {
    let mut workbook = workbook_with(cells);
    workbook.calculate_all().unwrap();
    match workbook.get_cell_value("D", cell).unwrap() {
        CellValue::Formula { result, .. } => result.map_or(CellValue::Empty, |value| *value),
        value => value,
    }
}

#[test]
fn a_formula_can_ask_for_its_own_text() {
    let cells = [("D", "A2", "=_xlfn.FORMULATEXT(A2)")];
    let text = CellValue::String("=FORMULATEXT(A2)".to_string());
    assert_eq!(value_of(&cells, "A2"), text);
}

#[test]
fn a_line_break_in_a_formula_stays() {
    let cells = [("D", "A1", "=1+\n2"), ("D", "A2", "=_xlfn.FORMULATEXT(A1)")];
    let text = CellValue::String("=1+\n2".to_string());
    assert_eq!(value_of(&cells, "A2"), text);
}

/// Excel cannot hold such a formula; its documentation gives this result.
#[test]
fn the_text_of_a_too_long_formula_is_not_available() {
    let text = |letters: usize| {
        let formula = format!("=\"{}\"", "a".repeat(letters));
        let cells = [
            ("D", "A1", formula.as_str()),
            ("D", "A2", "=_xlfn.FORMULATEXT(A1)"),
        ];
        (value_of(&cells, "A2"), CellValue::String(formula))
    };
    let (shown, formula) = text(8_189);
    assert_eq!(shown, formula);
    assert_eq!(text(8_190).0, CellValue::Error("#N/A".to_string()));
}

/// Excel shows it without braces, but how it shows such a formula was not measured.
#[test]
fn the_text_of_a_dynamic_array_has_no_braces() {
    let dynamic = "<c r=\"A1\" cm=\"1\"><f t=\"array\" ref=\"A1\">SUM(1,2)</f><v>3</v></c>";
    let text = "<c r=\"B1\"><f>_xlfn.FORMULATEXT(A1)</f><v>8.5</v></c>";
    let cells = [
        ("D", "A1", dynamic),
        ("D", "B1", text),
        ("D", "C1", "=_xlfn.ISFORMULA(A1)"),
    ];
    let shown = CellValue::String("=SUM(1,2)".to_string());
    assert_eq!(value_of(&cells, "B1"), shown);
    assert_eq!(value_of(&cells, "C1"), CellValue::Bool(true));
}

#[test]
fn a_type_of_cell_that_is_not_calculated_keeps_the_stored_result() {
    let stored = |formula: &str| {
        let xml = format!("<c r=\"B1\"><f>{formula}</f><v>8.5</v></c>");
        value_of(&[("D", "A1", "7"), ("D", "B1", &xml)], "B1")
    };
    for formula in [
        "CELL(\"width\",A1)",
        "CELL(\"filename\")",
        "CELL(\"row\")",
        "CELL(\"contents\")+1",
        "IFERROR(CELL(\"format\",A1),1)",
    ] {
        assert_eq!(stored(formula), CellValue::Number(8.5), "{formula}");
    }
    let formula = "IF(A1=7,CELL(\"row\",A1),CELL(\"width\",A1))";
    assert_eq!(stored(formula), CellValue::Number(1.0));
}

/// Broken text neither panics nor gives a guess.
#[test]
fn broken_formulas_keep_the_stored_text() {
    let formulas = [
        "(",
        ")",
        "SUM(",
        "SUM(1))",
        "1+",
        "+",
        ",",
        "A1:",
        ":A1",
        "'",
        "'a'",
        "'D'!",
        "D!",
        "\"",
        "{",
        "{1",
        "{1,}",
        "{}",
        "[",
        "Sales[",
        "Sales[']",
        "#",
        "#X",
        "$",
        "$$A1",
        "A0",
        "1E",
        "1E+",
        "1E99999999999999999999",
        ".",
        "é(",
        "é",
        "A1#",
        "@A1",
        "A1 é",
        "%",
        "_xlfn.SINGLE()",
        "_xlfn.ANCHORARRAY(1)",
        "()",
        "SUM(,",
        "A1:(",
        "A1048577",
        "1:0",
    ];
    for (formula, shown) in formulas.iter().zip(shown(&formulas)) {
        assert_eq!(shown, "kept", "{formula}");
    }
}
