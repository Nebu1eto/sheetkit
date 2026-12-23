//! Compares SheetKit with results that were measured in Excel.

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::utils::cell_ref::column_number_to_name;
use sheetkit_core::workbook::Workbook;

use super::package::{part_text, with_part};

/// A formula and Excel's result: `o` for an ordinary formula or `a` for an array
/// formula, the row of its cell, the rows and columns that it fills, its text,
/// and the results, with ` , ` between columns and ` ; ` between rows.
///
/// Text begins with an apostrophe, and EMPTY is text without characters. The
/// formulas are on the sheet C, and the data is on the sheet D.
pub type Case = (char, u32, usize, usize, &'static str, &'static str);

/// Pairs of a cell and the text of its value, written as in a [`Case`]; a formula
/// begins with an equals sign.
pub type Data<'a> = &'a [(&'a str, &'a str)];

/// The stored result that a formula has before the calculation.
const STORED: &str = "987654.321";

/// The value that `text` stands for in a table; a formula has an equals sign.
fn value(text: &str) -> CellValue {
    match text {
        "TRUE" => CellValue::Bool(true),
        "FALSE" => CellValue::Bool(false),
        "EMPTY" => CellValue::String(String::new()),
        _ => match (text.strip_prefix('\''), text.strip_prefix('=')) {
            (Some(text), _) => CellValue::String(text.to_string()),
            (_, Some(formula)) => CellValue::Formula {
                expr: formula.to_string(),
                result: None,
            },
            _ => match text.parse() {
                Ok(number) => CellValue::Number(number),
                Err(_) => CellValue::Error(text.to_string()),
            },
        },
    }
}

fn is_same(ours: &CellValue, text: &str, tolerance: f64) -> bool {
    match (ours, value(text)) {
        (CellValue::Number(ours) | CellValue::Date(ours), CellValue::Number(excel)) => {
            *ours == excel || ((ours - excel) / excel).abs() < tolerance
        }
        (ours, excel) => *ours == excel,
    }
}

fn escaped(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

/// Calculates `cases` with `calculate_all` over `data` and checks every result
/// against Excel's. Numbers may differ by `tolerance` relative to Excel's. `kept` lists the formulas that SheetKit does
/// not calculate, so that they keep their stored result.
///
/// Array formulas that fill several cells are left out until SheetKit
/// calculates them.
pub fn check(data: Data, cases: &[Case], kept: &[&str], tolerance: f64) {
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", "D").unwrap();
    for (cell, text) in data {
        workbook.set_cell_value("D", cell, value(text)).unwrap();
    }
    workbook.new_sheet("C").unwrap();
    let bytes = workbook.save_to_buffer().unwrap();

    let cases: Vec<_> = cases.iter().filter(|case| case.2 * case.3 == 1).collect();
    let mut rows: BTreeMap<u32, String> = BTreeMap::new();
    let cell_of = |index: usize| column_number_to_name(100 + index as u32).unwrap();
    for (index, case) in cases.iter().enumerate() {
        let cell = format!("{}{}", cell_of(index), case.1);
        let kind = match case.0 {
            'a' => format!(" t=\"array\" ref=\"{cell}\""),
            _ => String::new(),
        };
        let formula = escaped(case.4);
        rows.entry(case.1).or_default().push_str(&format!(
            "<c r=\"{cell}\"><f{kind}>{formula}</f><v>{STORED}</v></c>"
        ));
    }
    let rows: String = rows
        .iter()
        .map(|(row, cells)| format!("<row r=\"{row}\">{cells}</row>"))
        .collect();
    let part = "xl/worksheets/sheet2.xml";
    let xml = part_text(&bytes, part);
    let data = format!("<sheetData>{rows}</sheetData>");
    let patched = xml
        .replace("<sheetData></sheetData>", &data)
        .replace("<sheetData/>", &data);
    assert_ne!(patched, xml, "the sheet C has no empty sheetData");
    let mut workbook = Workbook::open_from_buffer(&with_part(&bytes, part, patched)).unwrap();
    workbook.calculate_all().unwrap();

    let mut different = Vec::new();
    for (index, case) in cases.iter().enumerate() {
        let cell = format!("{}{}", cell_of(index), case.1);
        let CellValue::Formula { result, .. } = workbook.get_cell_value("C", &cell).unwrap() else {
            panic!("{cell} is no formula");
        };
        let result = result.map_or(CellValue::Empty, |result| *result);
        let expected = if kept.contains(&case.4) {
            STORED
        } else {
            case.5
        };
        if !is_same(&result, expected, tolerance) {
            different.push(format!(
                "{} {} | expected {expected} | SheetKit {result:?}",
                case.0, case.4
            ));
        }
    }
    assert!(different.is_empty(), "{different:#?}");
}
