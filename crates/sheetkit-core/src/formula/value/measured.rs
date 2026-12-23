//! The results that Excel 16.118 gives for formulas with arrays and calculated
//! references, and the tests that compare SheetKit with them.
//!
//! They are in the file `measured.tsv`, in the format that
//! `tests/data/excel/README.md` describes. The data is on the sheet D and the
//! formulas are on the sheet C.
//!
//! Left out are rows whose difference has nothing to do with arrays: IMPOWER
//! and IMSQRT write more digits than Excel, and XIRR without a solution gives
//! #NUM! where Excel gives 2.98E-9.

use crate::cell::CellValue;
use crate::formula::eval::{
    Calculation, CellArea, CellDataProvider, CellSnapshot, Evaluator, Unknown,
};
use crate::formula::parser::parse_formula;
use crate::formula::value::{is_measured, Mode, Operand, ARRAY_STEPS};
use crate::utils::cell_ref::{cell_name_to_coordinates, column_number_to_name};
use crate::workbook::Workbook;

/// A formula and Excel's result.
struct Case {
    /// The number of the line in the file.
    line: usize,
    is_array: bool,
    row: u32,
    height: u32,
    width: u32,
    formula: &'static str,
    excel: &'static str,
    /// Whether the formula keeps its stored result, because its rule is not known.
    is_kept: bool,
}

/// A section of the file: the cells, and the formulas over them.
#[derive(Default)]
struct Table {
    data: Vec<(&'static str, &'static str)>,
    cases: Vec<Case>,
}

fn tables() -> Vec<Table> {
    let text = include_str!("measured.tsv");
    assert!(!text.contains('\\'), "escapes are not read here");
    let mut tables: Vec<Table> = Vec::new();
    for (index, line) in text.lines().enumerate() {
        let fields: Vec<&str> = line.split('\t').collect();
        match fields[..] {
            [""] => {}
            [header] if header.starts_with('[') => tables.push(Table::default()),
            ["D", cell, text] => tables.last_mut().unwrap().data.push((cell, text)),
            [mode @ ("o" | "a"), row, shape, formula, excel, ref rest @ ..] => {
                let (height, width) = shape.split_once('x').unwrap();
                tables.last_mut().unwrap().cases.push(Case {
                    line: index + 1,
                    is_array: mode == "a",
                    row: row.parse().unwrap(),
                    height: height.parse().unwrap(),
                    width: width.parse().unwrap(),
                    formula,
                    excel,
                    is_kept: rest == ["kept"],
                });
            }
            _ => panic!("line {}: {line}", index + 1),
        }
    }
    tables
}

impl Case {
    /// What differs from Excel, or from the stored result if the formula keeps it.
    fn difference(&self, expected: &str, ours: &str) -> String {
        let (line, formula) = (self.line, self.formula);
        format!("measured.tsv:{line}: {formula} | expected {expected} | SheetKit {ours}")
    }
}

/// The value that `text` stands for in a table, a formula with an equals sign.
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

/// How far a number may be from Excel's: a rounding error of the last digit, or
/// what the approximation in a function of `formula` leaves.
fn tolerance(formula: &str) -> f64 {
    let is_approximate = ["IRR(", "RATE(", "BESSEL"]
        .iter()
        .any(|name| formula.contains(name));
    if is_approximate {
        1e-5
    } else {
        1e-14
    }
}

/// Whether `ours` is Excel's result `text` of `formula`.
fn is_same(ours: &CellValue, text: &str, formula: &str) -> bool {
    match (ours, value(text)) {
        (CellValue::Empty, CellValue::Number(number)) => number == 0.0,
        (CellValue::Number(ours) | CellValue::Date(ours), CellValue::Number(number)) => {
            *ours == number || ((ours - number) / number).abs() < tolerance(formula)
        }
        (ours, value) => *ours == value,
    }
}

fn sheet_and_cell(name: &str) -> (&str, &str) {
    name.rsplit_once('!').unwrap_or(("D", name))
}

/// The differences between `calculate_all` and the table for the ordinary formulas.
fn compare_ordinary(table: &Table) -> Vec<String> {
    const STORED: f64 = 987_654.321;
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", "D").unwrap();
    for sheet in ["Jan", "Feb", "Mar", "Hid", "Apr", "My Sheet", "C"] {
        workbook.new_sheet(sheet).unwrap();
    }
    for (name, text) in &table.data {
        let (sheet, cell) = sheet_and_cell(name);
        workbook.set_cell_value(sheet, cell, value(text)).unwrap();
    }
    let ordinary = || {
        table
            .cases
            .iter()
            .filter(|case| !case.is_array)
            .zip(100_u32..)
    };
    for (case, col) in ordinary() {
        let cell = format!("{}{}", column_number_to_name(col).unwrap(), case.row);
        let formula = CellValue::Formula {
            expr: case.formula.to_string(),
            result: Some(Box::new(CellValue::Number(STORED))),
        };
        workbook.set_cell_value("C", &cell, formula).unwrap();
    }
    workbook.calculate_all().unwrap();
    let mut different = Vec::new();
    for (case, col) in ordinary() {
        let cell = format!("{}{}", column_number_to_name(col).unwrap(), case.row);
        let CellValue::Formula { result, .. } = workbook.get_cell_value("C", &cell).unwrap() else {
            panic!("{cell} is no formula");
        };
        let result = result.map_or(CellValue::Empty, |result| *result);
        let is_kept = result == CellValue::Number(STORED);
        if is_kept != case.is_kept || !is_kept && !is_same(&result, case.excel, case.formula) {
            let expected = if case.is_kept { "kept" } else { case.excel };
            different.push(case.difference(expected, &format!("{result:?}")));
        }
    }
    different
}

/// The differences between the array calculation and the table for the array
/// formulas.
fn compare_arrays(table: &Table) -> Vec<String> {
    let mut cells = CellSnapshot::new("C".to_string());
    for (name, text) in &table.data {
        let (sheet, cell) = sheet_and_cell(name);
        let (col, row) = cell_name_to_coordinates(cell).unwrap();
        cells.set_cell(sheet, col, row, value(text));
    }
    let mut different = Vec::new();
    for case in table.cases.iter().filter(|case| case.is_array) {
        let expr = parse_formula(case.formula).unwrap();
        let area = CellArea {
            min_col: 100,
            min_row: case.row,
            max_col: 99 + case.width,
            max_row: case.row + case.height - 1,
        };
        let is_known = if area.len() == 1 {
            Calculation::of(&expr, true).is_some()
        } else {
            is_measured(&expr, Mode::Cells, Unknown::Reject)
        };
        if is_known == case.is_kept {
            let (expected, ours) = match is_known {
                true => ("kept", "calculated"),
                false => (case.excel, "not calculated"),
            };
            different.push(case.difference(expected, ours));
        }
        if !is_known {
            continue;
        }
        let mut evaluator = Evaluator::new(&cells as &dyn CellDataProvider).for_cell(100, case.row);
        let result = evaluator.eval_elements(&expr, area).unwrap();
        let expected = case.excel.split(" ; ").map(|row| row.split(" , "));
        for (row, expected) in expected.enumerate() {
            for (column, expected) in expected.enumerate() {
                let ours = shown(&result, row, column);
                if !is_same(&ours, expected, case.formula) {
                    let place = format!("{ours:?} at {row}, {column}");
                    different.push(case.difference(expected, &place));
                }
            }
        }
    }
    different
}

/// What the cell in `row` and `column` of the range that an array formula fills shows.
fn shown(result: &Operand, row: usize, column: usize) -> CellValue {
    let missing = CellValue::Error("#N/A".to_string());
    result.get(row, column).cloned().unwrap_or(missing)
}

#[test]
fn ordinary_formulas_give_excels_results() {
    let different: Vec<String> = tables().iter().flat_map(compare_ordinary).collect();
    assert!(different.is_empty(), "{different:#?}");
}

#[test]
fn array_formulas_give_excels_results() {
    let different: Vec<String> = tables().iter().flat_map(compare_arrays).collect();
    assert!(different.is_empty(), "{different:#?}");
}

/// The array calculation costs formulas without arrays nothing: they never enter
/// it.
#[test]
fn formulas_without_arrays_do_not_enter_the_array_calculation() {
    let (mut scalar, mut arrays) = (0, 0);
    for case in tables().iter().flat_map(|table| &table.cases) {
        let expr = parse_formula(case.formula).unwrap();
        let Some(calculation) = Calculation::of(&expr, case.is_array) else {
            continue;
        };
        let cells = CellSnapshot::new("C".to_string());
        let before = ARRAY_STEPS.get();
        let _ = Evaluator::new(&cells).eval_formula(&expr, calculation);
        let steps = ARRAY_STEPS.get() - before;
        if calculation == Calculation::Scalar {
            scalar += 1;
            assert_eq!(steps, 0, "{}", case.formula);
        } else {
            arrays += 1;
            assert!(steps > 0, "{}", case.formula);
        }
    }
    assert!(scalar > 200 && arrays > 800, "{scalar}, {arrays}");
}
