//! Formulas that Excel calculates over arrays or over several sheets, which
//! SheetKit does not: a cached result must survive `calculate_all`, and no
//! other result may pass for the right one.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::formula::{evaluate, parse_formula, CellSnapshot, FormulaLimits};
use sheetkit_core::workbook::Workbook;
use support::package::{part_text, with_part};

const SHEET: &str = "Sheet1";
const SHEET_PART: &str = "xl/worksheets/sheet1.xml";

fn number(value: f64) -> CellValue {
    CellValue::Number(value)
}

fn error(code: &str) -> CellValue {
    CellValue::Error(code.to_string())
}

/// The sheets Sheet1, Data, Q1, and Q4. On Sheet1, A1:A9 is "y" except for
/// "x" in A2 and A5, and B1:B9 is 1 to 9; A1 of the other sheets is 50.
fn workbook() -> Workbook {
    let mut wb = Workbook::new();
    for sheet in ["Data", "Q1", "Q4"] {
        wb.new_sheet(sheet).unwrap();
        wb.set_cell_value(sheet, "A1", 50.0).unwrap();
    }
    for row in 1..=9_u32 {
        let key = if row == 2 || row == 5 { "x" } else { "y" };
        wb.set_cell_value(SHEET, &format!("A{row}"), key).unwrap();
        wb.set_cell_value(SHEET, &format!("B{row}"), f64::from(row))
            .unwrap();
    }
    wb
}

/// Stores `formula` with the cached value 777.
fn set_cached(wb: &mut Workbook, cell: &str, formula: &str) {
    let formula = CellValue::Formula {
        expr: formula.to_string(),
        result: Some(Box::new(number(777.0))),
    };
    wb.set_cell_value(SHEET, cell, formula).unwrap();
}

fn cached(wb: &Workbook, cell: &str) -> Option<CellValue> {
    match wb.get_cell_value(SHEET, cell).unwrap() {
        CellValue::Formula { result, .. } => result.map(|value| *value),
        value => panic!("{cell} should hold a formula, got {value:?}"),
    }
}

/// Checks what each formula, stored with the cached value 777 outside the
/// rows of the data, reads as before and after `calculate_all`.
fn check_cached(cases: &[(&str, CellValue)]) {
    let mut wb = workbook();
    let cells: Vec<_> = (0..cases.len()).map(|at| format!("D{}", at + 20)).collect();
    for (cell, (formula, _)) in cells.iter().zip(cases) {
        set_cached(&mut wb, cell, formula);
    }
    for (cell, (formula, expected)) in cells.iter().zip(cases) {
        let value = wb.evaluate_formula(SHEET, cell).unwrap();
        assert_eq!(&value, expected, "{formula} read by evaluate_formula");
    }
    wb.calculate_all().unwrap();
    for (cell, (formula, expected)) in cells.iter().zip(cases) {
        assert_eq!(cached(&wb, cell).as_ref(), Some(expected), "{formula}");
    }
}

#[test]
fn formulas_that_need_array_evaluation_keep_their_cached_values() {
    let formulas = [
        "LOOKUP(2,1/(A1:A9=\"x\"),B1:B9)",
        "lookup(2,1/(A1:A9=\"x\"),B1:B9)+1",
        "LOOKUP(9,B1:B9,B1:B9*2)",
        "SUMPRODUCT((A1:A9=\"x\")*B1:B9)",
        "IFERROR(SUMPRODUCT((A1:A9=\"x\")*B1:B9),0)",
        "INDEX(B1:B9,MATCH(1,(A1:A9=\"x\")*(B1:B9>1),0))",
        "INDEX(B1:B9,MATCH(1,INDEX((A1:A9=\"x\")*(B1:B9>1),0,1),0))",
        "MAX(INDEX((A1:A9=\"x\")*B1:B9,0))",
        "MODE(B1:B9*0)",
        "IRR(B1:B9-3)",
        "ROWS(B1:B9*1)",
        // A range that reaches the function around it through another node.
        "VLOOKUP(\"x\",IF(TRUE,A1:B9,A1:B3),2,FALSE)",
        "SUM(IF(TRUE,B1:B9,B1:B3))",
        "SUM(1,CHOOSE(1,(B1:B9),B1:B3))",
        "SUM(SWITCH(1,1,B1:B9))",
        "SUM(_xlfn.IFS(TRUE,B1:B9))",
        "COUNTIF(IF(TRUE,B1:B9),\">1\")",
        "SUM((B1:B9))",
        "SUM(IF(TRUE,INDEX(A1:B9,0,2)))",
    ];
    check_cached(&formulas.map(|formula| (formula, number(777.0))));
}

#[test]
fn ordinary_formulas_with_ranges_are_still_calculated() {
    check_cached(&[
        ("LOOKUP(4.5,B1:B9,B1:B9)", number(4.0)),
        ("INDEX(B1:B9,MATCH(\"x\",A1:A9,0))", number(2.0)),
        ("SUM(INDEX(A1:B9,0,2))", number(45.0)),
        ("MODE(B1:B9,SUM(B1:B2),INDEX(B1:B9,9))", number(3.0)),
        ("IF(SUM(B1:B9)>1,MAX(B1:B9),0)", number(9.0)),
        ("SUM(IF(B1>0,B9,B1),COUNTIF(A1:A9,\"x\"))", number(11.0)),
        ("SUMIFS(B1:B9,A1:A9,\"x\",B1:B9,\">2\")", number(5.0)),
        ("ROWS(B1:B9)+ROW(B7)+COLUMNS(B1)", number(17.0)),
        ("MATCH(1,#REF!,0)", error("#REF!")),
        // One cell as the table of a lookup.
        ("MATCH(\"y\",A1,0)", number(1.0)),
        ("INDEX(B1,1)", number(1.0)),
        // Implicit intersection finds no cell in these rows.
        ("SUM(B1:B9*2)", error("#VALUE!")),
        ("ABS(B1:B9)", error("#VALUE!")),
        ("SUM(IFERROR(B1:B9,0))", number(0.0)),
        ("SUM(IF(B1:B9>0,1,0))", error("#VALUE!")),
    ]);
}

#[test]
fn array_formulas_are_calculated_when_every_range_gives_one_value() {
    let bytes = workbook().save_to_buffer().unwrap();
    let cases = [
        ("VLOOKUP(\"x\",A1:B9,2,FALSE)", 2.0),
        ("SUMIF(A1:A9,\"x\",B1:B9)", 7.0),
        ("SUM(B1:B9)", 45.0),
        ("SUM(ROW(B1:B9))", 777.0),
        ("SUM(INDEX(A1:B9,0,2))", 777.0),
        ("INDEX(B1:B9,0)", 777.0),
        ("SUM(COUNTIF(A1:A9,A1:A9))", 777.0),
        ("SUM(IF(B1:B9>1,B1:B9))", 777.0),
        ("LOOKUP(2,1/(A1:A9=\"x\"),B1:B9)", 777.0),
    ];
    let rows: String = (20..)
        .zip(&cases)
        .map(|(row, (formula, _))| {
            let formula = formula.replace('>', "&gt;");
            format!(
                "<row r=\"{row}\"><c r=\"D{row}\"><f t=\"array\" ref=\"D{row}\">{formula}</f>\
                 <v>777</v></c></row>"
            )
        })
        .collect();
    let xml = part_text(&bytes, SHEET_PART).replace("</sheetData>", &format!("{rows}</sheetData>"));
    let mut wb = Workbook::open_from_buffer(&with_part(&bytes, SHEET_PART, xml)).unwrap();
    wb.calculate_all().unwrap();
    for (row, (formula, expected)) in (20..).zip(&cases) {
        assert_eq!(
            cached(&wb, &format!("D{row}")),
            Some(number(*expected)),
            "{formula}"
        );
    }
}

#[test]
fn references_to_several_sheets_never_read_one_of_them() {
    let unsupported = [
        "SUM(Sheet1:Data!B1)",
        "SUM('Q1:Q4'!A1)",
        "SUM(Q1:Q4!A1)",
        "SUM(Q1:Q4!A1:B2)",
        "SUM(B1:Data!B2)",
        "SUM(Sheet1!B1:Data!B9)",
        "ROWS(B1:Data!B2)",
    ];
    check_cached(&unsupported.map(|formula| (formula, number(777.0))));
    check_cached(&[
        ("SUM(Sheet1!B1:Sheet1!B9)", number(45.0)),
        ("SUM(Sheet1!B1:SHEET1!B9)", number(45.0)),
    ]);

    // Without a cached value the result is an error. Read as a range from Q1
    // to A1, the formula in B1 of Q4 would also refer to itself.
    let mut wb = workbook();
    for (row, formula) in (20..).zip(unsupported) {
        if let Ok(value) = wb.evaluate_formula(SHEET, formula) {
            assert_eq!(value, error("#REF!"), "{formula}");
        }
        wb.set_cell_formula(SHEET, &format!("D{row}"), formula)
            .unwrap();
    }
    wb.set_cell_formula("Q4", "B1", "SUM(Q1:Q4!A1)").unwrap();
    wb.calculate_all().unwrap();
    for (row, formula) in (20..).zip(unsupported) {
        let value = cached(&wb, &format!("D{row}"));
        assert!(
            value == Some(error("#REF!")) || value == Some(error("#VALUE!")),
            "{formula} gave {value:?}"
        );
    }

    // The evaluator itself, with another provider.
    let mut cells = CellSnapshot::new("One".to_string());
    cells.set_cell("One", 1, 1, number(1.0));
    for (formula, expected) in [
        ("SUM(A1:Two!B2)", error("#REF!")),
        ("SUM(One!A1:Two!B2)", error("#REF!")),
        ("SUM(One!A1:one!B2)", number(1.0)),
    ] {
        let expr = parse_formula(formula).unwrap();
        assert_eq!(evaluate(&expr, &cells).unwrap(), expected, "{formula}");
    }
}

#[test]
fn functions_over_a_missing_sheet_give_ref_errors() {
    for formula in [
        "COUNTIF(Missing!A1:A3,1)",
        "COUNTIFS(B1:B3,1,Missing!A1:A3,1)",
        "SUMIF(Missing!A1:A3,1)",
        "SUMIF(B1:B3,1,Missing!A1:A3)",
        "SUMIFS(B1:B3,Missing!A1:A3,1)",
        "AVERAGEIF(Missing!A1:A3,1)",
        "COUNTBLANK(Missing!A1:A3)",
        "VLOOKUP(1,Missing!A1:B3,2,FALSE)",
        "VLOOKUP(1,Missing!A1:B3,2)",
        "HLOOKUP(1,Missing!A1:B3,2,FALSE)",
        "MATCH(1,Missing!A:A,0)",
        "LOOKUP(1,Missing!A1:A3)",
        "INDEX(Missing!A1:A3,2)",
        "ROWS(Missing!A1:A3)",
        "ROW(Missing!A5)",
    ] {
        check_cached(&[(formula, error("#REF!"))]);
        let wb = workbook();
        let value = wb.evaluate_formula(SHEET, formula).unwrap();
        assert_eq!(value, error("#REF!"), "{formula}");
    }
    // These count an error, or take it as a value.
    check_cached(&[
        ("COUNT(Missing!A1:A3)", number(0.0)),
        ("COUNTA(Missing!A1:A3)", number(1.0)),
        ("ISERROR(COUNTIF(Missing!A1:A3,1))", CellValue::Bool(true)),
        ("IFERROR(VLOOKUP(1,Missing!A1:B3,2,FALSE),5)", number(5.0)),
    ]);
}

#[test]
fn evaluate_formula_parses_each_referenced_formula_once() {
    const ROWS: usize = 5_000;
    let mut wb = Workbook::new();
    wb.set_cell_value(SHEET, "B1", 1.0).unwrap();
    let mut texts = 0;
    for row in 2..=ROWS {
        // Two reads of the cell above, over a chain much longer than the
        // evaluator nests.
        let formula = format!("B{0}+B{0}-B{0}+1", row - 1);
        texts += formula.len();
        set_cached(&mut wb, &format!("B{row}"), &formula);
    }
    for formula in ["B5000", "MAX(B4000:B5000)", "B5000+B2500-B2500"] {
        let limits = FormulaLimits {
            operation_input_bytes: (texts + formula.len()) as u64,
            ..FormulaLimits::secure_default()
        };
        assert_eq!(
            wb.evaluate_formula_with_limits(SHEET, formula, limits)
                .unwrap(),
            number(ROWS as f64),
            "{formula}"
        );
        let too_few = FormulaLimits {
            operation_input_bytes: limits.operation_input_bytes - 1,
            ..limits
        };
        assert!(wb
            .evaluate_formula_with_limits(SHEET, formula, too_few)
            .is_err());
    }
}

/// Array constants, reference operators, and calls of expressions have a
/// syntax tree that nothing calculates yet.
#[test]
fn syntax_without_a_calculation_never_gives_a_result() {
    let formulas = [
        "{1,2;3,4}",
        "SUM({1,2,3})",
        "SUM(LARGE(B1:B9,{1,2,3}))",
        "ROWS({1;2})",
        "SUM(B1:INDEX(B1:B9,3))",
        "ROWS(B1:INDEX(B1:B9,3))",
        "COLUMN((B1,C1))",
        "SUM((B1:B2,B4))",
        "B1,B2",
        "SUM(A1:B2 B1:C3)",
        "SUM(A1:B2 (B1:C3))",
        "SUM(B1:B2:B4)",
        "B1:B9 A2:C2",
        "SUM(#REF!:B3)",
        "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(2)",
        "Sheet1!Twice(2)",
        // No function may take the failure for an error value or skip it.
        "IFERROR(SUM({1,2}),0)",
        "ISERROR(B1:B9 A2:C2)",
        "IF(TRUE,1,{1,2})",
        "COUNT({1,2},Missing!A1)",
        "IF(FALSE,Twice(1)(2),3)",
    ];
    check_cached(&formulas.map(|formula| (formula, number(777.0))));

    let mut wb = workbook();
    for (row, formula) in (20..).zip(formulas) {
        assert!(wb.evaluate_formula(SHEET, formula).is_err(), "{formula}");
        wb.set_cell_formula(SHEET, &format!("D{row}"), formula)
            .unwrap();
    }
    wb.calculate_all().unwrap();
    for (row, formula) in (20..).zip(formulas) {
        let value = cached(&wb, &format!("D{row}"));
        assert_eq!(value, Some(error("#VALUE!")), "{formula}");
    }

    // The evaluator itself fails where a function asks for the value.
    let cells = CellSnapshot::new(SHEET.to_string());
    for formula in [
        "{1,2}",
        "IFERROR(SUM({1,2}),0)",
        "ISERROR(B1:B9 A2:C2)",
        "F(1)(2)",
    ] {
        let expr = parse_formula(formula).unwrap();
        assert!(evaluate(&expr, &cells).is_err(), "{formula}");
    }

    // The operators @ and # are the functions that files hold for them, which
    // are unknown.
    for formula in [
        "@B1:B9",
        "_xlfn.SINGLE(B1:B9)",
        "B1#",
        "_xlfn.ANCHORARRAY(B1)",
    ] {
        check_cached(&[(formula, number(777.0))]);
        let value = workbook().evaluate_formula(SHEET, formula).unwrap();
        assert_eq!(value, error("#NAME?"), "{formula}");
    }
}
