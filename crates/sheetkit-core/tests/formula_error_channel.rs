//! Failures that Excel shows in a cell are error values that other functions
//! can inspect; resource limits and circular references abort the evaluation.
//! Also covers the number conversions, comparisons, and result reuse of the
//! evaluator.

use std::io::Read;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;

const SHEET: &str = "Sheet1";

fn error(code: &str) -> CellValue {
    CellValue::Error(code.to_string())
}

fn text(value: &str) -> CellValue {
    CellValue::String(value.to_string())
}

fn number(value: f64) -> CellValue {
    CellValue::Number(value)
}

fn set(wb: &mut Workbook, cell: &str, value: impl Into<CellValue>) {
    wb.set_cell_value(SHEET, cell, value).unwrap();
}

fn formula(wb: &mut Workbook, cell: &str, text: &str) {
    wb.set_cell_formula(SHEET, cell, text).unwrap();
}

/// The same workbook opened as untrusted, so it has the default limits.
fn untrusted(wb: &Workbook) -> Workbook {
    Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap()
}

/// The result that calculate_all stored in `cell`.
fn cached(wb: &Workbook, cell: &str) -> CellValue {
    match wb.get_cell_value(SHEET, cell).unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => *result,
        value => panic!("{cell} should hold a calculated formula, got {value:?}"),
    }
}

/// Checks each formula through `evaluate_formula`, and as the stored result of
/// `calculate_all`, against one expected value.
fn check(mut wb: Workbook, cases: &[(&str, CellValue)]) {
    let mut failures = Vec::new();
    for (row, (formula_text, expected)) in cases.iter().enumerate() {
        let actual = wb.evaluate_formula(SHEET, formula_text);
        if !matches!(&actual, Ok(value) if value == expected) {
            failures.push(format!("{formula_text}: {actual:?}, not {expected:?}"));
        }
        formula(&mut wb, &format!("Z{}", row + 1), formula_text);
    }
    wb.calculate_all().unwrap();
    for (row, (formula_text, expected)) in cases.iter().enumerate() {
        let actual = cached(&wb, &format!("Z{}", row + 1));
        if actual != *expected {
            failures.push(format!("{formula_text} stored {actual:?}"));
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

fn is_resource_limit(result: &Result<CellValue>) -> bool {
    matches!(result, Err(Error::ResourceLimitExceeded(_)))
}

/// E1 and E3 hold #N/A and #DIV/0!, E2 a number.
fn workbook_with_errors() -> Workbook {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", 1.0);
    set(&mut wb, "A2", 2.0);
    set(&mut wb, "B1", "one");
    set(&mut wb, "B2", "two");
    set(&mut wb, "E1", error("#N/A"));
    set(&mut wb, "E2", 3.0);
    set(&mut wb, "E3", error("#DIV/0!"));
    wb
}

#[test]
fn functions_that_inspect_errors_see_failures_of_their_arguments() {
    check(
        workbook_with_errors(),
        &[
            ("IF(ISERROR(SUM(E1:E2)),\"err\",\"ok\")", text("err")),
            ("ISERROR(\"a\"+1)", CellValue::Bool(true)),
            ("ISERROR(-\"a\")", CellValue::Bool(true)),
            ("ISNA(SUM(E1:E2))", CellValue::Bool(true)),
            ("ISERR(SUM(E1:E2))", CellValue::Bool(false)),
            ("ERROR.TYPE(SUM(E1:E2))", number(7.0)),
            ("ERROR.TYPE(\"a\"+1)", number(3.0)),
            ("ERROR.TYPE(NOSUCH(1))", number(5.0)),
            ("ISERROR(ABS(1,2))", CellValue::Bool(true)),
            ("TYPE(SUM(E1:E2))", number(16.0)),
            ("ISNUMBER(\"a\"+1)", CellValue::Bool(false)),
            ("COUNT(\"a\"+1,1)", number(1.0)),
            ("COUNTA(\"a\"+1,1)", number(2.0)),
            ("IFERROR(\"a\"+1,\"bad\")", text("bad")),
            ("IFERROR(NOSUCH(1),\"bad\")", text("bad")),
            ("IFNA(SUM(E1:E2),\"missing\")", text("missing")),
            ("IFNA(1/0,\"missing\")", error("#DIV/0!")),
            ("COUNTIF(E1:E3,NA())", number(1.0)),
        ],
    );
}

#[test]
fn the_first_error_argument_is_the_result_of_other_functions() {
    check(
        workbook_with_errors(),
        &[
            ("SUM(E1:E2)", error("#N/A")),
            ("SUM(E2:E3,E1)", error("#DIV/0!")),
            ("LEFT(\"abc\",1/0)", error("#DIV/0!")),
            ("TEXT(NA(),\"0\")", error("#N/A")),
            ("TEXT(1,NA())", error("#N/A")),
            ("ROUND(E1,E3)", error("#N/A")),
            ("YEAR(E1)", error("#N/A")),
            ("DELTA(1,E3)", error("#DIV/0!")),
            ("VLOOKUP(E1,A1:B2,2,FALSE)", error("#N/A")),
            ("IF(E3,1,2)", error("#DIV/0!")),
            ("AND(FALSE,1/0)", error("#DIV/0!")),
            ("OR(TRUE,1/0)", error("#DIV/0!")),
            ("LARGE(E1:E3,1)", error("#N/A")),
            ("SMALL(E2:E3,1)", error("#DIV/0!")),
            ("RANK(3,E2:E3)", error("#DIV/0!")),
            ("IMSUM(E1:E2)", error("#N/A")),
            ("NOSUCH(1)", error("#NAME?")),
            ("ABS(1,2)", error("#VALUE!")),
            ("1+NOSUCH(1)", error("#NAME?")),
        ],
    );
}

#[test]
fn arguments_that_are_not_evaluated_do_not_count() {
    check(
        workbook_with_errors(),
        &[
            ("IF(TRUE,1,1/0)", number(1.0)),
            ("IF(FALSE,1/0,2)", number(2.0)),
            ("IFS(TRUE,1,1/0,2)", number(1.0)),
            ("CHOOSE(2,1/0,\"b\",NA())", text("b")),
            ("SWITCH(1,1,\"a\",1/0,\"b\")", text("a")),
            ("IFERROR(1,1/0)", number(1.0)),
            ("ROWS(E1:E3)", number(3.0)),
        ],
    );
}

#[test]
fn an_error_in_a_range_stays_there_unless_the_function_aggregates_it() {
    let mut wb = workbook_with_errors();
    // The errors come from formulas that are evaluated during the range read.
    formula(&mut wb, "F1", "1/0");
    formula(&mut wb, "F2", "A2*10");
    check(
        wb,
        &[
            ("INDEX(F1:F2,2)", number(20.0)),
            ("MATCH(20,F1:F2,0)", number(2.0)),
            ("COUNT(F1:F2)", number(1.0)),
            ("COUNTIF(F1:F2,\">1\")", number(1.0)),
            ("INDEX(F1:F2,1)", error("#DIV/0!")),
        ],
    );
}

#[test]
fn limits_and_cycles_abort_instead_of_reaching_iferror() {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", 1.0);
    set(&mut wb, "A2", 2.0);
    set(&mut wb, "A3", 3.0);
    let mut wb = untrusted(&wb);
    // The limit is below what the read of a large range costs.
    let limits = FormulaLimits {
        per_formula_read_bytes: 1_000,
        ..FormulaLimits::secure_default()
    };
    for formula_text in [
        "IFERROR(SUM(A:I),0)",
        "IFERROR(VLOOKUP(2,A:I,1,FALSE),\"missing\")",
        "IFNA(SUM(A:I),0)",
        "ISERROR(SUM(A:I))",
        "AGGREGATE(9,6,A:I)",
        "IFERROR(INDEX(A1:I100*1,1,1),0)",
    ] {
        let result = wb.evaluate_formula_with_limits(SHEET, formula_text, limits);
        assert!(is_resource_limit(&result), "{formula_text}: {result:?}");
    }
    // The default limits of an opened file: 1 GiB of texts, and the elements of an
    // array.
    for formula_text in [
        "IFERROR(SUM(MAP(SEQUENCE(33000),LAMBDA(n,--ISTEXT(REPT(\"x\",32767))))),0)",
        "IFERROR(SUM(SEQUENCE(5000,1000)),0)",
    ] {
        let result = wb.evaluate_formula(SHEET, formula_text);
        assert!(is_resource_limit(&result), "{formula_text}: {result:?}");
    }
    formula(&mut wb, "K1", "IFERROR(SUM(A:I),0)");
    assert!(matches!(
        wb.calculate_all_with_limits(limits),
        Err(Error::ResourceLimitExceeded(_))
    ));

    formula(&mut wb, "L1", "L2");
    formula(&mut wb, "L2", "L1");
    assert!(matches!(
        wb.evaluate_formula(SHEET, "IFERROR(L1,0)"),
        Err(Error::CircularReference { .. })
    ));
}

#[test]
fn a_reference_outside_the_grid_does_not_abort_other_formulas() {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", 1.0);
    formula(&mut wb, "B1", "A1*Rate1");
    formula(&mut wb, "B2", "SUM(A1:Rate1)");
    formula(&mut wb, "B3", "A1+1");
    wb.calculate_all().unwrap();
    assert_eq!(cached(&wb, "B3"), number(2.0));
    assert!(matches!(
        wb.evaluate_formula(SHEET, "IFERROR(A1*Rate1,\"no name\")"),
        Ok(CellValue::String(_))
    ));
}

#[test]
fn stored_function_prefixes_are_ignored() {
    check(
        workbook_with_errors(),
        &[
            ("_xlfn.IFS(A1=2,\"no\",A1=1,\"yes\")", text("yes")),
            ("_xlfn.CONCAT(A1:B2)", text("1one2two")),
            ("_xlfn.IFNA(E1,5)", number(5.0)),
            ("_xlfn._xlws.SWITCH(A2,2,\"two\")", text("two")),
            ("_xlws.XOR(TRUE,FALSE)", CellValue::Bool(true)),
            ("_XLFN.XOR(TRUE,TRUE)", CellValue::Bool(false)),
            ("_xlfn.NOSUCH(1)", error("#NAME?")),
        ],
    );
}

#[test]
fn results_that_are_not_finite_are_num_errors() {
    check(
        workbook_with_errors(),
        &[
            ("EXP(1000)", error("#NUM!")),
            ("PMT(0.05,0,1000)", error("#NUM!")),
            ("PRODUCT(1E200,1E200)", error("#NUM!")),
            ("FV(1,2000,-1)", error("#NUM!")),
            ("SUM(9E307,9E307)", error("#NUM!")),
            ("VALUE(\"nan\")", error("#VALUE!")),
            ("VALUE(\"-Inf\")", error("#VALUE!")),
            ("\"infinity\"+1", error("#VALUE!")),
            ("\"NaN\"*1", error("#VALUE!")),
            ("SUM(\"inf\")", error("#VALUE!")),
            ("COUNTIF(B1:B2,\"nan\")", number(0.0)),
        ],
    );
}

#[test]
fn a_non_finite_result_is_saved_as_an_error_cell() {
    let mut wb = Workbook::new();
    formula(&mut wb, "A1", "EXP(1000)");
    wb.calculate_all().unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    let start = xml.find("<c r=\"A1\"").unwrap();
    let cell = &xml[start..start + xml[start..].find("</c>").unwrap()];
    assert!(cell.contains("t=\"e\""), "{cell}");
    assert!(cell.contains("<v>#NUM!</v>"), "{cell}");
    assert_eq!(
        cached(&Workbook::open_from_buffer(&bytes).unwrap(), "A1"),
        error("#NUM!")
    );
}

#[test]
fn numbers_become_text_with_15_significant_digits() {
    let mut wb = workbook_with_errors();
    set(&mut wb, "G1", CellValue::Date(45_292.1 + 0.2));
    check(
        wb,
        &[
            ("1E20&\"\"", text("1E+20")),
            ("1E16&\"\"", text("10000000000000000")),
            ("-1E15&\"\"", text("-1000000000000000")),
            ("999999999999999&\"\"", text("999999999999999")),
            ("0.1+0.2&\"\"", text("0.3")),
            ("(1/3)&\"\"", text("0.333333333333333")),
            ("1E-10&\"\"", text("0.0000000001")),
            ("0.00001&\"\"", text("0.00001")),
            ("CONCATENATE(-1.5,\"/\",3)", text("-1.5/3")),
            ("LEN(0.1+0.2)", number(3.0)),
            ("G1&\"\"", text("45292.3")),
        ],
    );
}

#[test]
fn comparisons_use_15_digits_and_unicode_case() {
    let mut wb = workbook_with_errors();
    set(&mut wb, "H1", "\u{c9}t\u{e9}");
    formula(&mut wb, "H2", "0.1+0.2");
    check(
        wb,
        &[
            ("0.1+0.2=0.3", CellValue::Bool(true)),
            ("0.1+0.2<>0.3", CellValue::Bool(false)),
            ("0.1+0.2>0.3", CellValue::Bool(false)),
            ("0.1+0.2<=0.3", CellValue::Bool(true)),
            ("0.30000000000001=0.3", CellValue::Bool(false)),
            ("1E-20=0", CellValue::Bool(false)),
            ("\"\u{c9}\"=\"\u{e9}\"", CellValue::Bool(true)),
            ("\"\u{c9}\"<\"\u{ea}\"", CellValue::Bool(true)),
            ("H1=\"\u{e9}T\u{c9}\"", CellValue::Bool(true)),
            ("MATCH(\"\u{e9}t\u{e9}\",H1:H1,0)", number(1.0)),
            ("MATCH(0.3,H2:H2,0)", error("#N/A")),
            ("COUNTIF(H2:H2,0.3)", number(1.0)),
            ("COUNTIF(H2:H2,\">0.3\")", number(0.0)),
            ("COUNTIF(A1:A2,\"<1E-17\")", number(0.0)),
            ("SWITCH(0.1+0.2,0.3,\"y\",\"n\")", text("y")),
        ],
    );
}

#[test]
fn zero_powers_give_excel_errors() {
    check(
        workbook_with_errors(),
        &[
            ("0^0", error("#NUM!")),
            ("0^-1", error("#DIV/0!")),
            ("POWER(0,0)", error("#NUM!")),
            ("POWER(0,-2)", error("#DIV/0!")),
            ("0^2", number(0.0)),
            ("2^-1", number(0.5)),
        ],
    );
}

#[test]
fn a_formula_read_twice_is_evaluated_once() {
    // Without reuse, A60 takes about 2^41 evaluations.
    let mut wb = Workbook::new();
    set(&mut wb, "A1", 1.0);
    set(&mut wb, "A2", 1.0);
    for row in 3..=60 {
        formula(
            &mut wb,
            &format!("A{row}"),
            &format!("A{}+A{}", row - 1, row - 2),
        );
    }
    let wb = untrusted(&wb);
    assert_eq!(
        wb.evaluate_formula(SHEET, "A60").unwrap(),
        number(1_548_008_755_920.0)
    );
}

#[test]
fn results_kept_for_reuse_are_charged_to_the_read_window() {
    let mut wb = Workbook::new();
    for row in 1..=100 {
        formula(&mut wb, &format!("A{row}"), "1");
    }
    // The range, reading its formulas, and the kept results take 100 value
    // slots each, and the formula text 100 bytes.
    let slot = std::mem::size_of::<CellValue>() as u64;
    let evaluate = |slots: u64| {
        let limits = FormulaLimits {
            per_formula_read_bytes: slots * slot,
            ..FormulaLimits::secure_default()
        };
        wb.evaluate_formula_with_limits(SHEET, "SUM(A1:A100)", limits)
    };
    assert_eq!(evaluate(310).unwrap(), number(100.0));
    let error = evaluate(290).unwrap_err();
    assert_eq!(
        error.resource_metadata().unwrap().dimension_code(),
        "retained_bytes"
    );
}

/// B1 = A1 and Bn = B(n-1) + An over `rows` rows of ones.
fn running_total(rows: u32) -> Workbook {
    let mut wb = Workbook::new();
    formula(&mut wb, "B1", "A1");
    for row in 1..=rows {
        set(&mut wb, &format!("A{row}"), 1.0);
        if row > 1 {
            formula(&mut wb, &format!("B{row}"), &format!("B{}+A{row}", row - 1));
        }
    }
    wb
}

#[test]
fn a_dependency_chain_may_be_longer_than_the_nesting_limit() {
    let mut wb = untrusted(&running_total(600));
    assert_eq!(wb.evaluate_formula(SHEET, "B600").unwrap(), number(600.0));
    wb.calculate_all().unwrap();
    assert_eq!(wb.evaluate_formula(SHEET, "B600").unwrap(), number(600.0));

    // Far beyond the limit, inside nested calls, and read twice.
    let wb = untrusted(&running_total(5_000));
    assert_eq!(
        wb.evaluate_formula(SHEET, "IF(ISERROR(MAX(B4999:B5000)),0,SUM(1,B5000)+B2500)")
            .unwrap(),
        number(7_501.0)
    );
}

#[test]
fn a_range_over_long_chains_is_read_once() {
    // Each of BZ1:BZ20 ends a chain of 77 formulas along its row.
    let mut wb = Workbook::new();
    for row in 1..=20 {
        set(&mut wb, &format!("A{row}"), 1.0);
        for col in 2..=78 {
            let name = |col| sheetkit_core::utils::cell_ref::column_number_to_name(col).unwrap();
            formula(
                &mut wb,
                &format!("{}{row}", name(col)),
                &format!("{}{row}+1", name(col - 1)),
            );
        }
    }
    let limits = FormulaLimits {
        operation_range_cells: 20,
        ..FormulaLimits::secure_default()
    };
    formula(&mut wb, "A30", "SUM(BZ1:BZ20)");
    assert_eq!(
        wb.evaluate_formula_with_limits(SHEET, "A30*2", limits)
            .unwrap(),
        number(20.0 * 78.0 * 2.0)
    );
}

#[test]
fn a_cycle_longer_than_the_nesting_limit_is_reported() {
    let mut wb = running_total(2_000);
    formula(&mut wb, "B1", "B2000");
    for formula_text in ["B2000", "IFERROR(B700,0)"] {
        assert!(matches!(
            wb.evaluate_formula(SHEET, formula_text),
            Err(Error::CircularReference { .. })
        ));
    }
}

#[test]
fn one_formula_deeper_than_the_nesting_limit_still_fails() {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", 1.0);
    // 1,100 chained operators in one formula, read through another cell.
    let deep = format!("A1{}", "+A1".repeat(1_100));
    formula(&mut wb, "C1", &deep);
    let result = wb.evaluate_formula(SHEET, "C1");
    assert!(is_resource_limit(&result), "{result:?}");
}
