//! Results of lookup, criteria, logical, text and date functions that follow
//! Excel's rules for wildcards, reference shapes, error cells and optional
//! arguments.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;
use support::package::part_text;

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
    for (row, (formula, expected)) in cases.iter().enumerate() {
        let actual = wb.evaluate_formula(SHEET, formula);
        if !matches!(&actual, Ok(value) if value == expected) {
            failures.push(format!("{formula}: {actual:?}, not {expected:?}"));
        }
        wb.set_cell_formula(SHEET, &format!("Z{}", row + 1), formula)
            .unwrap();
    }
    wb.calculate_all().unwrap();
    for (row, (formula, expected)) in cases.iter().enumerate() {
        let actual = cached(&wb, &format!("Z{}", row + 1));
        if actual != *expected {
            failures.push(format!("{formula} stored {actual:?}"));
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

/// A1:A5 = 1..5, B1:B5 = 10..50, text in C, #N/A and 7 in E1:E2, a line break
/// in F1, headers in H1:J1, and three dates in K1:K3.
fn data() -> Workbook {
    let mut wb = Workbook::new();
    for row in 1..=5 {
        set(&mut wb, &format!("A{row}"), f64::from(row));
        set(&mut wb, &format!("B{row}"), f64::from(row) * 10.0);
    }
    for (row, value) in ["apple", "banana", "NaN", "inf", "what?", "a*b"]
        .iter()
        .enumerate()
    {
        set(&mut wb, &format!("C{}", row + 1), *value);
        set(&mut wb, &format!("D{}", row + 1), row as f64 + 1.0);
    }
    set(&mut wb, "E1", error("#N/A"));
    set(&mut wb, "E2", 7.0);
    set(&mut wb, "F1", " a \n  b\t ");
    for (cell, value) in [("H1", "Name"), ("I1", "Qty"), ("J1", "Price")] {
        set(&mut wb, cell, value);
    }
    for (row, serial) in [45_292.0, 45_323.0, 45_352.0].into_iter().enumerate() {
        set(&mut wb, &format!("K{}", row + 1), CellValue::Date(serial));
    }
    wb
}

#[test]
fn index_counts_along_a_row_vector_and_selects_whole_rows_and_columns() {
    let mut wb = data();
    set(&mut wb, "B7", "note");
    set(&mut wb, "B8", true);
    set(&mut wb, "B9", 6.0);
    check(
        wb,
        &[
            ("INDEX(H1:J1,2)", text("Qty")),
            ("INDEX(H1:J1,MATCH(\"Price\",H1:J1,0))", text("Price")),
            ("INDEX(H1:J1,4)", error("#REF!")),
            ("INDEX(A1:A5,2)", number(2.0)),
            ("INDEX(A1:B5,3,2)", number(30.0)),
            ("INDEX(A1:B5,-1,2)", error("#VALUE!")),
            ("INDEX(A1:B5,1,-1)", error("#VALUE!")),
            ("INDEX(A1:B5,9,-1)", error("#VALUE!")),
            ("INDEX(A1:A5,-1)", error("#VALUE!")),
            ("INDEX(H1:J1,-1)", error("#VALUE!")),
            ("SUM(INDEX(A1:B5,0,-1))", error("#VALUE!")),
            ("SUM(INDEX(A1:A5,-0.5))", error("#VALUE!")),
            ("INDEX(A1:A5,6)", error("#REF!")),
            ("SUM(INDEX(A1:B5,0,2))", number(150.0)),
            ("SUM(INDEX(A1:B5,2,0))", number(22.0)),
            ("SUM(INDEX(A1:B5,2,))", number(22.0)),
            ("SUM(INDEX(A1:B5,0,0))", number(165.0)),
            ("SUM(INDEX(A1:A5,0))", number(15.0)),
            ("SUM(_xlfn.INDEX(A1:B5,0,2))", number(150.0)),
            ("ROW(_xlfn._xlws.index(A1:B5,4,1))", number(4.0)),
            ("SUM(index(INDEX(A1:B5,0,2),3))", number(30.0)),
            ("SUM(INDEX(INDEX(A1:B5,0,2),0,1),1)", number(151.0)),
            // Cells reached through INDEX are references, not typed values.
            ("SUM(INDEX(A1:B9,0,2))", number(156.0)),
            ("SUM(INDEX(A1:B9,7,2),1)", number(1.0)),
            ("SUM(INDEX(A1:B9,8,2),1)", number(1.0)),
            ("COUNT(INDEX(A1:B9,0,2))", number(6.0)),
            ("COUNT(INDEX(A1:B9,8,2))", number(0.0)),
            ("COUNTA(INDEX(A1:B9,0,2))", number(8.0)),
            ("AVERAGE(INDEX(A1:B5,0,2))", number(30.0)),
            ("MAX(INDEX(A1:B9,0,2))", number(50.0)),
            ("MIN(INDEX(A1:B9,0,2))", number(6.0)),
            ("PRODUCT(INDEX(A1:B5,2,0))", number(40.0)),
            ("MEDIAN(INDEX(A1:B5,0,1))", number(3.0)),
            ("LARGE(INDEX(A1:B5,0,2),2)", number(40.0)),
            ("AND(INDEX(A1:B9,0,2))", CellValue::Bool(true)),
            ("CONCAT(INDEX(A1:B5,2,0))", text("220")),
            ("COUNTIF(INDEX(A1:B5,0,2),\">20\")", number(3.0)),
            (
                "SUMIF(INDEX(A1:B5,0,1),\">2\",INDEX(A1:B5,0,2))",
                number(120.0),
            ),
            ("COUNTBLANK(INDEX(A1:B9,0,1))", number(4.0)),
            ("MATCH(30,INDEX(A1:B5,0,2),0)", number(3.0)),
            ("VLOOKUP(3,INDEX(A1:B5,0,0),2,FALSE)", number(30.0)),
            ("ROWS(INDEX(A1:B5,0,2))", number(5.0)),
            ("COLUMNS(INDEX(A1:B5,2,0))", number(2.0)),
            ("ROW(INDEX(A1:B5,4,1))", number(4.0)),
            ("COLUMN(INDEX(A1:B5,4,2))", number(2.0)),
        ],
    );
}

#[test]
fn index_ranges_reach_the_financial_functions() {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", "year");
    set(&mut wb, "B1", "flow");
    for (row, flow) in [-100.0, 60.0, 60.0].into_iter().enumerate() {
        // XNPV does not take serial 0 as a date.
        set(&mut wb, &format!("A{}", row + 2), row as f64 + 1.0);
        set(&mut wb, &format!("B{}", row + 2), flow);
    }
    for (selected, literal) in [
        ("NPV(0.1,INDEX(A1:B4,0,2))", "NPV(0.1,B1:B4)"),
        ("IRR(INDEX(A1:B4,0,2))", "IRR(B1:B4)"),
        (
            "XNPV(0.1,INDEX(A2:B4,0,2),INDEX(A2:B4,0,1))",
            "XNPV(0.1,B2:B4,A2:A4)",
        ),
    ] {
        let expected = wb.evaluate_formula(SHEET, literal).unwrap();
        assert!(matches!(expected, CellValue::Number(_)), "{literal}");
        assert_eq!(
            wb.evaluate_formula(SHEET, selected).unwrap(),
            expected,
            "{selected}"
        );
    }
}

#[test]
fn index_errors_and_error_cells_propagate_through_ranges() {
    check(
        data(),
        &[
            ("SUM(INDEX(A1:B5,6,1))", error("#REF!")),
            ("SUM(INDEX(A1:B5,0,3))", error("#REF!")),
            ("COUNTIF(INDEX(A1:B5,9,9),\">0\")", error("#REF!")),
            ("SUMIF(A1:A5,\">0\",INDEX(A1:B5,9,9))", error("#REF!")),
            ("COUNT(INDEX(A1:B5,6,1),1)", number(1.0)),
            ("MATCH(1,INDEX(A1:B5,0,3),0)", error("#REF!")),
            ("ROWS(INDEX(A1:B5,0,3))", error("#REF!")),
            ("SUM(INDEX(D1:E2,0,2))", error("#N/A")),
            ("SUM(INDEX(D1:E2,0,1))", number(3.0)),
            ("SUM(INDEX(A1:B5,1/0,1))", error("#DIV/0!")),
            ("SUM(INDEX(A1:B5,\"x\",1))", error("#VALUE!")),
            ("IFERROR(SUM(INDEX(A1:B5,0,3)),-1)", number(-1.0)),
        ],
    );
}

#[test]
fn index_of_several_cells_as_a_value_picks_the_cell_of_the_formula() {
    let mut wb = data();
    assert_eq!(
        wb.evaluate_formula(SHEET, "INDEX(A1:B5,0,2)").unwrap(),
        number(10.0)
    );
    wb.set_cell_formula(SHEET, "M3", "INDEX(A1:B5,0,2)")
        .unwrap();
    wb.set_cell_formula(SHEET, "M9", "INDEX(A1:B5,0,2)")
        .unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(cached(&wb, "M3"), number(30.0));
    assert_eq!(cached(&wb, "M9"), error("#VALUE!"));
}

#[test]
fn index_ranges_are_charged_once_like_a_literal_range() {
    let wb = data();
    let evaluate = |formula: &str, limits: FormulaLimits| -> Result<CellValue> {
        wb.evaluate_formula_with_limits(SHEET, formula, limits)
    };
    let cells = |operation_range_cells| FormulaLimits {
        operation_range_cells,
        ..FormulaLimits::secure_default()
    };
    for formula in ["SUM(B1:B5)", "SUM(INDEX(A1:B5,0,2))"] {
        assert_eq!(evaluate(formula, cells(5)).unwrap(), number(150.0));
        assert!(matches!(
            evaluate(formula, cells(4)),
            Err(Error::ResourceLimitExceeded(_))
        ));
    }
    // One step each for SUM, INDEX, and the row and column numbers.
    let steps = |operation_evaluation_steps| FormulaLimits {
        operation_evaluation_steps,
        ..FormulaLimits::secure_default()
    };
    assert_eq!(
        evaluate("SUM(INDEX(A1:B5,0,2))", steps(4)).unwrap(),
        number(150.0)
    );
    assert!(evaluate("SUM(INDEX(A1:B5,0,2))", steps(3)).is_err());
}

#[test]
fn formulas_that_index_or_a_sum_range_selects_are_calculated_first() {
    let mut wb = Workbook::new();
    for (cell, formula) in [
        ("A1", "SUM(INDEX(M1:N3,0,P1))"),
        ("A2", "SUM(INDEX(M1:N3,P2,0))"),
        // The criteria select N1:N3, of which only N1 is written here.
        ("A3", "SUMIF(M1:M3,\">1\",N1)"),
        ("M1", "M2-1"),
        ("M2", "M3-1"),
        ("M3", "1+2"),
        ("N1", "N2*2"),
        ("N2", "N3*2"),
        ("N3", "M3+2"),
        ("P1", "P2-1"),
        ("P2", "1+2"),
    ] {
        wb.set_cell_formula(SHEET, cell, formula).unwrap();
    }
    wb.calculate_all().unwrap();
    assert_eq!(cached(&wb, "A1"), number(35.0));
    assert_eq!(cached(&wb, "A2"), number(8.0));
    assert_eq!(cached(&wb, "A3"), number(15.0));

    // A cycle through the selected cells is still one.
    wb.set_cell_formula(SHEET, "N2", "SUM(INDEX(M1:N3,0,2))")
        .unwrap();
    for formula in ["N2", "SUM(INDEX(M1:N3,0,2))"] {
        assert!(matches!(
            wb.evaluate_formula(SHEET, formula),
            Err(Error::CircularReference { .. })
        ));
    }
    assert!(matches!(
        wb.calculate_all(),
        Err(Error::CircularReference { .. })
    ));
}

#[test]
fn exact_lookups_of_text_honour_wildcards() {
    let mut wb = data();
    set(&mut wb, "L1", 5.0);
    set(&mut wb, "L2", error("#N/A"));
    set(&mut wb, "L3", "5");
    check(
        wb,
        &[
            ("MATCH(\"ban*\",C1:C2,0)", number(2.0)),
            ("MATCH(\"BAN?NA\",C1:C6,0)", number(2.0)),
            ("VLOOKUP(\"app*\",C1:C2,1,FALSE)", text("apple")),
            ("VLOOKUP(\"*n*\",C1:D6,2,FALSE)", number(2.0)),
            ("HLOOKUP(\"P*\",H1:J1,1,FALSE)", text("Price")),
            ("MATCH(\"wha~?\",C1:C6,0)", error("#N/A")),
            ("MATCH(\"what~?\",C1:C6,0)", number(5.0)),
            ("MATCH(\"a~*b\",C1:C6,0)", number(6.0)),
            ("MATCH(\"~*\",C1:C6,0)", error("#N/A")),
            // Only text cells match a pattern.
            ("MATCH(\"*\",L1:L3,0)", number(3.0)),
            ("MATCH(\"?\",A1:A5,0)", error("#N/A")),
            // Approximate lookups compare the characters as they are.
            ("MATCH(\"ban*\",C1:C2,1)", number(1.0)),
            ("MATCH(3,A1:A5,0)", number(3.0)),
        ],
    );
}

#[test]
fn wildcard_lookups_charge_match_work() {
    let limits = FormulaLimits {
        operation_match_work: 10,
        ..FormulaLimits::secure_default()
    };
    assert!(matches!(
        data().evaluate_formula_with_limits(SHEET, "MATCH(\"z*\",C1:C6,0)", limits),
        Err(Error::ResourceLimitExceeded(_))
    ));
}

#[test]
fn sum_and_average_ranges_take_the_shape_of_the_criteria_range() {
    check(
        data(),
        &[
            ("SUMIF(A1:A5,\">2\",B1)", number(120.0)),
            ("SUMIF(A1:A5,\">2\",B1:B2)", number(120.0)),
            ("SUMIF(A1:A2,\">0\",B1:B5)", number(30.0)),
            ("SUMIF(A1:B1,\">0\",A2:A5)", number(22.0)),
            ("AVERAGEIF(A1:A5,\">2\",B1)", number(40.0)),
            // The part below or beside the grid holds nothing.
            ("SUMIF(A:A,\">2\",B2)", number(90.0)),
            ("SUMIF(A1:A5,\">2\",B1048575)", number(0.0)),
            ("SUMIF(A1:D1,\">0\",XFC1)", number(0.0)),
            ("SUMIF(A1:D2,\">0\",XFC1)", error("#REF!")),
        ],
    );
}

#[test]
fn error_cells_reach_conditional_sums_only_when_they_match() {
    check(
        data(),
        &[
            ("SUMIF(A1:A2,\">0\",E1:E2)", error("#N/A")),
            ("SUMIF(A1:A2,\">1\",E1:E2)", number(7.0)),
            ("AVERAGEIF(A1:A2,\">0\",E1:E2)", error("#N/A")),
            ("AVERAGEIF(A1:A2,\">1\",E1:E2)", number(7.0)),
            ("SUMIFS(E1:E2,A1:A2,\">0\")", error("#N/A")),
            ("SUMIFS(E1:E2,A1:A2,\">0\",B1:B2,20)", number(7.0)),
            ("AVERAGEIFS(E1:E2,A1:A2,\">0\")", error("#N/A")),
            ("AVERAGEIFS(E1:E2,A1:A2,2)", number(7.0)),
            // An error cell matches no comparison and no wildcard.
            ("SUMIF(E1:E2,\">0\",E1:E2)", number(7.0)),
            ("SUMIF(E1:E2,\"<10\")", number(7.0)),
            ("COUNTIF(E1:E2,\"<0\")", number(0.0)),
            ("COUNTIF(E1:E2,\"#*\")", number(0.0)),
            ("COUNTIF(E1:E2,\"#N/A\")", number(1.0)),
            ("SUMIF(E1:E2,\"<>7\")", error("#N/A")),
            ("LARGE(E1:E2,1)", error("#N/A")),
        ],
    );
}

#[test]
fn logical_functions_read_every_argument_and_ignore_text_in_references() {
    let mut wb = data();
    set(&mut wb, "L1", true);
    set(&mut wb, "L2", "TRUE");
    set(&mut wb, "L3", false);
    set(&mut wb, "L5", "x");
    let truth = CellValue::Bool;
    check(
        wb,
        &[
            ("AND(FALSE,1/0)", error("#DIV/0!")),
            ("OR(TRUE,1/0)", error("#DIV/0!")),
            ("AND(FALSE,E1)", error("#N/A")),
            ("AND(FALSE,\"x\")", truth(false)),
            ("OR(TRUE,\"x\")", truth(true)),
            ("OR(TRUE,\"x\",1/0)", error("#DIV/0!")),
            ("OR(TRUE,E1:E2)", error("#N/A")),
            ("AND(L1:L2)", truth(true)),
            ("AND(L1:L5)", truth(false)),
            ("AND(L1,L5)", truth(true)),
            ("OR(L3:L5)", truth(false)),
            ("OR(L3,L2)", truth(false)),
            ("XOR(L1:L5)", truth(true)),
            ("XOR(L1:L5,L1)", truth(false)),
            ("AND(L4:L5)", error("#VALUE!")),
            ("OR(L5)", error("#VALUE!")),
            ("XOR(L2)", error("#VALUE!")),
            // Text given directly counts when it spells a logical value.
            ("AND(\"TRUE\",L1)", truth(true)),
            ("OR(\"false\",L3)", truth(false)),
        ],
    );
}

#[test]
fn criteria_read_dates_and_the_words_nan_and_inf() {
    check(
        data(),
        &[
            ("COUNTIF(K1:K3,\">=2/1/2024\")", number(2.0)),
            ("COUNTIF(K1:K3,\"<2024-02-01\")", number(1.0)),
            ("COUNTIF(K1:K3,\"2/1/2024\")", number(1.0)),
            ("COUNTIF(K1:K3,\"<>2/1/2024\")", number(2.0)),
            ("SUMIF(K1:K3,\">2/1/2024\",A1:A3)", number(3.0)),
            ("COUNTIF(C1:C4,\"NaN\")", number(1.0)),
            ("COUNTIF(C1:C4,\"inf\")", number(1.0)),
        ],
    );
}

#[test]
fn switch_matches_dates() {
    check(
        data(),
        &[
            (
                "SWITCH(DATE(2024,1,1),DATE(2024,1,1),\"y\",\"n\")",
                text("y"),
            ),
            ("SWITCH(K1,DATE(2024,1,1),\"y\",\"n\")", text("y")),
        ],
    );
}

#[test]
fn trim_removes_spaces_and_text_formats_text_and_logical_values() {
    check(
        data(),
        &[
            ("TRIM(F1)", text("a \n b\t")),
            ("TRIM(\"  a   b \")", text("a b")),
            ("TRIM(\"\u{a0}a\u{a0}\")", text("\u{a0}a\u{a0}")),
            ("TEXT(\"abc\",\"0\")", text("abc")),
            ("TEXT(\"abc\",\"@\")", text("abc")),
            ("TEXT(C1,\"yyyy\")", text("apple")),
            ("TEXT(\"12\",\"0.0\")", text("12.0")),
            ("TEXT(1/0,\"0\")", error("#DIV/0!")),
            (
                "TEXT(\"abc\",\"0;-0;0;\"\"<\"\"@\"\">\"\"\")",
                text("<abc>"),
            ),
            ("TEXT(\"12\",\"0;-0;0;\"\"<\"\"@\"\">\"\"\")", text("12")),
            ("TEXT(E1,\"@\")", error("#N/A")),
            ("TEXT(TRUE,\"0\")", text("TRUE")),
            ("TEXT(FALSE,\"0.00\")", text("FALSE")),
            ("TEXT(1=1,\"@\")", text("TRUE")),
            ("TEXT(ZZ1,\"0.0\")", text("0.0")),
        ],
    );
}

#[test]
fn log_tells_a_base_of_one_from_an_invalid_base() {
    check(
        data(),
        &[
            ("LOG(2,1)", error("#DIV/0!")),
            ("LOG(1,1)", error("#DIV/0!")),
            ("LOG(2,TRUE)", error("#DIV/0!")),
            ("LOG(2,0)", error("#NUM!")),
            ("LOG(2,-2)", error("#NUM!")),
            ("LOG(-2,1)", error("#NUM!")),
            ("LOG(0,1)", error("#NUM!")),
        ],
    );
}

#[test]
fn weekday_and_weeknum_accept_every_return_type() {
    check(
        data(),
        &[
            // 45292 is Monday, 2024-01-01.
            ("WEEKDAY(45292,11)", number(1.0)),
            ("WEEKDAY(45292,12)", number(7.0)),
            ("WEEKDAY(45292,13)", number(6.0)),
            ("WEEKDAY(45292,14)", number(5.0)),
            ("WEEKDAY(45292,15)", number(4.0)),
            ("WEEKDAY(45292,16)", number(3.0)),
            ("WEEKDAY(45292,17)", number(2.0)),
            ("WEEKDAY(45292,18)", error("#NUM!")),
            ("WEEKDAY(45292,10)", error("#NUM!")),
            ("WEEKNUM(45298,11)", number(1.0)),
            ("WEEKNUM(45298,17)", number(2.0)),
            ("WEEKNUM(45293,12)", number(2.0)),
            ("WEEKNUM(45292,12)", number(1.0)),
            ("WEEKNUM(45292,21)", number(1.0)),
            ("WEEKNUM(DATE(2023,1,1),21)", number(52.0)),
            ("WEEKNUM(DATE(2024,12,30),21)", number(1.0)),
            ("WEEKNUM(DATE(2021,1,3),21)", number(53.0)),
            ("WEEKNUM(45292,22)", error("#NUM!")),
            ("WEEKNUM(45292,-2147483648)", error("#NUM!")),
            // The words are text, not numbers.
            ("EDATE(\"nan\",1)", error("#VALUE!")),
            ("WORKDAY(\"inf\",1)", error("#VALUE!")),
        ],
    );
}

#[test]
fn address_quotes_sheet_names_and_rejects_cells_outside_the_grid() {
    check(
        data(),
        &[
            ("ADDRESS(1,1,1,TRUE,\"My Sheet\")", text("'My Sheet'!$A$1")),
            ("ADDRESS(1,1,4,TRUE,\"it's\")", text("'it''s'!A1")),
            ("ADDRESS(1,1,4,TRUE,\"2024\")", text("'2024'!A1")),
            ("ADDRESS(1,1,4,TRUE,\"AB12\")", text("AB12!A1")),
            ("ADDRESS(1,1,4,TRUE,\"r1c1\")", text("'r1c1'!A1")),
            ("ADDRESS(1,1,4,TRUE,\"Data_1.x\")", text("Data_1.x!A1")),
            (
                "ADDRESS(2,3,1,FALSE,\"[Book1]Sheet1\")",
                text("[Book1]Sheet1!R2C3"),
            ),
            ("ADDRESS(1048576,16384)", text("$XFD$1048576")),
            ("ADDRESS(1,20000)", error("#VALUE!")),
            ("ADDRESS(1,16385,1,FALSE)", error("#VALUE!")),
            ("ADDRESS(2000000,1)", error("#VALUE!")),
        ],
    );
}

#[test]
fn no_formula_gives_negative_zero() {
    let formulas = [
        "SUM(A1:A3)",
        "-SUM(A1:A3)",
        "-0*1",
        "0*-5",
        "ROUND(-0.4,0)",
        "AVERAGE(-0,-0)",
        "IF(TRUE,-0)",
        "IMAGINARY(\"1-0i\")",
        "B3",
    ];
    let mut wb = Workbook::new();
    for (row, formula) in formulas.iter().enumerate() {
        wb.set_cell_formula(SHEET, &format!("B{}", row + 1), formula)
            .unwrap();
    }
    for formula in formulas {
        let value = wb.evaluate_formula(SHEET, formula).unwrap();
        assert!(
            matches!(value, CellValue::Number(n) if n == 0.0 && n.is_sign_positive()),
            "{formula}: {value:?}"
        );
    }
    wb.calculate_all().unwrap();
    let sheet = part_text(&wb.save_to_buffer().unwrap(), "xl/worksheets/sheet1.xml");
    assert_eq!(sheet.matches("<v>0</v>").count(), formulas.len(), "{sheet}");
    assert!(!sheet.contains("<v>-0</v>"), "{sheet}");
}

#[test]
fn a_negative_zero_part_does_not_turn_a_complex_number() {
    check(
        Workbook::new(),
        &[
            ("IMARGUMENT(\"-1-0i\")", number(std::f64::consts::PI)),
            ("IMSQRT(\"-4-0i\")", text("1.22464679914735E-16+2i")),
            ("IMPOWER(\"-4-0i\",0.5)", text("1.22464679914735E-16+2i")),
        ],
    );
}

#[test]
fn row_and_column_default_to_the_cell_of_the_formula() {
    let mut wb = Workbook::new();
    assert_eq!(wb.evaluate_formula(SHEET, "ROW()").unwrap(), number(1.0));
    assert_eq!(wb.evaluate_formula(SHEET, "COLUMN()").unwrap(), number(1.0));
    wb.set_cell_formula(SHEET, "D7", "COLUMN()*100+ROW()")
        .unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(cached(&wb, "D7"), number(407.0));
}

#[test]
fn rank_and_mode_compare_exact_numbers() {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", 0.1 + 0.2);
    set(&mut wb, "A2", 5.0);
    set(&mut wb, "A3", 1e-20);
    set(&mut wb, "A4", 0.3);
    set(&mut wb, "B1", 1e17);
    set(&mut wb, "B2", 2e17);
    set(&mut wb, "C1", 1e-20);
    check(
        wb,
        &[
            ("RANK(0.3,A1:A2)", error("#N/A")),
            ("RANK(0.3,A1:A4)", number(3.0)),
            ("RANK(1E17+16,B1:B2,1)", error("#N/A")),
            ("RANK(0,C1)", error("#N/A")),
            ("MODE(A1:A4)", error("#N/A")),
        ],
    );
}

/// A formula with a stored result that is no longer right.
fn stale(formula: &str) -> CellValue {
    CellValue::Formula {
        expr: formula.to_string(),
        result: Some(Box::new(number(999.0))),
    }
}

#[test]
fn lookup_follows_formulas_beyond_its_result_vector() {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", stale("LOOKUP(3,D1:D3,F1:F2)"));
    set(&mut wb, "A2", stale("LOOKUP(2,D1:D3,F5)"));
    set(&mut wb, "A3", stale("LOOKUP(3,D1:D3,INDEX(F1:F2,2))"));
    // The cells after C4 include this one, which the result does not need.
    set(&mut wb, "D4", stale("LOOKUP(1,D1:D3,C4)"));
    set(&mut wb, "B1", stale("A1+A2"));
    for row in 1..=3 {
        set(&mut wb, &format!("D{row}"), f64::from(row));
    }
    set(&mut wb, "C4", 7.0);
    set(&mut wb, "F3", stale("F9*10"));
    set(&mut wb, "G5", stale("F9*100"));
    set(&mut wb, "H2", stale("F9*1000"));
    set(&mut wb, "F9", stale("D3"));
    wb.calculate_all().unwrap();
    for (cell, expected) in [
        ("A1", 30.0),
        ("A2", 300.0),
        ("A3", 3000.0),
        ("B1", 330.0),
        ("D4", 7.0),
    ] {
        assert_eq!(cached(&wb, cell), number(expected), "{cell}");
    }

    // The same formulas in a file, where they come with their stored results.
    set(&mut wb, "D3", 3.5);
    let mut wb = Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap();
    wb.calculate_all().unwrap();
    // 3 now finds the second key, whose result is in the blank F2.
    assert_eq!(cached(&wb, "A1"), number(0.0));
    assert_eq!(cached(&wb, "A2"), number(350.0));
}

#[test]
fn lookup_beyond_its_result_vector_can_be_a_cycle() {
    for (vector, cell) in [("F1:F2", "F3"), ("F1", "H1"), ("Sheet1!F1:F1", "H1")] {
        let mut wb = Workbook::new();
        for row in 1..=3 {
            set(&mut wb, &format!("D{row}"), f64::from(row));
        }
        set(&mut wb, "A1", stale(&format!("LOOKUP(3,D1:D3,{vector})")));
        set(&mut wb, cell, stale("A1+1"));
        assert!(
            matches!(wb.calculate_all(), Err(Error::CircularReference { .. })),
            "{vector}"
        );
        // Another key reads another cell.
        set(&mut wb, "D3", 9.0);
        wb.calculate_all().unwrap();
    }
}

#[test]
fn one_cell_is_a_table_for_lookups() {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", stale("MATCH(1,D1,0)"));
    set(&mut wb, "A2", stale("VLOOKUP(5,D1,1)"));
    set(&mut wb, "A3", stale("HLOOKUP(0,D1,1,FALSE)"));
    set(&mut wb, "D1", 1.0);
    wb.calculate_all().unwrap();
    assert_eq!(cached(&wb, "A1"), number(1.0));
    assert_eq!(cached(&wb, "A2"), number(1.0));
    assert_eq!(cached(&wb, "A3"), error("#N/A"));
}
