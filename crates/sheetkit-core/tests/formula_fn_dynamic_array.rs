//! The functions of `dynamic_array.rs` against results that were measured in
//! Excel 16.118 for Mac.
//!
//! `ARRAYTOTEXT(.., 1)` shows every element of an array in one cell, and tells a
//! blank element from 0. Excel stores #CALC! as #VALUE!.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;
use sheetkit_core::Trust;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "dynamic_array.tsv",
    text: include_str!("data/excel/dynamic_array.tsv"),
};

#[test]
fn results_equal_those_of_excel() {
    EXCEL.check("cases", 1e-14);
}

/// Array formulas over several cells.
#[test]
fn array_formulas_over_several_cells_equal_those_of_excel() {
    EXCEL.check("blocks", 1e-14);
}

/// Lookups, sorted and different rows, and parts of ranges with numbers, texts, logical
/// values, errors, and blank cells in no order.
#[test]
fn mixed_types_in_no_order_give_excels_results() {
    EXCEL.check("mixed_types", 1e-14);
}

/// Formulas with their texts as FORMULATEXT shows them.
#[test]
fn stored_formulas_and_their_texts_equal_those_of_excel() {
    EXCEL.check("stored_texts_a", 1e-14);
    EXCEL.check("stored_texts_b", 1e-14);
    EXCEL.check("stored_texts_c", 1e-14);
    EXCEL.check("stored_texts_d", 1e-14);
}

/// The errors that only some files and formulas have, among the others.
#[test]
fn errors_are_ordered_by_their_numbers_as_in_excel() {
    EXCEL.check("error_order", 1e-14);
}

/// Formulas that SheetKit does not calculate, so that they keep their stored
/// result: regular expressions, and arrays in the place of one value whose effect
/// in Excel follows no known rule.
#[test]
fn formulas_with_unknown_results_are_kept() {
    EXCEL.check("kept", 1e-14);
}

/// Ordinary formulas in which TAKE, DROP, or XLOOKUP gives a reference to several
/// cells where a value is expected: Excel uses all of them inside an argument of a
/// function such as SUM, and the one in the row of the formula elsewhere.
#[test]
fn selected_cells_are_used_as_in_excel() {
    EXCEL.check("selected_cells", 1e-14);
}

/// Results of Excel that SheetKit does not give. This Excel sorts Hangul before
/// kana and Han, which depends on its language; SheetKit sorts it after them.
/// Excel also takes "ª" for "a", which SheetKit tells apart.
#[test]
fn known_differences_are_still_there() {
    EXCEL.check("different_text", 1e-14);
}

/// A workbook with numbers in A1:A5, and text in B1:B5.
fn small_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    let values = [
        (3.0, "pear"),
        (1.0, "apple"),
        (2.0, "fig"),
        (5.0, "plum"),
        (4.0, "kiwi"),
    ];
    for (index, (number, text)) in values.into_iter().enumerate() {
        let row = index + 1;
        workbook
            .set_cell_value("Sheet1", &format!("A{row}"), number)
            .unwrap();
        workbook
            .set_cell_value("Sheet1", &format!("B{row}"), text)
            .unwrap();
    }
    workbook
}

#[test]
fn whole_columns_give_what_their_used_part_gives() {
    let workbook = small_workbook();
    let number = CellValue::Number;
    let text = |text: &str| CellValue::String(text.to_string());
    for (formula, expected) in [
        ("SUM(FILTER(A:A,A:A>2))", number(12.0)),
        ("ROWS(FILTER(A:A,A:A=0))", number(1_048_571.0)),
        ("ROWS(FILTER(A:A,A:A<3))", number(1_048_573.0)),
        ("COUNT(FILTER(A:A,A:A<3))", number(2.0)),
        ("XLOOKUP(5,A:A,B:B)", text("plum")),
        ("XLOOKUP(9,A:A,B:B,\"none\")", text("none")),
        ("XLOOKUP(4.5,A:A,B:B,,-1,-1)", text("kiwi")),
        ("XMATCH(Z1,A:A)", number(6.0)),
        ("XMATCH(Z1,A:A,0,-1)", number(1_048_576.0)),
        ("XMATCH(3,SORT(A:A),0,2)", number(3.0)),
        ("ROWS(SORT(A:A))", number(1_048_576.0)),
        ("INDEX(SORT(A:A,1,-1),1)", number(5.0)),
        ("INDEX(SORT(A:B,2),1,1)", number(1.0)),
        ("INDEX(SORTBY(B:B,A:A),2)", text("fig")),
        ("ROWS(UNIQUE(A:A))", number(6.0)),
        ("ROWS(UNIQUE(A:A,FALSE,TRUE))", number(5.0)),
        ("ROWS(TOCOL(A:B,1))", number(10.0)),
        ("INDEX(TOCOL(A:B,1,TRUE),6)", text("pear")),
        ("ROWS(TRIMRANGE(A:B))", number(5.0)),
        ("SUM(TAKE(TRIMRANGE(A:A),-2))", number(9.0)),
        ("SUM(TAKE(A:A*1,2))", number(4.0)),
        ("ROWS(DROP(A:A*1,2))", number(1_048_574.0)),
        ("SUM(CHOOSECOLS(A:B,1))", number(15.0)),
        ("ROWS(EXPAND(A1,1048576,16384))", number(1_048_576.0)),
        ("COUNTA(HSTACK(A:A,B1:B2))", number(2_097_152.0)),
        ("SUM(CHOOSEROWS(A:A,2,1048576))", number(1.0)),
    ] {
        let result = workbook.evaluate_formula("Sheet1", formula).unwrap();
        assert_eq!(result, expected, "{formula}");
    }
}

#[test]
fn sizes_beyond_a_sheet_are_errors_of_the_cell() {
    let workbook = small_workbook();
    for formula in [
        "SEQUENCE(1E9)",
        "SEQUENCE(1048577)",
        "SEQUENCE(1,16385)",
        "SEQUENCE(1E300,1E300)",
        "RANDARRAY(1E9,1E9)",
        "EXPAND(A1,1E9)",
        "EXPAND(A1,1,1E300)",
        "VSTACK(A:A,A1)",
        "HSTACK(1:1,A1)",
        "TOROW(A:A)",
        "TOCOL(A:Z)",
        "WRAPCOLS(A:A,2)",
        "CHOOSECOLS(A1,1E300)",
        "CHOOSEROWS(A1,-1E300)",
        "SORT(A1:A5,1E300)",
    ] {
        let result = workbook.evaluate_formula("Sheet1", formula).unwrap();
        assert_eq!(result, CellValue::Error("#VALUE!".to_string()), "{formula}");
    }
}

#[test]
fn large_results_end_with_a_resource_limit() {
    let mut workbook = small_workbook();
    workbook
        .set_cell_value("Sheet1", "C1", "x".repeat(32_000))
        .unwrap();
    let unlimited = FormulaLimits::for_trust(Trust::Trusted);
    let little_text = FormulaLimits {
        operation_output_bytes: 1 << 20,
        ..unlimited
    };
    let little_work = FormulaLimits {
        operation_match_work: 1 << 20,
        ..unlimited
    };
    for (limits, formula) in [
        (unlimited, "SEQUENCE(1048576,16384)"),
        (unlimited, "RANDARRAY(1048576,16384)"),
        (little_text, "CHOOSEROWS(C1,SEQUENCE(1000)^0)"),
        (little_text, "EXPAND(C1,2,1000,C1)"),
        (little_text, "VSTACK(C1,CHOOSECOLS(C1,SEQUENCE(1000)^0))"),
        (little_text, "TOCOL(EXPAND(C1,40,1,C1))"),
        (
            little_work,
            "SUM(XMATCH(SEQUENCE(2000)+9,SEQUENCE(2000)*0))",
        ),
        (little_work, "SORT(SEQUENCE(100000))"),
        (little_work, "ROWS(UNIQUE(SEQUENCE(1000,200)))"),
    ] {
        let result = workbook.evaluate_formula_with_limits("Sheet1", formula, limits);
        assert!(
            matches!(result, Err(Error::ResourceLimitExceeded(_))),
            "{formula}"
        );
    }
}

/// Also those after #N/A in the order of errors; a formula gives the #CALC!.
#[test]
fn every_error_value_is_told_from_the_others() {
    let mut workbook = Workbook::new();
    let error = |code: &str| CellValue::Error(code.to_string());
    let formula = CellValue::Formula {
        expr: "FILTER(Z1:Z2,Z1:Z2>9)".to_string(),
        result: None,
    };
    let values = [
        error("#GETTING_DATA"),
        error("#BUSY!"),
        formula,
        error("#N/A"),
    ];
    for (index, value) in values.iter().chain(&values).enumerate() {
        let cell = format!("A{}", index + 1);
        workbook
            .set_cell_value("Sheet1", &cell, value.clone())
            .unwrap();
    }
    for (formula, expected) in [
        ("ROWS(UNIQUE(A1:A8))", 4.0),
        ("ROWS(UNIQUE(A1:A5,,TRUE))", 3.0),
        ("ROWS(UNIQUE(A1:A2))", 2.0),
    ] {
        let result = workbook.evaluate_formula("Sheet1", formula).unwrap();
        assert_eq!(result, CellValue::Number(expected), "{formula}");
    }
}

#[test]
fn random_arrays_stay_between_their_ends() {
    let workbook = small_workbook();
    for formula in [
        "AND(RANDARRAY(50,4)>=0,RANDARRAY(50,4)<1)",
        "AND(RANDARRAY(50,4,-3,2)>=-3,RANDARRAY(50,4,-3,2)<2)",
        "SUM(--(MOD(RANDARRAY(50,4,1,6,TRUE),1)<>0))=0",
        "SUMPRODUCT(--(RANDARRAY(50,4,1,6,TRUE)>6))=0",
        "ROWS(UNIQUE(TOCOL(RANDARRAY(50,4,1,6,TRUE))))=6",
    ] {
        let result = workbook.evaluate_formula("Sheet1", formula).unwrap();
        assert_eq!(result, CellValue::Bool(true), "{formula}");
    }
}

#[test]
fn nested_calls_give_a_result_or_a_limit() {
    let workbook = small_workbook();
    for depth in [10, 40, 60, 200] {
        for (open, close) in [
            ("SORT(", ")"),
            ("XLOOKUP(3,", ",B1:B5)"),
            ("FILTER(A1:A5,", ")"),
            ("WRAPROWS(TOROW(", "),1)"),
        ] {
            let formula = format!("{}A1:A5{}", open.repeat(depth), close.repeat(depth));
            match workbook.evaluate_formula("Sheet1", &formula) {
                Ok(_) | Err(Error::ResourceLimitExceeded(_)) => {}
                other => panic!("{open} {depth}: {other:?}"),
            }
        }
    }
}

/// A chain of formula cells is calculated from its end, each one inside the
/// evaluation of the next.
#[test]
fn long_chains_do_not_exhaust_the_stack() {
    for formula in [
        "XLOOKUP(1,SORT(@),SORT(@,1,-1),FILTER(@,@=1))",
        "SUM(TAKE(SORTBY(VSTACK(@,2),VSTACK(@,2)),1))",
        "INDEX(UNIQUE(TOCOL(WRAPROWS(HSTACK(@,@),1))),1)",
        "XMATCH(@,EXPAND(CHOOSECOLS(@,1),2))",
    ] {
        let mut workbook = Workbook::new();
        workbook.set_cell_value("Sheet1", "A1", 1.0).unwrap();
        for row in 2..=1500 {
            let expr = formula.replace('@', &format!("A{}", row - 1));
            let value = CellValue::Formula { expr, result: None };
            workbook
                .set_cell_value("Sheet1", &format!("A{row}"), value)
                .unwrap();
        }
        let last = workbook.evaluate_formula("Sheet1", "A1500");
        match last {
            Ok(value) => assert_eq!(value, CellValue::Number(1.0), "{formula}"),
            Err(error) => assert!(
                matches!(error, Error::ResourceLimitExceeded(_)),
                "{formula}: {error:?}"
            ),
        }
    }
}
