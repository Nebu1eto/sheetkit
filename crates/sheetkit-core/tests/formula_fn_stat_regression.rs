//! Functions of the family `stat_regression` against results measured in Excel
//! 16.118.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::budget::FormulaLimits;
use sheetkit_core::workbook::Workbook;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "stat_regression.tsv",
    text: include_str!("data/excel/stat_regression.tsv"),
};

/// FORECAST, INTERCEPT, SLOPE, and STEYX.
///
/// SheetKit takes the steps of Excel, but not each in the same order, so that the
/// last digits differ for several variables.
#[test]
fn lines_match_excel() {
    EXCEL.check("lines", 1e-13);
}

/// LINEST.
#[test]
fn linest_match_excel() {
    EXCEL.check("linest", 1e-13);
}

/// LOGEST.
#[test]
fn logest_match_excel() {
    EXCEL.check("logest", 1e-13);
}

/// TREND and GROWTH.
#[test]
fn predictions_match_excel() {
    EXCEL.check("predictions", 1e-13);
}

/// Error values, blank cells, and text together.
#[test]
fn errors_match_excel() {
    EXCEL.check("errors", 1e-13);
}

/// Variables that depend on each other, constant ones, and new x values with text.
#[test]
fn dependent_match_excel() {
    EXCEL.check("dependent", 1e-13);
}

/// A second variable that is twice the first one but for a part of 1E-4 or 1E-5.
///
/// The variables lose five to six digits here, in Excel as well as in SheetKit.
#[test]
fn nearly_dependent_match_excel() {
    EXCEL.check("nearly_dependent", 1e-9);
}

/// Array formulas in one cell, for which Excel calculates only the
/// first point and does not see the text or the error value after it. In SUM, INDEX,
/// ordinary formulas, and array formulas over several cells, Excel gives #VALUE!;
/// SheetKit gives #VALUE! here too.
#[test]
fn first_point_with_text_after_it_is_an_error() {
    EXCEL.check("first_point", 1e-13);
}

/// The same over the cells of the section dependent.
#[test]
fn dependent_first_point_with_text_after_it_is_an_error() {
    EXCEL.check("dependent_first_point", 1e-13);
}

/// Results that are 0 but for rounding errors.
///
/// What is left is the rounding error of each program. The sign and the size agree.
#[test]
fn noise_match_excel() {
    EXCEL.check("noise", 1.0);
}

/// Results over the cells of the section dependent that are 0 but for rounding errors.
///
/// What is left is the rounding error of each program. The sign and the size agree.
#[test]
fn dependent_noise_match_excel() {
    EXCEL.check("dependent_noise", 1.0);
}

/// The result of `formula` on a sheet next to the sheet D, which has a number in
/// A1, by `evaluate_formula` and by `calculate_all`, with the default limits for
/// files that are not trusted.
fn limited(formula: &str) -> [Result<CellValue, Error>; 2] {
    let limits = FormulaLimits::secure_default();
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", "D").unwrap();
    workbook.set_cell_value("D", "A1", 1.0).unwrap();
    workbook.new_sheet("C").unwrap();
    let evaluated = workbook.evaluate_formula_with_limits("C", formula, limits);
    workbook.set_cell_formula("C", "A1", formula).unwrap();
    let calculated = workbook.calculate_all_with_limits(limits).map(|()| {
        match workbook.get_cell_value("C", "A1").unwrap() {
            CellValue::Formula { result, .. } => *result.unwrap(),
            value => value,
        }
    });
    [evaluated, calculated]
}

/// Arrays and loops that are too large are refused before any memory is reserved.
#[test]
fn large_sizes_are_refused() {
    for formula in [
        "SUM(LINEST(INDEX(_xlfn.MUNIT(420),0,1),_xlfn.MUNIT(420)))",
        "SUM(GROWTH(INDEX(_xlfn.MUNIT(420)+1,0,1),_xlfn.MUNIT(420)))",
    ] {
        for result in limited(formula) {
            assert!(
                matches!(result, Err(Error::ResourceLimitExceeded(_))),
                "{formula}: {result:?}"
            );
        }
    }
}

/// Whole columns and rows cost only as much as their cells with a value.
#[test]
fn whole_columns_are_decided_at_once() {
    for (formula, expected) in [
        ("SUM(LINEST(D!A:A,D!A:A))", "#VALUE!"),
        ("SUM(TREND(D!A:A,D!A:A,D!A:A))", "#VALUE!"),
        ("SLOPE(D!A:A,D!A:A)", "#DIV/0!"),
    ] {
        for result in limited(formula) {
            let error = || CellValue::Error(expected.to_string());
            let expected = expected.parse().map_or_else(|_| error(), CellValue::Number);
            assert_eq!(result.unwrap(), expected, "{formula}");
        }
    }
}
