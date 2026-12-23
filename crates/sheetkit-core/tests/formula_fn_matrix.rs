//! Functions of the family `matrix` against results measured in Excel 16.118.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::budget::FormulaLimits;
use sheetkit_core::workbook::Workbook;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "matrix.tsv",
    text: include_str!("data/excel/matrix.tsv"),
};

/// SUMX2MY2, SUMX2PY2, and SUMXMY2.
#[test]
fn sums_match_excel() {
    EXCEL.check("sums", 1e-14);
}

/// MMULT.
#[test]
fn products_match_excel() {
    EXCEL.check("products", 1e-14);
}

/// TRANSPOSE and MUNIT.
#[test]
fn shapes_match_excel() {
    EXCEL.check("shapes", 1e-14);
}

/// MDETERM and MINVERSE.
#[test]
fn inverses_match_excel() {
    EXCEL.check("inverses", 1e-14);
}

/// FREQUENCY.
#[test]
fn frequencies_match_excel() {
    EXCEL.check("frequencies", 1e-14);
}

/// Error values, blank cells, and text together.
#[test]
fn errors_match_excel() {
    EXCEL.check("errors", 1e-14);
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
        "_xlfn.MUNIT(100000)",
        "SUM(_xlfn.MUNIT(1E10))",
        "SUM(_xlfn.MUNIT(1E300))",
        "SUM(MINVERSE(_xlfn.MUNIT(420)))",
        "MDETERM(_xlfn.MUNIT(420))",
        "SUM(MMULT(_xlfn.MUNIT(420),_xlfn.MUNIT(420)))",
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
        ("MMULT(D!A:A,D!1:1)", "#VALUE!"),
        ("SUM(FREQUENCY(D!A:A,D!A:A))", "1"),
        ("SUMX2PY2(D!A:A,D!A:A)", "2"),
    ] {
        for result in limited(formula) {
            let error = || CellValue::Error(expected.to_string());
            let expected = expected.parse().map_or_else(|_| error(), CellValue::Number);
            assert_eq!(result.unwrap(), expected, "{formula}");
        }
    }
}
