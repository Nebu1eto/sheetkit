//! Functions of the family `engineering` against results measured in Excel 16.118.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::Workbook;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "engineering.tsv",
    text: include_str!("data/excel/engineering.tsv"),
};

/// Bessel functions next to a zero, where Excel is off by up to 1E-8 and SheetKit
/// by less than 1E-16.
const ZEROS: &[&str] = &[
    "ABS(BESSELJ(2.404825557695773,0)-(1.32219915860413E-15))<1E-16",
    "ABS(BESSELJ(3.8317059702075125,1)-(1.01166853721346E-15))<1E-16",
    "ABS(BESSELY(0.8935769662791675,0)-(-4.13930568590749E-16))<1E-16",
    "ABS(BESSELY(10,8)-(0.00107547373396291))<1E-16",
];

/// Numbers in other bases.
#[test]
fn base_conversions_match_excel() {
    EXCEL.check("bases", 1e-14);
}

/// DELTA, GESTEP, ERF, and ERFC.
#[test]
fn steps_and_error_functions_match_excel() {
    EXCEL.check("steps", 1e-14);
}

/// Functions of complex numbers.
#[test]
fn complex_functions_match_excel() {
    EXCEL.check_complex("complex", 1e-14);
}

/// Units of CONVERT.
#[test]
fn units_match_excel() {
    EXCEL.check("units", 1e-14);
}

/// Bessel functions where Excel has all digits, and errors.
#[test]
fn bessel_functions_match_excel() {
    EXCEL.check("bessel", 1e-14);
}

#[test]
fn zeros_of_bessel_functions_are_exact() {
    let workbook = Workbook::new();
    for formula in ZEROS {
        let result = workbook.evaluate_formula("Sheet1", formula).unwrap();
        assert_eq!(result, CellValue::Bool(true), "{formula}");
    }
}

/// Bessel functions with the exact result, calculated separately with more than 60
/// digits. Excel uses approximations with about 8 digits, fewer for a high order or a
/// large x: its BESSELI(700,5) is off by a fifth. It gives an error or 0 for some
/// results that a cell can hold.
#[test]
fn bessel_functions_are_exact() {
    EXCEL.check("exact_bessel", 1e-14);
}

/// Bessel functions next to 0. A number below the normal range counts as 0. Excel does
/// the same with some that are half or the square of the argument, and gives an error.
#[test]
fn bessel_functions_of_tiny_numbers_are_exact() {
    EXCEL.check("tiny_bessel", 1e-14);
}

/// A difference of ERF that is only rounding, the last digit of a power, and
/// differences beyond the largest number, for which Excel gives 0.
#[test]
fn other_differences_from_excel() {
    EXCEL.check("other_differences", 1e-14);
}
