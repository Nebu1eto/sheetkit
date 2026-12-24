//! Functions of the family `engineering_ext` against results measured in Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "engineering_ext.tsv",
    text: include_str!("data/excel/engineering_ext.tsv"),
};

/// Bit functions.
#[test]
fn bit_functions_match_excel() {
    EXCEL.check("bits", 1e-14);
}

/// Error functions.
#[test]
fn error_functions_match_excel() {
    EXCEL.check("errors", 1e-14);
}

/// Functions of complex numbers.
#[test]
fn complex_functions_match_excel() {
    EXCEL.check_complex("complex", 1e-14);
}

/// Exact results, rounded to 15 digits, where Excel gives other digits, the wrong
/// sign, or an error value. Each was calculated separately with more than 60 digits.
///
/// Excel loses digits where the parts of a result nearly cancel out: IMSIN of
/// 0.00001i is 0.0000100000000000655i, and IMCSC of 0.00000001i is
/// -90071992.5474099i. It gives IMCSCH the wrong sign from a real part of 355 on.
#[test]
fn complex_functions_give_exact_digits() {
    EXCEL.check_complex("corrected", 1e-14);
}

/// Formulas for which Excel gives a number that has nothing to do with the result:
/// parts of IMEXP beyond the largest number, and 0 as the cotangent of an angle for
/// which it gives no tangent.
#[test]
fn results_beyond_limits_are_errors() {
    EXCEL.check("beyond_limits", 1e-14);
}
