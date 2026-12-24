//! Functions of the family `math_trig` against results measured in Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "math_trig.tsv",
    text: include_str!("data/excel/math_trig.tsv"),
};

/// Trigonometric and hyperbolic functions and their inverses.
#[test]
fn trigonometry_matches_excel() {
    EXCEL.check("trigonometry", 1e-14);
}

/// Rounding to integers, digits, and multiples.
#[test]
fn rounding_matches_excel() {
    EXCEL.check("rounding", 1e-14);
}

/// Combinations, divisors, series, and sums.
#[test]
fn counting_matches_excel() {
    EXCEL.check("counting", 1e-14);
}

/// Numbers in other notations.
#[test]
fn numerals_matches_excel() {
    EXCEL.check("numerals", 1e-14);
}

/// Finite results of MULTINOMIAL.
///
/// Excel calculates the factorials of MULTINOMIAL inexactly: MULTINOMIAL(170)
/// is 1.0000000000001974 and MULTINOMIAL(160) is 1.0000000000005276, where the
/// quotient is 1. SheetKit is correct to about 15 digits, so these rows allow
/// for Excel's own error.
#[test]
fn multinomials_match_excel() {
    EXCEL.check("multinomials", 1e-12);
}

/// Multiples near 2^53.
#[test]
fn large_multiples_match_excel() {
    EXCEL.check("large_multiples", 0.0);
}
