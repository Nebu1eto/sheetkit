//! Functions of the family `stat_basic` against results measured in Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "stat_basic.tsv",
    text: include_str!("data/excel/stat_basic.tsv"),
};

/// Functions of one list of numbers.
#[test]
fn samples_match_excel() {
    EXCEL.check("samples", 1e-14);
}

/// Functions of two lists, and percentiles.
#[test]
fn pairs_match_excel() {
    EXCEL.check("pairs", 1e-14);
}

/// Ranks, conditions, modes, and functions of single values.
#[test]
fn ranks_match_excel() {
    EXCEL.check("ranks", 1e-14);
}

/// Probabilities, and the order in which arguments are checked.
#[test]
fn follow_up_match_excel() {
    EXCEL.check("follow_up", 1e-14);
}

/// The two limits between the formulas of the variance, and of PROB and PERCENTRANK.
#[test]
fn limits_match_excel() {
    EXCEL.check("limits", 1e-14);
}

/// Variances that are small beside the mean.
#[test]
fn small_variances_match_excel() {
    EXCEL.check("small_variances", 1e-14);
}

#[test]
fn variances_of_overflowing_squares_match_excel() {
    EXCEL.check("overflowing_squares", 1e-14);
}

/// Equal numbers, whose mean is rounded, so that they seem to vary.
#[test]
fn equal_values_match_excel() {
    EXCEL.check("equal_values", 1e-14);
}

/// References that IF passes on.
#[test]
fn references_match_excel() {
    EXCEL.check("references", 1e-14);
}
