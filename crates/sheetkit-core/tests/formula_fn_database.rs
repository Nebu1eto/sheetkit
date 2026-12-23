//! Functions of the family `database` against results measured in Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "database.tsv",
    text: include_str!("data/excel/database.tsv"),
};

/// Selected values, fields, and arrays.
#[test]
fn selected_values_match_excel() {
    EXCEL.check("records", 1e-14);
}

/// Variances of the numbers 1E200, 1E200, and 1E200, for which Excel gives #NUM!
/// and SheetKit 0.
#[test]
fn variance_of_large_equal_numbers_is_zero() {
    EXCEL.check("equal_values", 1e-14);
}

/// Criteria and names. The field of the database A20:B48 holds powers of 2, so
/// that a sum tells the records.
///
/// Formulas that SheetKit does not calculate, because a criterion is a formula
/// that Excel calculates for every record.
#[test]
fn criteria_match_excel() {
    EXCEL.check("criteria", 1e-14);
}
