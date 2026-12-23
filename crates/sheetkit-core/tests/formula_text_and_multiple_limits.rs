//! Texts of 32,767 characters and more, searches at the end of a text, and the
//! last digits of CEILING and FLOOR. Results of Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "text_and_multiple_limits.tsv",
    text: include_str!("data/excel/text_and_multiple_limits.tsv"),
};

/// Formulas in which Excel cuts a character of two units in the middle.
#[test]
fn limits_are_those_of_excel() {
    EXCEL.check("cases", 1e-15);
}

/// Excel gives #VALUE!: T and criteria take shorter texts only.
#[test]
fn known_differences_stay_as_they_are() {
    EXCEL.check("different", 1e-15);
}
