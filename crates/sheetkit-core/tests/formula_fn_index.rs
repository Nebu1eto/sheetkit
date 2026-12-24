//! INDEX with one and with two numbers over ranges and arrays, as measured in Excel
//! 16.118. A range with several rows and columns needs both numbers.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "index.tsv",
    text: include_str!("data/excel/index.tsv"),
};

#[test]
fn index_matches_excel() {
    EXCEL.check("cases", 1e-14);
}

/// A line number that is 0, or below 1 before its fraction is cut off, also from a cell.
#[test]
fn index_of_whole_lines_matches_excel() {
    EXCEL.check("whole_lines", 0.0);
}

#[test]
fn index_with_negative_fractions_matches_excel() {
    EXCEL.check("negative_fractions", 0.0);
}
