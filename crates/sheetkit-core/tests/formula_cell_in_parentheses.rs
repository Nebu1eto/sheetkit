//! A cell in parentheses is a reference to the cell, not its value: functions leave
//! out its blank, text, or logical value as without parentheses. Results of Excel
//! 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "cell_in_parentheses.tsv",
    text: include_str!("data/excel/cell_in_parentheses.tsv"),
};

#[test]
fn a_cell_in_parentheses_stays_a_reference() {
    EXCEL.check("cases", 1e-14);
}
