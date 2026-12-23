//! Text positions, compared with results that were measured in Excel 16.118: LEN,
//! MID, FIND, SEARCH, REPLACE, REPT and wildcards count UTF-16 units, LEFT and
//! RIGHT count code points.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "text_positions.tsv",
    text: include_str!("data/excel/text_positions.tsv"),
};

/// Formulas in which Excel gives one of the two units of a character, or the CODE
/// of a character that Windows-1252 does not have.
#[test]
fn positions_count_utf_16_units() {
    EXCEL.check("positions", 1e-14);
}

/// Formulas in which Excel gives one of the two units of a character, or the CODE
/// of a character that Windows-1252 does not have.
#[test]
fn left_and_right_count_code_points() {
    EXCEL.check("characters", 1e-14);
}
