//! What `~` means in lookups, in SEARCH, and in criteria. Results of Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "wildcard_escapes.tsv",
    text: include_str!("data/excel/wildcard_escapes.tsv"),
};

#[test]
fn the_tilde_escapes_as_in_excel() {
    EXCEL.check("cases", 1e-14);
}
