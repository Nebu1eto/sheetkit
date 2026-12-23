//! Criteria that spell an error value compare with error cells only, in an order
//! of their own. Results of Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "error_criteria.tsv",
    text: include_str!("data/excel/error_criteria.tsv"),
};

#[test]
fn error_values_have_an_order_in_criteria() {
    EXCEL.check("cases", 1e-14);
}
