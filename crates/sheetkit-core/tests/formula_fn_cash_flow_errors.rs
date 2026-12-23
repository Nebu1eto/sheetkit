//! Which error IRR, NPV, MIRR, and related functions give for errors in cells and
//! arrays, as measured in Excel.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "cash_flow_errors.tsv",
    text: include_str!("data/excel/cash_flow_errors.tsv"),
};

#[test]
fn errors_in_cash_flows_match_excel() {
    EXCEL.check("cases", 1e-14);
}
