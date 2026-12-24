//! Loans, depreciation, and rates of return with ordinary and with extreme arguments, as
//! measured in Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "financial.tsv",
    text: include_str!("data/excel/financial.tsv"),
};

/// Payments, interest, and principal, also over so many periods that the growth is no
/// number or that rounding would hide the first principal; DB, DDB, and dollar prices.
#[test]
fn loans_match_excel() {
    EXCEL.check("loans", 1e-11);
}

/// RATE, IRR, and XIRR, also with losses and with guesses far from the result, and DDB
/// over a million periods. Excel searches with about eight digits. Known differences:
/// results next to 0, which are what is left of the search; RATE with a negative guess;
/// and XIRR of flows with several rates, of which Excel finds one or none.
#[test]
fn rates_match_excel() {
    EXCEL.check("rates", 1e-7);
}
