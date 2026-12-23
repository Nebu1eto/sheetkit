//! The financial functions of the family financial_ext, compared with Excel.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "financial_ext.tsv",
    text: include_str!("data/excel/financial_ext.tsv"),
};

/// Relative difference of the results that both programs calculate directly.
const EXACT: f64 = 1e-14;

/// Relative difference after 200000 periods, over which rounding adds up.
const LONG: f64 = 2e-11;

/// Relative difference of the 5.4 that remain between two values of about 900.
const REST: f64 = 1e-13;

/// Relative difference of the results of a search: Excel stops early, with about
/// nine digits.
const ITERATED: f64 = 2e-9;

#[test]
fn main_results_match_excel() {
    EXCEL.check("main", EXACT);
}

#[test]
fn main_yields_results_match_excel() {
    EXCEL.check("main_yields", ITERATED);
}

#[test]
fn schedules_results_match_excel() {
    EXCEL.check("schedules", EXACT);
}

#[test]
fn schedules_rest_results_match_excel() {
    EXCEL.check("schedules_rest", REST);
}

#[test]
fn schedules_yields_results_match_excel() {
    EXCEL.check("schedules_yields", ITERATED);
}

#[test]
fn order_results_match_excel() {
    EXCEL.check("order", EXACT);
}

#[test]
fn order_long_results_match_excel() {
    EXCEL.check("order_long", LONG);
}

#[test]
fn order_yields_results_match_excel() {
    EXCEL.check("order_yields", ITERATED);
}

#[test]
fn sample_results_match_excel() {
    EXCEL.check("sample", EXACT);
}

#[test]
fn sample_yields_results_match_excel() {
    EXCEL.check("sample_yields", ITERATED);
}

#[test]
fn edges_results_match_excel() {
    EXCEL.check("edges", EXACT);
}

#[test]
fn edges_yields_results_match_excel() {
    EXCEL.check("edges_yields", ITERATED);
}
