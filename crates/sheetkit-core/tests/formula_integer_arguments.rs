//! Every argument that a function takes as an integer, a day, a count, or an option,
//! with fractions, negative fractions, and numbers just below an integer, as measured in
//! Excel 16.118. Functions differ in how they cut the fraction off and in whether they
//! check the range before or after that.
//!
//! WEEKNUM with a negative type is missing: Excel gives #NUM! or a week number, not the
//! same one each time.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "integer_arguments.tsv",
    text: include_str!("data/excel/integer_arguments.tsv"),
};

/// Relative difference of the results that both programs calculate directly.
const EXACT: f64 = 2e-14;

/// Relative difference of the results that Excel searches or approximates, with about
/// eight digits.
const APPROXIMATE: f64 = 6e-8;

/// ISODD and ISEVEN take a number at most 1E-10 below an integer as that integer.
#[test]
fn math_functions_match_excel() {
    EXCEL.check("math", EXACT);
}

#[test]
fn date_functions_match_excel() {
    EXCEL.check("dates", EXACT);
}

/// CHAR(255) is known to differ: Excel uses the character set of the Mac there.
#[test]
fn text_functions_match_excel() {
    EXCEL.check("text", EXACT);
}

/// XLOOKUP and XMATCH with match mode 3, a regular expression, keep the stored result.
#[test]
fn array_and_lookup_functions_match_excel() {
    EXCEL.check("arrays_and_lookup", EXACT);
}

#[test]
fn engineering_functions_match_excel() {
    EXCEL.check_complex("engineering", EXACT);
}

#[test]
fn statistical_functions_match_excel() {
    EXCEL.check("statistics", EXACT);
}

/// Known differences: ACCRINT with a date on 1900-02-29, which only Excel's calendar
/// has; and PV and FV over -1E-9 periods, where the subtraction of two numbers near 1
/// leaves eight digits.
#[test]
fn financial_functions_match_excel() {
    EXCEL.check("financial", EXACT);
}

/// The Bessel functions, the functions that search for a rate, the small interest that
/// is left after nearly all periods, and DDB after 2^31 periods. RATE over -1E-9 periods
/// and XIRR over one day are known to differ: SheetKit's search finds no rate of 1E+15 or
/// more.
#[test]
fn approximate_results_match_excel() {
    EXCEL.check("approximate", APPROXIMATE);
}
