//! The statistical distributions and tests against results of Excel 16.118.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "stat_dist.tsv",
    text: include_str!("data/excel/stat_dist.tsv"),
};

/// Results for the beta distribution.
#[test]
fn beta_matches_excel() {
    EXCEL.check("beta", 1e-14);
}

/// Results for the binomial and negative binomial distributions.
#[test]
fn binomial_matches_excel() {
    EXCEL.check("binomial", 1e-14);
}

/// Results for the chi-squared distribution.
#[test]
fn chi_squared_matches_excel() {
    EXCEL.check("chi_squared", 1e-14);
}

/// Results for the normal and log-normal distributions.
#[test]
fn normal_matches_excel() {
    EXCEL.check("normal", 1e-14);
}

/// Results for the gamma, exponential, and Weibull distributions.
#[test]
fn gamma_matches_excel() {
    EXCEL.check("gamma", 1e-14);
}

/// Results for the F distribution.
#[test]
fn f_distribution_matches_excel() {
    EXCEL.check("f_distribution", 1e-14);
}

/// Results for the hypergeometric and Poisson distributions.
#[test]
fn hypergeometric_matches_excel() {
    EXCEL.check("hypergeometric", 1e-14);
}

/// Results for Student's t distribution.
#[test]
fn student_matches_excel() {
    EXCEL.check("student", 1e-14);
}

/// Results for CHISQ.TEST, F.TEST, T.TEST, and Z.TEST.
#[test]
fn tests_matches_excel() {
    EXCEL.check("tests", 1e-14);
}

/// Results of series, continued fractions, and solvers in the far tails or with
/// large parameters, where rounding errors add up in Excel, SheetKit, or both.
#[test]
fn less_precise_results_match_excel() {
    EXCEL.check("less_precise", 5e-13);
}

/// Formulas, the results of Excel, and the correct values, calculated with 60
/// digits. Excel misses these values by more than 5e-13 or finds none.
#[test]
fn results_are_correct_where_excel_is_imprecise() {
    EXCEL.check("imprecise_in_excel", 3e-13);
}

/// Formulas whose last argument is exactly a cumulative probability, the results
/// of Excel, and the smallest numbers of successes that reach the argument,
/// calculated with fractions. The rounding of Excel moves its results by one.
#[test]
fn binomial_inverse_is_correct_where_excel_rounds() {
    EXCEL.check("rounded_in_excel", 1e-14);
}
