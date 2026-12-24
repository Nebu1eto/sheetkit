//! Fraction formats and the limits of dates and counts against results that were
//! measured in Excel 16.118 for Mac.

mod support;

use support::excel::DataFile;

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "fractions_and_dates.tsv",
    text: include_str!("data/excel/fractions_and_dates.tsv"),
};

/// Excel shows the last convergent of the continued fraction, not the closest fraction.
/// The accepted differences are improper fractions of numbers above 1E+9.
#[test]
fn fractions_are_those_of_excel() {
    EXCEL.check("fractions", 0.0);
}

/// The accepted differences are days of a year (`yd`) after the serials 0 and 1.
#[test]
fn dates_and_counts_at_their_limits_are_those_of_excel() {
    EXCEL.check("dates", 0.0);
}

#[test]
fn text_takes_formats_of_up_to_255_characters() {
    EXCEL.check("long_formats", 0.0);
}
