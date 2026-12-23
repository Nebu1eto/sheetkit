//! Descriptive statistics: STDEV, PERCENTILE, CORREL, MAXIFS, and others.

use crate::formula::functions::table::Builtin;

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    let _ = name;
    None
}
