//! Statistical distributions and tests: NORM.DIST, T.INV, CHISQ.TEST, and others.

use crate::formula::functions::table::Builtin;

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    let _ = name;
    None
}
