//! Excel's limit on the text of one cell.
//!
//! Excel counts UTF-16 code units, so a character outside the Basic
//! Multilingual Plane counts twice and every other character once.

use super::constants::MAX_CELL_CHARS;
use crate::error::{Error, Result};

/// Number of UTF-16 code units in `text`.
pub(crate) fn utf16_len(text: &str) -> usize {
    text.chars().map(char::len_utf16).sum()
}

/// Reject cell text longer than Excel's 32,767 UTF-16 code units with
/// [`Error::CellValueTooLong`].
pub(crate) fn check_cell_text(text: &str) -> Result<()> {
    check_cell_text_parts(std::iter::once(text))
}

/// [`check_cell_text`] for one cell text split into `parts`, such as the runs
/// of a rich string.
pub(crate) fn check_cell_text_parts<'a>(
    parts: impl Iterator<Item = &'a str> + Clone,
) -> Result<()> {
    let total = |measure: fn(&str) -> usize| {
        parts
            .clone()
            .map(measure)
            .fold(0usize, usize::saturating_add)
    };
    // UTF-8 never needs fewer bytes than UTF-16 needs code units, so short
    // text passes without being decoded.
    if total(str::len) <= MAX_CELL_CHARS {
        return Ok(());
    }
    let length = total(utf16_len);
    if length > MAX_CELL_CHARS {
        return Err(Error::CellValueTooLong {
            length,
            max: MAX_CELL_CHARS,
        });
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cell_text_is_limited_by_utf16_code_units() {
        for (unit, code_units) in [("a", 1), ("\u{e9}", 1), ("\u{d55c}", 1), ("\u{1f600}", 2)] {
            assert_eq!(utf16_len(unit), code_units);
            let longest = unit.repeat(MAX_CELL_CHARS / code_units);
            check_cell_text(&longest).unwrap();
            // Split text is measured as a whole.
            check_cell_text_parts([longest.as_str(), ""].into_iter()).unwrap();
            let observed = utf16_len(&longest) + 2;
            for result in [
                check_cell_text(&format!("{longest}ab")),
                check_cell_text_parts([longest.as_str(), "ab"].into_iter()),
            ] {
                assert!(matches!(
                    result,
                    Err(Error::CellValueTooLong { length, max: MAX_CELL_CHARS })
                        if length == observed
                ));
            }
        }
    }
}
