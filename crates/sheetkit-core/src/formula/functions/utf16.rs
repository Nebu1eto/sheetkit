//! Text positions as Excel counts them: in UTF-16 code units, of which a
//! character outside the Basic Multilingual Plane, such as an emoji, has two.
//!
//! A string cannot hold one unit of such a character. SheetKit does not calculate
//! a formula where Excel gives one, such as MID("😀",1,1).

/// The number of units of `text`.
pub(crate) fn units(text: &str) -> usize {
    if text.is_ascii() {
        return text.len();
    }
    text.chars().map(char::len_utf16).sum()
}

/// The most units that a text value has.
pub(crate) const MAX_UNITS: usize = 32_767;

/// Whether `text` has more units than a text value can.
pub(crate) fn is_too_long(text: &str) -> bool {
    // A unit takes at least one byte.
    text.len() > MAX_UNITS && units(text) > MAX_UNITS
}

/// The place of a unit in a text.
pub(crate) struct Position {
    /// The byte offset of the first character that begins at the unit or after
    /// it.
    pub(crate) byte: usize,
    /// Whether the unit is the second one of the character before `byte`.
    pub(crate) is_second: bool,
}

/// The place of the unit of `text` that `units` others precede.
pub(crate) fn position(text: &str, units: usize) -> Position {
    let at = |byte, is_second| Position { byte, is_second };
    if text.is_ascii() {
        return at(units.min(text.len()), false);
    }
    let mut left = units;
    for (byte, character) in text.char_indices() {
        if left == 0 {
            return at(byte, false);
        }
        if left < character.len_utf16() {
            return at(byte + character.len_utf8(), true);
        }
        left -= character.len_utf16();
    }
    at(text.len(), false)
}

/// The units of `text` from `start` (0-based) up to but without `end`, or `None`
/// when that cuts a character.
pub(crate) fn slice(text: &str, start: usize, end: usize) -> Option<&str> {
    if start >= end {
        return Some("");
    }
    let (from, to) = (position(text, start), position(text, end));
    if from.is_second || to.is_second {
        return None;
    }
    text.get(from.byte..to.byte)
}

/// Whether `text` has a character of two units.
pub(crate) fn has_pairs(text: &str) -> bool {
    // Only these characters have four bytes, of which the first is 0xF0 or more.
    text.bytes().any(|byte| byte >= 0xF0)
}

/// The characters of `text`, each one of two units followed by `None`.
pub(crate) fn characters(text: &str) -> impl Iterator<Item = Option<char>> + '_ {
    text.chars().flat_map(|character| {
        let second = (character.len_utf16() == 2).then_some(None);
        std::iter::once(Some(character)).chain(second)
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn positions_count_utf_16_units() {
        for text in ["", "abc", "é나x", "😀ab", "a😀b😀", "😀😀"] {
            let all: Vec<u16> = text.encode_utf16().collect();
            let count = all.len();
            assert_eq!(units(text), count);
            assert_eq!(characters(text).count(), count);
            assert_eq!(has_pairs(text), text.contains('😀'));
            for start in 0..count + 2 {
                for end in 0..count + 2 {
                    let part = all.get(start..end.min(count)).unwrap_or_default();
                    let expected = String::from_utf16(part).ok();
                    let given = slice(text, start, end).map(str::to_string);
                    assert_eq!(given, expected, "{text} {start} {end}");
                }
            }
        }
    }
}
