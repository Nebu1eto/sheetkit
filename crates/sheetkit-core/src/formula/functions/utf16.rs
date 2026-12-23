//! Text positions as Excel counts them: in UTF-16 code units, of which a
//! character outside the Basic Multilingual Plane, such as an emoji, has two.
//!
//! A string cannot hold one unit of such a character. Where Excel gives one, a
//! character goes with its first unit: MID("😀",1,1) is the whole character and
//! MID("😀",2,1) is empty, so that the parts of a text still join to the text.

/// The number of units of `text`.
pub(crate) fn units(text: &str) -> usize {
    if text.is_ascii() {
        return text.len();
    }
    text.chars().map(char::len_utf16).sum()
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

/// The characters of `text` whose first unit is one of those from `start`
/// (0-based) up to but without `end`.
pub(crate) fn slice(text: &str, start: usize, end: usize) -> &str {
    let range = position(text, start).byte..position(text, end).byte;
    text.get(range).unwrap_or_default()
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

    /// The slice by definition, one unit after the other.
    fn slice_of_units(text: &str, start: usize, end: usize) -> String {
        let units = characters(text).enumerate();
        units
            .filter(|(index, _)| (start..end).contains(index))
            .filter_map(|(_, character)| character)
            .collect()
    }

    #[test]
    fn positions_count_utf_16_units() {
        for text in ["", "abc", "é나x", "😀ab", "a😀b😀", "😀😀"] {
            let count = text.encode_utf16().count();
            assert_eq!(units(text), count);
            assert_eq!(characters(text).count(), count);
            assert_eq!(has_pairs(text), text.contains('😀'));
            for start in 0..count + 2 {
                for end in 0..count + 2 {
                    let expected = slice_of_units(text, start, end);
                    assert_eq!(slice(text, start, end), expected, "{text} {start} {end}");
                }
            }
        }
    }
}
