//! ECMA-376 `ST_Xstring` escaping for SpreadsheetML text.
//!
//! Cell text (shared strings, inline strings, and formulas with their text
//! results) and comment text are `ST_Xstring` values: a character that XML 1.0 cannot
//! carry is stored as `_xHHHH_`, where `HHHH` is a UTF-16 code unit in
//! hexadecimal, and a literal `_xHHHH_` sequence is protected by escaping its
//! leading underscore as `_x005F_`. [`encode`] applies these rules on write
//! and [`decode`] reverses them on read, so text round-trips through SheetKit
//! and Excel.

use std::borrow::Cow;

use serde::{Deserialize, Deserializer, Serializer};

/// Whether `ch` is allowed by the XML 1.0 `Char` production.
pub fn is_xml_char(ch: char) -> bool {
    matches!(ch, '\t' | '\n' | '\r')
        || matches!(ch as u32, 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
}

/// Encode `value` as `ST_Xstring` text.
///
/// Characters outside the XML 1.0 `Char` production become `_xHHHH_`, and
/// the underscore that starts a literal `_xHHHH_` sequence becomes
/// `_x005F_`. Tab, line feed and carriage return are left unchanged.
/// Returns the input borrowed when nothing needs encoding.
pub fn encode(value: &str) -> Cow<'_, str> {
    let bytes = value.as_bytes();
    let Some(first) = bytes.iter().position(|&byte| {
        byte == b'_' || byte == 0xEF || (byte < 0x20 && !matches!(byte, b'\t' | b'\n' | b'\r'))
    }) else {
        return Cow::Borrowed(value);
    };
    if !value[first..]
        .char_indices()
        .any(|(offset, ch)| needs_encoding(value, first + offset, ch))
    {
        return Cow::Borrowed(value);
    }

    let mut out = String::with_capacity(value.len() + 16);
    out.push_str(&value[..first]);
    for (offset, ch) in value[first..].char_indices() {
        let index = first + offset;
        if !is_xml_char(ch) {
            push_escape(&mut out, ch as u32);
        } else if needs_encoding(value, index, ch) {
            push_escape(&mut out, u32::from(b'_'));
        } else {
            out.push(ch);
        }
    }
    Cow::Owned(out)
}

/// Decode `ST_Xstring` text, replacing each `_xHHHH_` with its character.
///
/// Hex digits may be upper or lower case. A surrogate pair written as two
/// consecutive escapes becomes one character; a lone surrogate escape is left
/// as literal text. Returns the input borrowed when it holds no escape.
pub fn decode(value: &str) -> Cow<'_, str> {
    let bytes = value.as_bytes();
    let Some(first) = find_escape(bytes, 0) else {
        return Cow::Borrowed(value);
    };
    let mut out = String::with_capacity(value.len());
    let mut copied = 0;
    let mut search = first;
    while let Some((index, unit)) = next_escape(bytes, search) {
        let (ch, consumed) = match unit {
            0xD800..=0xDBFF => match escape_at(bytes, index + ESCAPE_LEN) {
                Some(low @ 0xDC00..=0xDFFF) => {
                    let scalar = 0x10000 + ((unit - 0xD800) << 10) + (low - 0xDC00);
                    (char::from_u32(scalar), ESCAPE_LEN * 2)
                }
                _ => (None, ESCAPE_LEN),
            },
            _ => (char::from_u32(unit), ESCAPE_LEN),
        };
        match ch {
            Some(ch) => {
                out.push_str(&value[copied..index]);
                out.push(ch);
                copied = index + consumed;
                search = copied;
            }
            None => search = index + 1,
        }
    }
    if copied == 0 {
        return Cow::Borrowed(value);
    }
    out.push_str(&value[copied..]);
    Cow::Owned(out)
}

/// Decode an owned `ST_Xstring` value, reusing its allocation when it holds
/// no escape.
pub fn decode_owned(value: String) -> String {
    match decode(&value) {
        Cow::Borrowed(_) => value,
        Cow::Owned(decoded) => decoded,
    }
}

/// Serde helper: serialize a string field as encoded `ST_Xstring` text.
pub(crate) fn serialize<S: Serializer>(value: &str, serializer: S) -> Result<S::Ok, S::Error> {
    serializer.serialize_str(&encode(value))
}

/// Serde helper: deserialize a string field and decode `ST_Xstring` escapes.
pub(crate) fn deserialize<'de, D: Deserializer<'de>>(deserializer: D) -> Result<String, D::Error> {
    String::deserialize(deserializer).map(decode_owned)
}

/// Serde helper: [`serialize`] for an optional field.
pub(crate) fn serialize_option<S: Serializer>(
    value: &Option<String>,
    serializer: S,
) -> Result<S::Ok, S::Error> {
    match value {
        Some(value) => serializer.serialize_some(encode(value).as_ref()),
        None => serializer.serialize_none(),
    }
}

/// Serde helper: [`deserialize`] for an optional field.
pub(crate) fn deserialize_option<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<String>, D::Error> {
    Option::<String>::deserialize(deserializer).map(|value| value.map(decode_owned))
}

/// Length of one `_xHHHH_` escape.
const ESCAPE_LEN: usize = 7;

/// Whether the character at `index` must be escaped: it is not an XML
/// character, or it is the underscore of a literal `_xHHHH` that would read
/// back as an escape because an underscore or an escaped character follows.
fn needs_encoding(value: &str, index: usize, ch: char) -> bool {
    if !is_xml_char(ch) {
        return true;
    }
    if ch != '_' {
        return false;
    }
    let bytes = value.as_bytes();
    let Some(head) = bytes.get(index..index + ESCAPE_LEN - 1) else {
        return false;
    };
    if head[1] != b'x' || !head[2..].iter().all(u8::is_ascii_hexdigit) {
        return false;
    }
    value[index + ESCAPE_LEN - 1..]
        .chars()
        .next()
        .is_some_and(|next| next == '_' || !is_xml_char(next))
}

fn push_escape(out: &mut String, unit: u32) {
    use std::fmt::Write as _;
    // Only BMP code points reach here: non-XML characters and the underscore.
    let _ = write!(out, "_x{unit:04X}_");
}

/// Position of the next byte sequence that may start an escape.
fn find_escape(bytes: &[u8], from: usize) -> Option<usize> {
    let mut index = from;
    while index + ESCAPE_LEN <= bytes.len() {
        let offset = bytes[index..bytes.len() - ESCAPE_LEN + 1]
            .iter()
            .position(|&byte| byte == b'_')?;
        index += offset;
        if escape_at(bytes, index).is_some() {
            return Some(index);
        }
        index += 1;
    }
    None
}

/// Next complete escape at or after `from`, with its code unit.
fn next_escape(bytes: &[u8], from: usize) -> Option<(usize, u32)> {
    let index = find_escape(bytes, from)?;
    escape_at(bytes, index).map(|unit| (index, unit))
}

/// Code unit of the `_xHHHH_` escape starting at `index`, if one does.
fn escape_at(bytes: &[u8], index: usize) -> Option<u32> {
    let escape = bytes.get(index..index + ESCAPE_LEN)?;
    if escape[0] != b'_' || escape[1] != b'x' || escape[6] != b'_' {
        return None;
    }
    escape[2..6].iter().try_fold(0u32, |unit, &digit| {
        let value = char::from(digit).to_digit(16)?;
        Some(unit << 4 | value)
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn plain_text_is_borrowed() {
        assert!(matches!(
            encode("plain text_with underscores"),
            Cow::Borrowed(_)
        ));
        assert!(matches!(
            decode("plain text_with underscores"),
            Cow::Borrowed(_)
        ));
        assert!(matches!(encode("tab\tline\ncr\r"), Cow::Borrowed(_)));
    }

    #[test]
    fn illegal_characters_are_escaped() {
        assert_eq!(
            encode("a\u{0}b\u{1}c\u{b}d\u{1f}"),
            "a_x0000_b_x0001_c_x000B_d_x001F_"
        );
        assert_eq!(encode("x\u{fffe}y\u{ffff}z"), "x_xFFFE_y_xFFFF_z");
    }

    #[test]
    fn literal_escapes_are_protected() {
        assert_eq!(encode("lit_x0041_ end"), "lit_x005F_x0041_ end");
        assert_eq!(encode("_x0041_x0042_"), "_x005F_x0041_x005F_x0042_");
        assert_eq!(encode("_x0041 and _x004"), "_x0041 and _x004");
        assert_eq!(encode("_x1234\u{1}"), "_x005F_x1234_x0001_");
    }

    #[test]
    fn decode_handles_escapes() {
        assert_eq!(decode("lit_x0041_ and _x000D_ end"), "litA and \r end");
        assert_eq!(decode("_x005F_x0041_"), "_x0041_");
        assert_eq!(decode("_x00e9_"), "\u{e9}");
        assert_eq!(decode("_xD83D__xDE00_"), "\u{1F600}");
        assert_eq!(decode("_xD83D_ lone"), "_xD83D_ lone");
        assert_eq!(decode("_x12_ _xZZZZ_"), "_x12_ _xZZZZ_");
    }

    #[test]
    fn encode_then_decode_round_trips() {
        for value in [
            "",
            "plain",
            "x\u{1}y\u{b}z",
            "lit_x0041_ and _x000D_ end",
            "_x005F_x0041_",
            "_x1234\u{1}",
            "_x1234_x0041_",
            "x\u{fffe}y\u{ffff}z",
            "\u{1F600}_xD83D__xDE00_",
            "trailing _x0041",
            "__x0041__",
        ] {
            let encoded = encode(value);
            assert!(encoded.chars().all(is_xml_char), "{encoded:?}");
            assert_eq!(decode(&encoded), value, "encoded {encoded:?}");
        }
    }
    #[test]
    fn serde_fields_encode_on_write_and_decode_on_read() {
        use crate::comments::{CommentRun, CommentText};
        use crate::shared_strings::{Si, Sst, T};
        use crate::worksheet::InlineString;

        let sst = Sst {
            xmlns: crate::namespaces::SPREADSHEET_ML.to_string(),
            count: None,
            unique_count: None,
            items: vec![Si {
                t: Some(T {
                    xml_space: None,
                    value: "a\u{1}_x0041_".to_string(),
                }),
                ..Default::default()
            }],
        };
        let xml = quick_xml::se::to_string(&sst).unwrap();
        assert!(xml.contains("<t>a_x0001__x005F_x0041_</t>"), "{xml}");
        assert_eq!(quick_xml::de::from_str::<Sst>(&xml).unwrap(), sst);

        let inline = InlineString {
            t: Some("\u{b}".to_string()),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string_with_root("is", &inline).unwrap();
        assert!(xml.contains("<t>_x000B_</t>"), "{xml}");
        let parsed: InlineString = quick_xml::de::from_str("<is><t>_x0042_</t></is>").unwrap();
        assert_eq!(parsed.t.as_deref(), Some("B"));
        let parsed: InlineString =
            quick_xml::de::from_str("<is><r><t>_x0043_</t></r></is>").unwrap();
        assert_eq!(parsed.t, None);
        assert_eq!(parsed.r[0].t.value, "C");

        let run = CommentRun {
            t: "\u{1}".to_string(),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string_with_root("r", &run).unwrap();
        assert!(xml.contains("<t>_x0001_</t>"), "{xml}");
        let text: CommentText =
            quick_xml::de::from_str("<text><t>_x0044_</t><r><t>_x0045_</t></r></text>").unwrap();
        assert_eq!(text.runs[0].t, "D");
        assert_eq!(text.runs[1].t, "E");
    }
}
