//! Save-time guard for characters that XML 1.0 cannot carry.
//!
//! Every generated part passes through [`XmlOutputSanitizer`] on its way
//! into the package. Text fields that SpreadsheetML defines as `ST_Xstring`
//! (cell and comment text) are already encoded by `sheetkit_xml::xstring`
//! when they get here; for every other field this filter is the policy: a
//! character outside the XML 1.0 `Char` production is removed, and white
//! space that a conforming parser would normalize is written as a numeric
//! character reference so every reader sees the value SheetKit stored.

use std::borrow::Cow;

/// Where the filter is inside the XML markup.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum State {
    Text,
    /// Just after `<`.
    Open,
    /// Just after `<!`.
    Bang,
    Tag,
    DoubleQuoted,
    SingleQuoted,
    Comment,
    CData,
    Instruction,
    Declaration,
}

/// Streaming filter for serialized XML.
///
/// Input is well-formed markup whose character data and attribute values
/// may hold any character. The filter removes characters outside the XML 1.0
/// `Char` production everywhere, writes carriage return in character data
/// as `&#13;`, and writes tab, line feed and carriage return in attribute
/// values as `&#9;`, `&#10;` and `&#13;`. Comments, CDATA sections and
/// processing instructions pass through apart from character removal. The
/// markup state carries over between chunks, so a document may arrive in
/// arbitrary pieces.
#[derive(Debug)]
pub(crate) struct XmlOutputSanitizer {
    state: State,
    previous: [u8; 2],
}

impl XmlOutputSanitizer {
    /// Create a filter positioned at the start of a document.
    pub(crate) fn new() -> Self {
        Self {
            state: State::Text,
            previous: [0; 2],
        }
    }

    /// Filter the next chunk of the document. Returns the chunk borrowed when
    /// nothing in it changes.
    pub(crate) fn sanitize<'a>(&mut self, chunk: &'a str) -> Cow<'a, str> {
        let bytes = chunk.as_bytes();
        let mut output: Option<String> = None;
        let mut copied = 0;
        let mut index = 0;
        while index < bytes.len() {
            let byte = bytes[index];
            let (replacement, width) = match byte {
                0x00..=0x08 | 0x0B | 0x0C | 0x0E..=0x1F => (Some(""), 1),
                // U+FFFE and U+FFFF are EF BF BE and EF BF BF in UTF-8.
                0xEF if bytes.get(index + 1) == Some(&0xBF)
                    && matches!(bytes.get(index + 2), Some(0xBE | 0xBF)) =>
                {
                    (Some(""), 3)
                }
                b'\t' if self.in_attribute() => (Some("&#9;"), 1),
                b'\n' if self.in_attribute() => (Some("&#10;"), 1),
                b'\r' if self.in_attribute() || self.state == State::Text => (Some("&#13;"), 1),
                _ => {
                    self.advance(byte);
                    (None, 1)
                }
            };
            if let Some(replacement) = replacement {
                let out = output.get_or_insert_with(|| String::with_capacity(chunk.len() + 16));
                out.push_str(&chunk[copied..index]);
                out.push_str(replacement);
                copied = index + width;
            }
            index += width;
        }
        match output {
            None => Cow::Borrowed(chunk),
            Some(mut out) => {
                out.push_str(&chunk[copied..]);
                Cow::Owned(out)
            }
        }
    }

    fn in_attribute(&self) -> bool {
        matches!(self.state, State::DoubleQuoted | State::SingleQuoted)
    }

    fn advance(&mut self, byte: u8) {
        self.state = match (self.state, byte) {
            (State::Text, b'<') => State::Open,
            (State::Open, b'!') => State::Bang,
            (State::Open, b'?') => State::Instruction,
            (State::Open, _) => Self::tag_step(byte),
            (State::Bang, b'-') => State::Comment,
            (State::Bang, b'[') => State::CData,
            (State::Bang, b'>') => State::Text,
            (State::Bang, _) => State::Declaration,
            (State::Tag, _) => Self::tag_step(byte),
            (State::DoubleQuoted, b'"') | (State::SingleQuoted, b'\'') => State::Tag,
            (State::Comment, b'>') if self.previous == *b"--" => State::Text,
            (State::CData, b'>') if self.previous == *b"]]" => State::Text,
            (State::Instruction, b'>') if self.previous[1] == b'?' => State::Text,
            (State::Declaration, b'>') => State::Text,
            (state, _) => state,
        };
        self.previous = [self.previous[1], byte];
    }

    fn tag_step(byte: u8) -> State {
        match byte {
            b'"' => State::DoubleQuoted,
            b'\'' => State::SingleQuoted,
            b'>' => State::Text,
            _ => State::Tag,
        }
    }
}

/// Filter a complete XML document with a fresh [`XmlOutputSanitizer`].
pub(crate) fn sanitize_xml_document(xml: &str) -> Cow<'_, str> {
    XmlOutputSanitizer::new().sanitize(xml)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn run(chunks: &[&str]) -> String {
        let mut sanitizer = XmlOutputSanitizer::new();
        chunks
            .iter()
            .map(|chunk| sanitizer.sanitize(chunk).into_owned())
            .collect()
    }

    #[test]
    fn clean_markup_is_borrowed() {
        let xml = "<?xml version=\"1.0\"?>\n<a b=\"c\">line\n\ttab</a>";
        assert!(matches!(sanitize_xml_document(xml), Cow::Borrowed(_)));
    }

    #[test]
    fn illegal_characters_are_removed_everywhere() {
        assert_eq!(
            run(&["<a b=\"x\u{1}y\">t\u{0}u\u{b}v\u{fffe}w\u{ffff}</a>"]),
            "<a b=\"xy\">tuvw</a>"
        );
        assert_eq!(
            run(&["<!-- \u{1} --><![CDATA[\u{1f}]]>"]),
            "<!--  --><![CDATA[]]>"
        );
    }

    #[test]
    fn white_space_in_attributes_becomes_references() {
        assert_eq!(
            run(&["<a b=\"1\t2\n3\r4\" c='5\n6' d=\"x>y\">p\tq\nr\rs</a>"]),
            "<a b=\"1&#9;2&#10;3&#13;4\" c='5&#10;6' d=\"x>y\">p\tq\nr&#13;s</a>"
        );
    }

    #[test]
    fn state_carries_across_chunks() {
        assert_eq!(
            run(&["<a", " b=\"", "x\ny", "\"", ">", "t\nu", "</a>"]),
            "<a b=\"x&#10;y\">t\nu</a>"
        );
    }

    #[test]
    fn comments_cdata_and_instructions_keep_white_space() {
        let xml = "<?pi a=\"\n\"?><!-- \"\n> --><![CDATA[ \"\r\n>]]><!DOCTYPE x><a b=\"\n\"/>";
        assert_eq!(
            sanitize_xml_document(xml),
            "<?pi a=\"\n\"?><!-- \"\n> --><![CDATA[ \"\r\n>]]><!DOCTYPE x><a b=\"&#10;\"/>"
        );
    }

    #[test]
    fn non_ascii_text_is_untouched() {
        let xml = "<a b=\"\u{ff0c}\u{fffd}\">\u{4e2d}\u{1f600}\u{ef}</a>";
        assert!(matches!(sanitize_xml_document(xml), Cow::Borrowed(_)));
    }
}
