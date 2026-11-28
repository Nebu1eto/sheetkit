//! Save-time guard for characters that XML 1.0 cannot carry.
//!
//! Every generated part passes through [`XmlOutputSanitizer`] on its way
//! into the package. Text fields that SpreadsheetML defines as `ST_Xstring`
//! (cell text and legacy comment text) are already encoded by
//! `sheetkit_xml::xstring` when they get here; for every other field,
//! threaded-comment text included, this filter is the policy: a
//! character outside the XML 1.0 `Char` production is removed, and white
//! space that a conforming parser would normalize is written as a numeric
//! character reference so every reader sees the value SheetKit stored.

use std::borrow::Cow;

/// Where the filter is inside the XML markup. The bytes that end a comment,
/// a CDATA section or a processing instruction are folded into the state.
mod state {
    pub(super) const TEXT: u8 = 0;
    /// Just after `<`.
    pub(super) const OPEN: u8 = 1;
    /// Just after `<!`.
    pub(super) const BANG: u8 = 2;
    pub(super) const TAG: u8 = 3;
    pub(super) const DOUBLE_QUOTED: u8 = 4;
    pub(super) const SINGLE_QUOTED: u8 = 5;
    /// Inside a comment, not after `-`.
    pub(super) const COMMENT0: u8 = 6;
    /// Inside a comment, after one `-`.
    pub(super) const COMMENT1: u8 = 7;
    /// Inside a comment, after at least two `-`.
    pub(super) const COMMENT2: u8 = 8;
    /// Inside a CDATA section, not after `]`.
    pub(super) const CDATA0: u8 = 9;
    /// Inside a CDATA section, after one `]`.
    pub(super) const CDATA1: u8 = 10;
    /// Inside a CDATA section, after at least two `]`.
    pub(super) const CDATA2: u8 = 11;
    /// Inside a processing instruction, not after `?`.
    pub(super) const INSTRUCTION: u8 = 12;
    /// Inside a processing instruction, after `?`.
    pub(super) const INSTRUCTION_Q: u8 = 13;
    pub(super) const DECLARATION: u8 = 14;
    pub(super) const COUNT: usize = 15;
}

/// Byte classes that the markup syntax and the character rules distinguish.
mod class {
    pub(super) const PLAIN: u8 = 0;
    pub(super) const LT: u8 = 1;
    pub(super) const GT: u8 = 2;
    pub(super) const BANG: u8 = 3;
    pub(super) const QMARK: u8 = 4;
    pub(super) const DASH: u8 = 5;
    pub(super) const LBRACKET: u8 = 6;
    pub(super) const RBRACKET: u8 = 7;
    pub(super) const DQUOTE: u8 = 8;
    pub(super) const SQUOTE: u8 = 9;
    pub(super) const TAB: u8 = 10;
    pub(super) const LF: u8 = 11;
    pub(super) const CR: u8 = 12;
    /// C0 controls outside the XML 1.0 `Char` production.
    pub(super) const CTRL: u8 = 13;
    /// Lead byte of U+F000..U+FFFF, which include U+FFFE and U+FFFF.
    pub(super) const EF: u8 = 14;
}

// Step codes at or above `state::COUNT` are actions that keep the state.
const REMOVE: u8 = 15;
const TAB_REFERENCE: u8 = 16;
const LF_REFERENCE: u8 = 17;
const CR_REFERENCE: u8 = 18;
const EF_LEAD: u8 = 19;

const fn byte_class(byte: u8) -> u8 {
    match byte {
        b'<' => class::LT,
        b'>' => class::GT,
        b'!' => class::BANG,
        b'?' => class::QMARK,
        b'-' => class::DASH,
        b'[' => class::LBRACKET,
        b']' => class::RBRACKET,
        b'"' => class::DQUOTE,
        b'\'' => class::SQUOTE,
        b'\t' => class::TAB,
        b'\n' => class::LF,
        b'\r' => class::CR,
        0x00..=0x08 | 0x0B | 0x0C | 0x0E..=0x1F => class::CTRL,
        0xEF => class::EF,
        _ => class::PLAIN,
    }
}

/// State after a kept byte of class `byte_class` in state `from`.
const fn transition(from: u8, byte_class: u8) -> u8 {
    match from {
        state::TEXT => match byte_class {
            class::LT => state::OPEN,
            _ => state::TEXT,
        },
        state::OPEN => match byte_class {
            class::BANG => state::BANG,
            class::QMARK => state::INSTRUCTION_Q,
            class::DQUOTE => state::DOUBLE_QUOTED,
            class::SQUOTE => state::SINGLE_QUOTED,
            class::GT => state::TEXT,
            _ => state::TAG,
        },
        state::BANG => match byte_class {
            class::DASH => state::COMMENT1,
            class::LBRACKET => state::CDATA0,
            class::GT => state::TEXT,
            _ => state::DECLARATION,
        },
        state::TAG => match byte_class {
            class::DQUOTE => state::DOUBLE_QUOTED,
            class::SQUOTE => state::SINGLE_QUOTED,
            class::GT => state::TEXT,
            _ => state::TAG,
        },
        state::DOUBLE_QUOTED => match byte_class {
            class::DQUOTE => state::TAG,
            _ => state::DOUBLE_QUOTED,
        },
        state::SINGLE_QUOTED => match byte_class {
            class::SQUOTE => state::TAG,
            _ => state::SINGLE_QUOTED,
        },
        state::COMMENT0 => match byte_class {
            class::DASH => state::COMMENT1,
            _ => state::COMMENT0,
        },
        state::COMMENT1 => match byte_class {
            class::DASH => state::COMMENT2,
            _ => state::COMMENT0,
        },
        state::COMMENT2 => match byte_class {
            class::DASH => state::COMMENT2,
            class::GT => state::TEXT,
            _ => state::COMMENT0,
        },
        state::CDATA0 => match byte_class {
            class::RBRACKET => state::CDATA1,
            _ => state::CDATA0,
        },
        state::CDATA1 => match byte_class {
            class::RBRACKET => state::CDATA2,
            _ => state::CDATA0,
        },
        state::CDATA2 => match byte_class {
            class::RBRACKET => state::CDATA2,
            class::GT => state::TEXT,
            _ => state::CDATA0,
        },
        state::INSTRUCTION => match byte_class {
            class::QMARK => state::INSTRUCTION_Q,
            _ => state::INSTRUCTION,
        },
        state::INSTRUCTION_Q => match byte_class {
            class::GT => state::TEXT,
            class::QMARK => state::INSTRUCTION_Q,
            _ => state::INSTRUCTION,
        },
        state::DECLARATION => match byte_class {
            class::GT => state::TEXT,
            _ => state::DECLARATION,
        },
        _ => from,
    }
}

/// Step code for a byte of class `byte_class` in state `from`: the next
/// state when the byte is kept, otherwise the action. Removed and replaced
/// bytes never move the state.
const fn step(from: u8, byte_class: u8) -> u8 {
    let quoted = from == state::DOUBLE_QUOTED || from == state::SINGLE_QUOTED;
    match byte_class {
        class::CTRL => REMOVE,
        class::EF => EF_LEAD,
        class::TAB if quoted => TAB_REFERENCE,
        class::LF if quoted => LF_REFERENCE,
        class::CR if quoted || from == state::TEXT => CR_REFERENCE,
        _ => transition(from, byte_class),
    }
}

const fn build_steps() -> [[u8; 256]; state::COUNT] {
    let mut table = [[0; 256]; state::COUNT];
    let mut from = 0;
    while from < state::COUNT {
        let mut byte = 0;
        while byte < 256 {
            table[from][byte] = step(from as u8, byte_class(byte as u8));
            byte += 1;
        }
        from += 1;
    }
    table
}

const fn build_plain_steps() -> [u8; state::COUNT] {
    let mut table = [0; state::COUNT];
    let mut from = 0;
    while from < state::COUNT {
        table[from] = transition(from as u8, class::PLAIN);
        from += 1;
    }
    table
}

/// Step code per state and byte. A byte whose code equals the current state
/// is kept and leaves the state unchanged, so runs of such bytes are copied
/// without further work.
static STEPS: [[u8; 256]; state::COUNT] = build_steps();

/// Next state per state for an `0xEF` lead byte that starts a kept character.
static PLAIN_STEPS: [u8; state::COUNT] = build_plain_steps();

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
    state: u8,
}

impl XmlOutputSanitizer {
    /// Create a filter positioned at the start of a document.
    pub(crate) fn new() -> Self {
        Self { state: state::TEXT }
    }

    /// Filter the next chunk of the document. Returns the chunk borrowed when
    /// nothing in it changes.
    pub(crate) fn sanitize<'a>(&mut self, chunk: &'a str) -> Cow<'a, str> {
        let bytes = chunk.as_bytes();
        let mut output: Option<String> = None;
        let mut copied = 0;
        let mut index = 0;
        let mut current = self.state;
        loop {
            let steps = &STEPS[usize::from(current)];
            while let Some(&byte) = bytes.get(index) {
                if steps[usize::from(byte)] != current {
                    break;
                }
                index += 1;
            }
            let Some(&byte) = bytes.get(index) else {
                break;
            };
            let (replacement, width) = match steps[usize::from(byte)] {
                REMOVE => ("", 1),
                TAB_REFERENCE => ("&#9;", 1),
                LF_REFERENCE => ("&#10;", 1),
                CR_REFERENCE => ("&#13;", 1),
                EF_LEAD => {
                    // U+FFFE and U+FFFF are EF BF BE and EF BF BF in UTF-8.
                    if bytes.get(index + 1) == Some(&0xBF)
                        && matches!(bytes.get(index + 2), Some(0xBE | 0xBF))
                    {
                        ("", 3)
                    } else {
                        current = PLAIN_STEPS[usize::from(current)];
                        index += 1;
                        continue;
                    }
                }
                next => {
                    current = next;
                    index += 1;
                    continue;
                }
            };
            let out = output.get_or_insert_with(|| String::with_capacity(chunk.len() + 16));
            out.push_str(&chunk[copied..index]);
            out.push_str(replacement);
            index += width;
            copied = index;
        }
        self.state = current;
        match output {
            None => Cow::Borrowed(chunk),
            Some(mut out) => {
                out.push_str(&chunk[copied..]);
                Cow::Owned(out)
            }
        }
    }
}

/// Filter a complete XML document with a fresh [`XmlOutputSanitizer`].
pub(crate) fn sanitize_xml_document(xml: &str) -> Cow<'_, str> {
    XmlOutputSanitizer::new().sanitize(xml)
}

/// The filter as it was before the table-driven rewrite, kept unchanged
/// apart from visibility and a state accessor, as the reference that the
/// equivalence tests compare against.
#[cfg(test)]
mod reference {
    use std::borrow::Cow;

    /// Where the filter is inside the XML markup.
    #[derive(Clone, Copy, Debug, PartialEq, Eq)]
    pub(super) enum State {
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

    #[derive(Debug)]
    pub(super) struct XmlOutputSanitizer {
        state: State,
        previous: [u8; 2],
    }

    impl XmlOutputSanitizer {
        pub(super) fn new() -> Self {
            Self {
                state: State::Text,
                previous: [0; 2],
            }
        }

        pub(super) fn sanitize<'a>(&mut self, chunk: &'a str) -> Cow<'a, str> {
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

        /// The markup state and the last two bytes that moved it.
        pub(super) fn internals(&self) -> (State, [u8; 2]) {
            (self.state, self.previous)
        }
    }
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

    /// Characters that reach every state, every action and every history.
    const ALPHABET: [char; 19] = [
        '<', '>', '"', '\'', '!', '?', '-', '[', ']', '\t', '\n', '\r', '\u{1}', '\u{FFFE}',
        '\u{FFFF}', '\u{FEFF}', '\u{E9}', 'a', '=',
    ];

    /// The reference filter's markup state in the folded representation.
    fn folded(filter: &reference::XmlOutputSanitizer) -> u8 {
        use reference::State;
        let (markup, previous) = filter.internals();
        match markup {
            State::Text => state::TEXT,
            State::Open => state::OPEN,
            State::Bang => state::BANG,
            State::Tag => state::TAG,
            State::DoubleQuoted => state::DOUBLE_QUOTED,
            State::SingleQuoted => state::SINGLE_QUOTED,
            State::Comment if previous == *b"--" => state::COMMENT2,
            State::Comment if previous[1] == b'-' => state::COMMENT1,
            State::Comment => state::COMMENT0,
            State::CData if previous == *b"]]" => state::CDATA2,
            State::CData if previous[1] == b']' => state::CDATA1,
            State::CData => state::CDATA0,
            State::Instruction if previous[1] == b'?' => state::INSTRUCTION_Q,
            State::Instruction => state::INSTRUCTION,
            State::Declaration => state::DECLARATION,
        }
    }

    /// Every string over `ALPHABET` with at most `max_len` characters.
    fn all_strings(max_len: u32) -> Vec<String> {
        let mut strings = Vec::new();
        for len in 0..=max_len {
            for mut code in 0..ALPHABET.len().pow(len) {
                let mut text = String::new();
                for _ in 0..len {
                    text.push(ALPHABET[code % ALPHABET.len()]);
                    code /= ALPHABET.len();
                }
                strings.push(text);
            }
        }
        strings
    }

    /// Run both filters over the same chunks and require the same output for
    /// every chunk, borrowed exactly when the reference borrows, and the same
    /// state after every chunk.
    fn assert_matches_reference(chunks: &[&str]) {
        let mut filter = XmlOutputSanitizer::new();
        let mut expected = reference::XmlOutputSanitizer::new();
        for chunk in chunks {
            let actual_out = filter.sanitize(chunk);
            let expected_out = expected.sanitize(chunk);
            assert_eq!(actual_out, expected_out, "chunks {chunks:?}");
            assert_eq!(
                matches!(actual_out, Cow::Borrowed(_)),
                matches!(expected_out, Cow::Borrowed(_)),
                "chunks {chunks:?}"
            );
            assert_eq!(filter.state, folded(&expected), "chunks {chunks:?}");
        }
    }

    /// Split `text` at the character boundaries selected by `split`.
    fn split_at_boundaries(text: &str, mut split: impl FnMut(usize) -> bool) -> Vec<&str> {
        let mut chunks = Vec::new();
        let mut start = 0;
        for (position, (offset, _)) in text.char_indices().enumerate().skip(1) {
            if split(position) {
                chunks.push(&text[start..offset]);
                start = offset;
            }
        }
        chunks.push(&text[start..]);
        chunks
    }

    #[test]
    fn sanitizer_matches_reference_exhaustively() {
        for text in all_strings(4) {
            let boundaries = text.chars().count().saturating_sub(1);
            for mask in 0..(1u32 << boundaries) {
                let chunks =
                    split_at_boundaries(&text, |position| mask & (1 << (position - 1)) != 0);
                assert_matches_reference(&chunks);
            }
        }
    }

    /// SplitMix64, a small seeded generator for reproducible inputs.
    struct SplitMix64(u64);

    impl SplitMix64 {
        fn next(&mut self) -> u64 {
            self.0 = self.0.wrapping_add(0x9E37_79B9_7F4A_7C15);
            let mut value = self.0;
            value = (value ^ (value >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
            value = (value ^ (value >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
            value ^ (value >> 31)
        }

        fn below(&mut self, bound: usize) -> usize {
            (self.next() % bound as u64) as usize
        }
    }

    #[test]
    fn sanitizer_matches_reference_on_random_chunked_input() {
        let mut random = SplitMix64(0x5EED_5A1E_F11E_0001);
        for _ in 0..300_000 {
            let len = 5 + random.below(92);
            let text: String = (0..len)
                .map(|_| ALPHABET[random.below(ALPHABET.len())])
                .collect();
            assert_matches_reference(&[&text]);
            let one_in = 1 + random.below(16);
            let chunks = split_at_boundaries(&text, |_| random.below(one_in) == 0);
            assert_matches_reference(&chunks);
        }
    }

    #[test]
    fn sanitizer_matches_reference_after_a_prefix_for_every_state() {
        let prefixes = [
            "", "<", "<!", "<a", "<a \"", "<a '", "<!-- ", "<!-- -", "<!-- --", "<![", "<![]",
            "<![]]", "<?a", "<??", "<!a",
        ];
        let mut reached: Vec<u8> = prefixes
            .iter()
            .map(|prefix| {
                let mut filter = XmlOutputSanitizer::new();
                filter.sanitize(prefix);
                filter.state
            })
            .collect();
        reached.sort_unstable();
        reached.dedup();
        assert_eq!(reached.len(), state::COUNT);
        for prefix in prefixes {
            for text in all_strings(3) {
                let boundaries = text.chars().count().saturating_sub(1);
                for mask in 0..(1u32 << boundaries) {
                    let mut chunks = vec![prefix];
                    chunks.extend(split_at_boundaries(&text, |position| {
                        mask & (1 << (position - 1)) != 0
                    }));
                    assert_matches_reference(&chunks);
                }
            }
        }
    }

    #[test]
    fn continuing_from_text_state_equals_a_fresh_filter() {
        // The output and next state of a filter depend only on its internal
        // state, so one prefix per distinct internal state stands for every
        // prefix that reaches it.
        let mut prefixes: Vec<(u8, String)> = Vec::new();
        let mut reference_prefixes: Vec<((reference::State, [u8; 2]), String)> = Vec::new();
        for prefix in all_strings(4) {
            let mut filter = XmlOutputSanitizer::new();
            filter.sanitize(&prefix);
            if filter.state == state::TEXT && !prefixes.iter().any(|(key, _)| *key == filter.state)
            {
                prefixes.push((filter.state, prefix.clone()));
            }
            let mut expected = reference::XmlOutputSanitizer::new();
            expected.sanitize(&prefix);
            let key = expected.internals();
            if key.0 == reference::State::Text
                && !reference_prefixes.iter().any(|(seen, _)| *seen == key)
            {
                reference_prefixes.push((key, prefix));
            }
        }
        assert_eq!(prefixes.len(), 1);
        assert!(reference_prefixes.len() > 1);

        let suffixes = all_strings(3);
        for (_, prefix) in &prefixes {
            for suffix in &suffixes {
                let mut continued = XmlOutputSanitizer::new();
                continued.sanitize(prefix);
                let continued_out = continued.sanitize(suffix);
                let mut fresh = XmlOutputSanitizer::new();
                let fresh_out = fresh.sanitize(suffix);
                assert_eq!(
                    continued_out, fresh_out,
                    "prefix {prefix:?} suffix {suffix:?}"
                );
                assert_eq!(
                    continued.state, fresh.state,
                    "prefix {prefix:?} suffix {suffix:?}"
                );
            }
        }
        for (_, prefix) in &reference_prefixes {
            for suffix in &suffixes {
                let mut continued = reference::XmlOutputSanitizer::new();
                continued.sanitize(prefix);
                let continued_out = continued.sanitize(suffix);
                let mut fresh = reference::XmlOutputSanitizer::new();
                let fresh_out = fresh.sanitize(suffix);
                assert_eq!(
                    continued_out, fresh_out,
                    "prefix {prefix:?} suffix {suffix:?}"
                );
                assert_eq!(
                    folded(&continued),
                    folded(&fresh),
                    "prefix {prefix:?} suffix {suffix:?}"
                );
            }
        }
    }
}
