//! Building blocks that let the direct readers reproduce what quick-xml's
//! serde deserializer does with the same events: namespace scopes, the
//! skipped-event budget, attribute keys and values, text runs, and the stop
//! marker used to locate the first set-aside event of a fragment.

use std::borrow::Cow;
use std::fmt;
use std::io::{self, BufRead, Read};
use std::num::NonZeroUsize;

use quick_xml::de::SimpleTypeDeserializer;
use quick_xml::escape::resolve_predefined_entity;
use quick_xml::events::attributes::{AttrError, Attribute};
use quick_xml::events::{BytesCData, BytesDecl, BytesRef, BytesStart, BytesText};
use quick_xml::name::{NamespaceResolver, QName};
use quick_xml::{DeError, XmlVersion};

/// XML white space as quick-xml defines it (space, tab, CR, LF).
pub(crate) const fn is_xml_space(byte: u8) -> bool {
    matches!(byte, b' ' | b'\t' | b'\r' | b'\n')
}

/// Whether `haystack` contains `needle` (a short, non-empty pattern).
pub(crate) fn contains(haystack: &[u8], needle: &[u8]) -> bool {
    let Some((&first, rest)) = needle.split_first() else {
        return true;
    };
    haystack.iter().enumerate().any(|(index, &byte)| {
        byte == first
            && haystack.len() - index >= needle.len()
            && haystack[index + 1..index + needle.len()]
                .iter()
                .zip(rest)
                .all(|(a, b)| a == b)
    })
}

/// Cheap hints about the attributes of a start tag: whether some attribute
/// may declare a namespace (`xmlns` occurs) and whether one may be
/// `xsi:nil` (`nil` occurs). False means certainly not.
pub(crate) fn attribute_hints(attributes: &[u8]) -> (bool, bool) {
    let mut may_bind = false;
    let mut may_nil = false;
    for (index, &byte) in attributes.iter().enumerate() {
        match byte {
            b'x' => may_bind |= attributes[index..].starts_with(b"xmlns"),
            b'n' => may_nil |= attributes[index..].starts_with(b"nil"),
            _ => {}
        }
    }
    (may_bind, may_nil)
}

/// Namespace scopes in the order serde pushes and pops them.
pub(crate) struct Ns {
    resolver: NamespaceResolver,
    empty: BytesStart<'static>,
}

impl Ns {
    /// Scopes of a fresh deserializer.
    pub(crate) fn new() -> Self {
        Self {
            resolver: NamespaceResolver::default(),
            empty: BytesStart::new(""),
        }
    }

    /// Open the scope of `start`. `may_bind` is false only when the start
    /// tag certainly declares no namespace; the scope then holds no binding.
    pub(crate) fn push(&mut self, start: &BytesStart<'_>, may_bind: bool) -> Result<(), DeError> {
        if may_bind {
            self.resolver.push(start)?;
        } else {
            self.resolver.push(&self.empty)?;
        }
        Ok(())
    }

    /// Close the innermost scope.
    pub(crate) fn pop(&mut self) {
        self.resolver.pop();
    }

    /// A copy of the scopes for a deserializer that continues from here.
    pub(crate) fn snapshot(&self) -> NamespaceResolver {
        self.resolver.clone()
    }
}

/// Events set aside by the open lists of one scope (see
/// `docs/architecture.md`): `outer` for the list of the enclosing element,
/// `inner` for the list of its current item.
pub(crate) struct SkipBuffer {
    limit: Option<NonZeroUsize>,
    outer: usize,
    inner: usize,
}

impl SkipBuffer {
    /// An empty buffer that holds at most `limit` events (`None`: no bound).
    pub(crate) const fn new(limit: Option<NonZeroUsize>) -> Self {
        Self {
            limit,
            outer: 0,
            inner: 0,
        }
    }

    fn check(&self) -> Result<(), DeError> {
        match self.limit {
            Some(limit) if self.outer + self.inner >= limit.get() => {
                Err(DeError::TooManyEvents(limit))
            }
            _ => Ok(()),
        }
    }

    /// Set aside one event of the outer list.
    pub(crate) fn push_outer(&mut self) -> Result<(), DeError> {
        self.check()?;
        self.outer += 1;
        Ok(())
    }

    /// Set aside one event of the inner list.
    pub(crate) fn push_inner(&mut self) -> Result<(), DeError> {
        self.check()?;
        self.inner += 1;
        Ok(())
    }

    /// The inner list's element ended; its events are released.
    pub(crate) fn release_inner(&mut self) {
        self.inner = 0;
    }

    /// Events that may still be set aside (`usize::MAX` without a bound).
    pub(crate) fn remaining(&self) -> usize {
        self.limit.map_or(usize::MAX, |limit| {
            limit.get().saturating_sub(self.outer + self.inner)
        })
    }

    /// The bound itself.
    pub(crate) const fn limit(&self) -> Option<NonZeroUsize> {
        self.limit
    }
}

/// The serde field key of an attribute without its `@` prefix: the full
/// name for namespace declarations and `xml:` attributes, otherwise the
/// local name (quick-xml's `QNameDeserializer::from_attr`).
pub(crate) fn attribute_key(raw: &str) -> &str {
    let name = QName(raw);
    if name.as_namespace_binding().is_some() {
        return raw;
    }
    match name.decompose() {
        (_, Some(prefix)) if prefix.is_xml() => raw,
        (local, _) => local.into_inner(),
    }
}

/// The local name of an element or attribute name.
pub(crate) fn local_name(raw: &str) -> &str {
    QName(raw).local_name().into_inner()
}

/// The normalized value of an attribute, as serde normalizes it before
/// parsing (character and predefined entity references resolved, white
/// space normalized for `version`).
pub(crate) fn attr_value<'a>(
    key: &'a str,
    value: &'a str,
    version: XmlVersion,
) -> Result<Cow<'a, str>, DeError> {
    let attribute = Attribute {
        key: QName(key),
        value: Cow::Borrowed(value),
    };
    attribute
        .normalized_value_with(version, 128, resolve_predefined_entity)
        .map_err(DeError::InvalidXml)
}

/// Parse a simple-type value from a borrowed string without copying it.
pub(crate) fn parse_simple_str<'a, T: serde::Deserialize<'a>>(
    value: &'a str,
) -> Result<T, DeError> {
    T::deserialize(SimpleTypeDeserializer::from_text(Cow::Borrowed(value)))
}

/// An optional boolean as `crate::boolean::deserialize_option` reads it.
pub(crate) fn parse_bool_option(value: &str) -> Result<Option<bool>, DeError> {
    crate::boolean::deserialize_option(SimpleTypeDeserializer::from_text(Cow::Borrowed(value)))
}

/// The error a derived visitor raises for a repeated field.
pub(crate) fn duplicate(field: &'static str) -> DeError {
    <DeError as serde::de::Error>::duplicate_field(field)
}

/// The error a derived visitor raises for an absent required field.
pub(crate) fn missing(field: &'static str) -> DeError {
    <DeError as serde::de::Error>::missing_field(field)
}

/// The XML version a declaration sets.
pub(crate) fn declared_version(decl: &BytesDecl<'_>) -> Result<XmlVersion, DeError> {
    decl.xml_version().map_err(DeError::InvalidXml)
}

/// Whether text normalization differs between XML 1.0 and 1.1 for these
/// bytes (NEL or LINE SEPARATOR present).
pub(crate) fn version_sensitive(bytes: &[u8]) -> bool {
    bytes
        .windows(2)
        .any(|pair| pair == [0xC2, 0x85] || pair == [0xE2, 0x80])
}

/// One text run: consecutive text, CDATA and references, as serde
/// concatenates them.
#[derive(Default)]
pub(crate) struct TextRun {
    /// The concatenated content.
    pub(crate) buf: String,
}

impl TextRun {
    /// Forget the current run, keeping the allocation.
    pub(crate) fn clear(&mut self) {
        self.buf.clear();
    }

    /// Append a text event.
    pub(crate) fn push_text(&mut self, text: &BytesText<'_>, version: XmlVersion) {
        self.buf.push_str(&text.xml_content(version));
    }

    /// Append a CDATA section.
    pub(crate) fn push_cdata(&mut self, cdata: &BytesCData<'_>, version: XmlVersion) {
        self.buf.push_str(&cdata.xml_content(version));
    }

    /// Append the replacement text of a reference; an unknown entity is an
    /// error, as in serde's `resolve_reference`.
    pub(crate) fn push_ref(&mut self, reference: &BytesRef<'_>) -> Result<(), DeError> {
        push_reference(&mut self.buf, reference)
    }

    /// Whether the run holds only XML white space (or nothing).
    pub(crate) fn is_blank(&self) -> bool {
        self.buf.bytes().all(is_xml_space)
    }
}

/// Append the replacement text of `reference` to `out`.
pub(crate) fn push_reference(out: &mut String, reference: &BytesRef<'_>) -> Result<(), DeError> {
    crate::push_general_ref(out, reference).map_err(DeError::InvalidXml)
}

/// Attributes whose raw keys are kept for the duplicate check; an element
/// with more attributes is visited again with quick-xml's checked iterator.
pub(crate) const MAX_TRACKED_ATTRIBUTES: usize = 16;

/// Visit the attributes of `start` in document order with the duplicate
/// check of quick-xml's checked iterator, without its per-element
/// allocation: keys are compared against a fixed array of raw key ranges.
/// Beyond [`MAX_TRACKED_ATTRIBUTES`] attributes, `state` is reset and all
/// attributes are visited again with the checked iterator, so the error,
/// positions included, is the one serde reports.
pub(crate) fn visit_attributes<S: Default>(
    start: &BytesStart<'_>,
    state: &mut S,
    mut visit: impl FnMut(&mut S, Attribute<'_>) -> Result<(), DeError>,
) -> Result<(), DeError> {
    let tag: &str = start;
    let base = tag.as_ptr() as usize;
    let mut keys = [(0usize, 0usize); MAX_TRACKED_ATTRIBUTES];
    for (len, attribute) in start.attributes().with_checks(false).enumerate() {
        let attribute = attribute?;
        let key = attribute.key.as_ref();
        let key_start = key.as_ptr() as usize - base;
        if let Some(&(previous, _)) = keys[..len]
            .iter()
            .find(|&&(from, to)| &tag[from..to] == key)
        {
            return Err(DeError::from(AttrError::Duplicated(key_start, previous)));
        }
        if len == MAX_TRACKED_ATTRIBUTES {
            *state = S::default();
            for attribute in start.attributes() {
                visit(state, attribute?)?;
            }
            return Ok(());
        }
        keys[len] = (key_start, key_start + key.len());
        visit(state, attribute)?;
    }
    Ok(())
}

/// Marker error raised by [`StopAt`] where its data ends.
#[derive(Debug)]
pub(crate) struct PushPoint;

impl fmt::Display for PushPoint {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("set-aside point reached")
    }
}

impl std::error::Error for PushPoint {}

/// A reader over `data` followed by `<` (which ends a trailing text run
/// without starting a new event) and then a [`PushPoint`] error.
pub(crate) struct StopAt<'a> {
    data: &'a [u8],
    position: usize,
}

impl<'a> StopAt<'a> {
    pub(crate) const fn new(data: &'a [u8]) -> Self {
        Self { data, position: 0 }
    }
}

const STOP_SUFFIX: &[u8] = b"<";

impl Read for StopAt<'_> {
    fn read(&mut self, out: &mut [u8]) -> io::Result<usize> {
        let available = self.fill_buf()?;
        let count = available.len().min(out.len());
        out[..count].copy_from_slice(&available[..count]);
        self.consume(count);
        Ok(count)
    }
}

impl BufRead for StopAt<'_> {
    fn fill_buf(&mut self) -> io::Result<&[u8]> {
        if self.position < self.data.len() {
            return Ok(&self.data[self.position..]);
        }
        let suffix = self.position - self.data.len();
        if suffix < STOP_SUFFIX.len() {
            return Ok(&STOP_SUFFIX[suffix..]);
        }
        Err(io::Error::other(PushPoint))
    }

    fn consume(&mut self, amount: usize) {
        self.position += amount;
    }
}

/// Whether `error` is the [`PushPoint`] marker of a [`StopAt`] reader.
pub(crate) fn is_push_point(error: &DeError) -> bool {
    match error {
        DeError::InvalidXml(quick_xml::Error::Io(io)) => {
            io.get_ref().is_some_and(|inner| inner.is::<PushPoint>())
        }
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[derive(Default)]
    struct Seen(Vec<String>);

    fn visit(tag: &str, name_len: usize) -> Result<Vec<String>, String> {
        let start = BytesStart::from_content(tag, name_len);
        let mut seen = Seen::default();
        visit_attributes(&start, &mut seen, |seen, attribute| {
            seen.0.push(attribute.key.as_ref().to_string());
            Ok(())
        })
        .map(|()| seen.0)
        .map_err(|error| error.to_string())
    }

    fn checked(tag: &str, name_len: usize) -> Result<Vec<String>, String> {
        let start = BytesStart::from_content(tag, name_len);
        let mut keys = Vec::new();
        for attribute in start.attributes() {
            let attribute = attribute.map_err(|error| DeError::from(error).to_string())?;
            keys.push(attribute.key.as_ref().to_string());
        }
        Ok(keys)
    }

    #[test]
    fn duplicate_check_matches_the_checked_iterator() {
        let mut tags = Vec::new();
        for count in 1..=20 {
            for duplicate in 0..count {
                let mut attributes: Vec<String> =
                    (0..count).map(|index| format!(" a{index}=\"v\"")).collect();
                attributes.push(format!(" a{duplicate}='w'"));
                tags.push(format!("c{}", attributes.concat()));
                attributes.pop();
                attributes.insert(duplicate, " x:a0=\"p\"".to_string());
                tags.push(format!("c{}", attributes.concat()));
            }
        }
        tags.push("c a=\"1\" b".to_string());
        tags.push("c a=1".to_string());
        tags.push("c a=\"1".to_string());
        for tag in tags {
            assert_eq!(visit(&tag, 1), checked(&tag, 1), "tag {tag:?}");
        }
    }

    #[test]
    fn stop_at_ends_a_trailing_text_run_before_failing() {
        let mut reader = StopAt::new(b"ab");
        let mut out = Vec::new();
        let error = reader.read_to_end(&mut out).unwrap_err();
        assert_eq!(out, b"ab<");
        assert!(error.get_ref().is_some_and(|inner| inner.is::<PushPoint>()));
    }
}
