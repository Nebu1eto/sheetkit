//! Generic XML fragments and retained part text.
//!
//! Typed models cover only part of the OOXML schema. This module holds the
//! shared tools for keeping the rest: [`XmlFragment`] stores one element
//! subtree with its qualified names, [`capture_by_rules`] collects the
//! subtrees that a model does not cover in one pass over a document, and
//! [`PartSource`] keeps the original text of a part next to the state that
//! was parsed from it, so that an unchanged part can be written back verbatim.
//!
//! Comments and processing instructions inside a fragment are dropped, and
//! CDATA sections become text.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::sync::Arc;

use quick_xml::events::{BytesStart, Event};
use quick_xml::{DeError, Reader};
use serde::de::Error as _;
use serde::ser::SerializeMap;
use serde::{Serialize, Serializer};

/// Deepest element nesting accepted for captured fragments, counting the
/// document root as level 1. The cap bounds the recursive [`XmlFragment`]
/// serialize, clone, compare, and drop paths.
pub const MAX_FRAGMENT_DEPTH: usize = 128;

/// Bytes that [`XmlFragment::retained_bytes`] counts for every node.
const NODE_BYTES: usize = 48;

/// How [`capture_fragment`] and [`capture_by_rules`] read a subtree.
#[derive(Debug, Clone, Copy)]
pub struct CaptureOptions {
    /// Deepest accepted element level, counting the document root as level 1.
    /// Values above [`MAX_FRAGMENT_DEPTH`] risk exhausting the stack.
    pub max_depth: usize,
    /// Keep whitespace-only text nodes. `false` reproduces the table reader.
    /// When set, line ends in text are also normalized to `\n` as XML 1.0
    /// section 2.11 requires; the table reader keeps them as written.
    pub keep_whitespace_text: bool,
}

/// A generic XML element preserved with its qualified names intact.
///
/// When serialized through serde, the element name comes from the enclosing
/// field or, for list items written by a custom serializer, from
/// [`XmlFragment::name`].
#[derive(Debug, Clone, PartialEq, Default)]
pub struct XmlFragment {
    /// Qualified element name.
    pub name: String,
    /// Qualified attribute names with unescaped values, in source order.
    pub attributes: Vec<(String, String)>,
    /// Child elements and text, in source order.
    pub children: Vec<XmlFragmentChild>,
}

/// Content of an [`XmlFragment`].
#[derive(Debug, Clone, PartialEq)]
pub enum XmlFragmentChild {
    /// A child element.
    Element(XmlFragment),
    /// Unescaped character data.
    Text(String),
}

impl XmlFragment {
    /// The element name without its namespace prefix.
    pub fn local_name(&self) -> &str {
        local_name(&self.name)
    }

    /// The value of the attribute with this qualified name.
    pub fn attr(&self, qualified: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(name, _)| name == qualified)
            .map(|(_, value)| value.as_str())
    }

    /// Set the attribute with this qualified name, appending it when absent.
    pub fn set_attr(&mut self, qualified: &str, value: String) {
        match self
            .attributes
            .iter_mut()
            .find(|(name, _)| name == qualified)
        {
            Some((_, current)) => *current = value,
            None => self.attributes.push((qualified.to_string(), value)),
        }
    }

    /// The direct child elements with this local name, in order.
    pub fn children_named<'a>(&'a self, local: &'a str) -> impl Iterator<Item = &'a XmlFragment> {
        self.children.iter().filter_map(move |child| match child {
            XmlFragmentChild::Element(element) if element.local_name() == local => Some(element),
            _ => None,
        })
    }

    /// Call `visit` on this element and every descendant element, parents
    /// before their children.
    pub fn for_each_mut(&mut self, visit: &mut dyn FnMut(&mut XmlFragment)) {
        visit(self);
        for child in &mut self.children {
            if let XmlFragmentChild::Element(element) = child {
                element.for_each_mut(visit);
            }
        }
    }

    /// Approximate memory held by the subtree: 48 bytes for every element,
    /// attribute, and text node plus the length of all names, values, and text.
    pub fn retained_bytes(&self) -> usize {
        let attributes: usize = self.attributes.iter().map(attribute_bytes).sum();
        let children: usize = self
            .children
            .iter()
            .map(|child| match child {
                XmlFragmentChild::Element(element) => element.retained_bytes(),
                XmlFragmentChild::Text(text) => NODE_BYTES + text.len(),
            })
            .sum();
        NODE_BYTES + self.name.len() + attributes + children
    }

    /// Append the element as XML, escaping text and attribute values the same
    /// way as the serde serializer.
    pub fn write_xml(&self, out: &mut String) {
        out.push('<');
        out.push_str(&self.name);
        for (name, value) in &self.attributes {
            out.push(' ');
            out.push_str(name);
            out.push_str("=\"");
            push_escaped(out, value, true);
            out.push('"');
        }
        if self.children.is_empty() {
            out.push_str("/>");
            return;
        }
        out.push('>');
        for child in &self.children {
            match child {
                XmlFragmentChild::Element(element) => element.write_xml(out),
                XmlFragmentChild::Text(text) => push_escaped(out, text, false),
            }
        }
        out.push_str("</");
        out.push_str(&self.name);
        out.push('>');
    }

    /// The element as an XML string; see [`XmlFragment::write_xml`].
    pub fn to_xml_string(&self) -> String {
        let mut out = String::new();
        self.write_xml(&mut out);
        out
    }
}

impl Serialize for XmlFragment {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut map = serializer.serialize_map(None)?;
        for (name, value) in &self.attributes {
            map.serialize_entry(&format!("@{name}"), value)?;
        }
        for child in &self.children {
            match child {
                XmlFragmentChild::Element(element) => {
                    map.serialize_entry(&element.name, element)?
                }
                XmlFragmentChild::Text(text) => map.serialize_entry("$text", text)?,
            }
        }
        map.end()
    }
}

/// What [`XmlFragment::retained_bytes`] counts for one attribute.
fn attribute_bytes((name, value): &(String, String)) -> usize {
    NODE_BYTES + name.len() + value.len()
}

/// Charge attributes that are added to a captured fragment against the active
/// [element budget](crate::element_budget), before the fragment gets them.
/// Fails when the budget is exhausted.
pub(crate) fn charge_attributes(attributes: &[(String, String)]) -> Result<(), DeError> {
    let bytes: usize = attributes.iter().map(attribute_bytes).sum();
    if !crate::element_budget::charge(bytes as u64) {
        return Err(crate::element_budget::exhausted());
    }
    Ok(())
}

/// Append `text` with markup characters escaped. Characters that XML parsers
/// normalize (`\r`, and `\n` and `\t` in attributes) become references.
fn push_escaped(out: &mut String, text: &str, attribute: bool) {
    let mut rest = text;
    while let Some(at) = rest.find(|ch: char| match ch {
        '&' | '<' | '>' | '\r' => true,
        '"' | '\n' | '\t' => attribute,
        _ => false,
    }) {
        out.push_str(&rest[..at]);
        out.push_str(match rest.as_bytes()[at] {
            b'&' => "&amp;",
            b'<' => "&lt;",
            b'>' => "&gt;",
            b'"' => "&quot;",
            b'\r' => "&#13;",
            b'\n' => "&#10;",
            _ => "&#9;",
        });
        rest = &rest[at + 1..];
    }
    out.push_str(rest);
}

/// In-scope namespace declarations while walking a document.
///
/// Push every open element and pop it at its end tag; empty elements need
/// neither unless their own declarations matter.
#[derive(Debug, Clone, Default)]
pub struct NamespaceScope {
    /// Declarations per open element as prefix to URI, `""` being the default
    /// namespace.
    frames: Vec<BTreeMap<String, String>>,
}

impl NamespaceScope {
    /// A scope with one frame that holds the given prefix declarations.
    pub(crate) fn from_declarations(
        declarations: impl IntoIterator<Item = (String, String)>,
    ) -> Self {
        Self {
            frames: vec![declarations.into_iter().collect()],
        }
    }

    /// Enter an element. The scope is unchanged when an attribute of `start`
    /// is malformed.
    pub fn push(&mut self, start: &BytesStart<'_>) -> Result<(), DeError> {
        let mut frame = BTreeMap::new();
        for attribute in start.attributes() {
            let attribute = attribute?;
            if let Some(prefix) = declared_prefix(attribute.key.as_ref()) {
                let uri = quick_xml::escape::unescape(&attribute.value)?.into_owned();
                frame.insert(prefix.to_string(), uri);
            }
        }
        self.frames.push(frame);
        Ok(())
    }

    /// Leave the element entered last.
    pub fn pop(&mut self) {
        self.frames.pop();
    }

    /// The URI bound to `prefix`, or to the default namespace for `""`.
    /// `None` when the prefix is unbound or `xmlns=""` removed the default.
    pub fn resolve(&self, prefix: &str) -> Option<&str> {
        self.frames
            .iter()
            .rev()
            .find_map(|frame| frame.get(prefix))
            .map(String::as_str)
            .filter(|uri| !uri.is_empty())
    }
}

/// The part of a qualified name after its last colon.
pub(crate) fn local_name(name: &str) -> &str {
    name.rsplit_once(':').map_or(name, |(_, local)| local)
}

/// The prefix of a qualified name, except the reserved `xml` and `xmlns`.
pub(crate) fn name_prefix(name: &str) -> Option<&str> {
    name.split_once(':')
        .map(|(prefix, _)| prefix)
        .filter(|prefix| *prefix != "xmlns" && *prefix != "xml")
}

/// The prefix that a namespace declaration attribute binds, `""` for `xmlns`.
fn declared_prefix(attribute: &str) -> Option<&str> {
    if attribute == "xmlns" {
        Some("")
    } else {
        attribute.strip_prefix("xmlns:")
    }
}

/// Read the attributes of `start` as qualified names and unescaped values,
/// optionally only those with a prefixed name.
pub(crate) fn read_attributes(
    start: &BytesStart<'_>,
    prefixed_only: bool,
) -> Result<Vec<(String, String)>, DeError> {
    let mut attributes = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute?;
        let key = attribute.key.as_ref().to_owned();
        if prefixed_only && !key.contains(':') {
            continue;
        }
        attributes.push((
            key,
            quick_xml::escape::unescape(&attribute.value)?.into_owned(),
        ));
    }
    Ok(attributes)
}

fn new_fragment(start: &BytesStart<'_>) -> Result<XmlFragment, DeError> {
    Ok(XmlFragment {
        name: start.name().as_ref().to_owned(),
        attributes: read_attributes(start, false)?,
        children: Vec::new(),
    })
}

fn depth_message(max_depth: usize) -> String {
    format!("XML fragment nests elements deeper than {max_depth} levels")
}

fn check_depth(depth: usize, options: CaptureOptions) -> Result<(), DeError> {
    if depth > options.max_depth {
        return Err(DeError::custom(depth_message(options.max_depth)));
    }
    Ok(())
}

/// Whether `error` reports that a capture exceeded `max_depth`.
pub(crate) fn is_depth_error(error: &DeError, max_depth: usize) -> bool {
    matches!(error, DeError::Custom(message) if *message == depth_message(max_depth))
}

/// Read the subtree that `start` opens. `depth` is the element's own depth,
/// counting the document root as level 1; `empty` tells whether `start` came
/// from a self-closing tag.
///
/// The finished fragment is charged once against the active
/// [element budget](crate::element_budget). Fails when the XML is malformed,
/// when an element nests deeper than the limit in `options`, or when the
/// budget is exhausted.
pub fn capture_fragment(
    reader: &mut Reader<&[u8]>,
    start: &BytesStart<'_>,
    empty: bool,
    depth: usize,
    options: CaptureOptions,
) -> Result<XmlFragment, DeError> {
    check_depth(depth, options)?;
    let mut fragment = new_fragment(start)?;
    if !empty {
        read_content(reader, &mut fragment, depth, options)?;
    }
    if !crate::element_budget::charge(fragment.retained_bytes() as u64) {
        return Err(crate::element_budget::exhausted());
    }
    Ok(fragment)
}

/// Read the content of `fragment` up to its end tag without recursion.
fn read_content(
    reader: &mut Reader<&[u8]>,
    fragment: &mut XmlFragment,
    depth: usize,
    options: CaptureOptions,
) -> Result<(), DeError> {
    // Open elements enclosing `fragment`, outermost first.
    let mut ancestors: Vec<XmlFragment> = Vec::new();
    // Text and entity references arrive as separate events; merge each run
    // so that it becomes one text child, as a single unescaped text node.
    let mut text = String::new();
    loop {
        let event = reader.read_event()?;
        match event {
            Event::Text(ref part) => {
                if options.keep_whitespace_text {
                    text.push_str(&part.xml10_content());
                } else {
                    text.push_str(part);
                }
                continue;
            }
            Event::GeneralRef(ref reference) => {
                crate::push_general_ref(&mut text, reference)?;
                continue;
            }
            _ => {}
        }
        if !text.is_empty() && (options.keep_whitespace_text || !text.trim().is_empty()) {
            fragment.children.push(XmlFragmentChild::Text(text.clone()));
        }
        text.clear();
        match event {
            Event::Start(child) => {
                check_depth(depth + ancestors.len() + 1, options)?;
                let child = new_fragment(&child)?;
                ancestors.push(std::mem::replace(fragment, child));
            }
            Event::Empty(child) => {
                check_depth(depth + ancestors.len() + 1, options)?;
                let element = new_fragment(&child)?;
                fragment.children.push(XmlFragmentChild::Element(element));
            }
            Event::CData(data) => {
                let text = if options.keep_whitespace_text {
                    data.xml10_content().into_owned()
                } else {
                    data.into_inner().into_owned()
                };
                fragment.children.push(XmlFragmentChild::Text(text));
            }
            Event::End(_) => match ancestors.pop() {
                Some(parent) => {
                    let finished = std::mem::replace(fragment, parent);
                    fragment.children.push(XmlFragmentChild::Element(finished));
                }
                None => return Ok(()),
            },
            Event::Eof => return Err(DeError::UnexpectedEof),
            _ => {}
        }
    }
}

/// Make `fragment` self-contained, so that it can be written below a root
/// that declares only `destination_default_ns`.
///
/// Every prefix that the fragment uses outside its own declarations is
/// declared on its root with the URI bound in `scope`; prefixes unbound there
/// are left alone. Used prefixes are those of element and attribute names,
/// except `xml` and `xmlns`, and those listed in the values of markup
/// compatibility attributes such as `mc:Choice/@Requires`. A default
/// namespace declaration is added when unprefixed elements rely on an in-scope
/// default that differs from `destination_default_ns`.
///
/// The added declarations are charged against the active
/// [element budget](crate::element_budget), because every fragment repeats
/// those that the document makes once. Fails, with `fragment` unchanged, when
/// the budget is exhausted.
pub fn localize_fragment(
    fragment: &mut XmlFragment,
    scope: &NamespaceScope,
    destination_default_ns: &str,
) -> Result<(), DeError> {
    let mut unbound = BTreeSet::new();
    collect_unbound_prefixes(fragment, &mut HashMap::new(), &mut unbound);
    let missing: Vec<(String, String)> = unbound
        .into_iter()
        .filter_map(|prefix| {
            if prefix.is_empty() {
                let uri = scope.resolve("").unwrap_or("");
                (uri != destination_default_ns).then(|| ("xmlns".to_string(), uri.to_string()))
            } else {
                let uri = scope.resolve(prefix)?;
                Some((format!("xmlns:{prefix}"), uri.to_string()))
            }
        })
        .collect();
    charge_attributes(&missing)?;
    fragment.attributes.extend(missing);
    Ok(())
}

/// Collect the prefixes used in `fragment` where neither the element nor an
/// ancestor in the fragment declares them; `""` stands for an unprefixed
/// element. `declared` counts the declarations of the open elements.
fn collect_unbound_prefixes<'a>(
    fragment: &'a XmlFragment,
    declared: &mut HashMap<&'a str, u32>,
    unbound: &mut BTreeSet<&'a str>,
) {
    let declarations = || {
        fragment
            .attributes
            .iter()
            .filter_map(|(name, _)| declared_prefix(name))
    };
    for prefix in declarations() {
        *declared.entry(prefix).or_default() += 1;
    }

    let mut used = |prefix: &'a str| {
        if declared.get(prefix).is_none_or(|count| *count == 0) {
            unbound.insert(prefix);
        }
    };
    if fragment.name.contains(':') {
        name_prefix(&fragment.name).into_iter().for_each(&mut used);
    } else {
        used("");
    }
    for (name, value) in &fragment.attributes {
        name_prefix(name).into_iter().for_each(&mut used);
        if lists_prefixes(fragment.local_name(), name) {
            for item in value.split_whitespace() {
                used(item.split_once(':').map_or(item, |(prefix, _)| prefix));
            }
        }
    }

    for child in &fragment.children {
        if let XmlFragmentChild::Element(element) = child {
            collect_unbound_prefixes(element, declared, unbound);
        }
    }
    for prefix in declarations() {
        if let Some(count) = declared.get_mut(prefix) {
            *count -= 1;
        }
    }
}

/// Whether an attribute of `element` holds a list of namespace prefixes or
/// prefixed names (markup compatibility, ECMA-376 Part 3).
fn lists_prefixes(element: &str, attribute: &str) -> bool {
    match name_prefix(attribute) {
        None => element == "Choice" && attribute == "Requires",
        Some(_) => matches!(
            local_name(attribute),
            "Ignorable"
                | "MustUnderstand"
                | "ProcessContent"
                | "PreserveElements"
                | "PreserveAttributes"
        ),
    }
}

/// Which local element names a [`CaptureRule`] matches.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NameMatch {
    /// Exactly this name.
    Exact(&'static str),
    /// Every name that is not listed.
    AnyExcept(&'static [&'static str]),
}

impl NameMatch {
    fn matches(self, name: &str) -> bool {
        match self {
            Self::Exact(expected) => expected == name,
            Self::AnyExcept(excluded) => !excluded.contains(&name),
        }
    }
}

/// Selects the elements that [`capture_by_rules`] collects.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CaptureRule {
    /// Caller-defined identifier, returned as [`Captured::rule`].
    pub id: u16,
    /// Local names of the ancestors, from the document root down.
    pub parents: &'static [&'static str],
    /// Local name of the element itself.
    pub name: NameMatch,
}

/// One subtree collected by [`capture_by_rules`].
#[derive(Debug, Clone, PartialEq)]
pub struct Captured {
    /// The [`CaptureRule::id`] that matched.
    pub rule: u16,
    /// Zero-based ordinal of each ancestor among its same-named siblings,
    /// outermost first (root excluded). Lets the caller attach a fragment to
    /// the n-th list item.
    pub ordinals: Vec<u32>,
    /// Local name of the previous sibling element, if any.
    pub preceding: Option<String>,
    /// The subtree, already localized.
    pub fragment: XmlFragment,
}

/// An open element on the path of at least one rule.
struct OpenElement {
    name: &'static str,
    ordinal: u32,
    /// How many children with a name that a rule descends into were seen.
    child_counts: Vec<(&'static str, u32)>,
    preceding: Option<String>,
}

/// Walk a whole document once and collect the subtrees that `rules` select,
/// in document order.
///
/// Names are compared without prefixes. The first matching rule wins. Subtrees
/// whose local name is in `skip` (for example `sheetData`) and subtrees that
/// no rule reaches are passed over without building anything, whatever their
/// depth. The walk ends with the root element. Each fragment is read with
/// [`capture_fragment`] and localized for `destination_default_ns` with
/// [`localize_fragment`]; the errors are those of [`capture_fragment`].
pub fn capture_by_rules(
    xml: &[u8],
    rules: &[CaptureRule],
    skip: &[&'static str],
    options: CaptureOptions,
    destination_default_ns: &str,
) -> Result<Vec<Captured>, DeError> {
    let mut reader = Reader::from_reader(xml);
    let mut scope = NamespaceScope::default();
    let mut open: Vec<OpenElement> = Vec::new();
    let mut captured = Vec::new();
    loop {
        let (start, empty) = match reader.read_event()? {
            Event::Start(start) => (start, false),
            Event::Empty(start) => (start, true),
            Event::End(_) => {
                open.pop();
                scope.pop();
                if open.is_empty() {
                    break;
                }
                continue;
            }
            Event::Eof if open.is_empty() => break,
            Event::Eof => return Err(DeError::UnexpectedEof),
            _ => continue,
        };
        let qualified = start.name();
        let name = local_name(qualified.as_ref());
        let on_path = |rule: &&CaptureRule| {
            rule.parents.len() >= open.len()
                && rule.parents.iter().zip(&open).all(|(p, o)| *p == o.name)
        };
        let mut entered = None;
        if skip.contains(&name) {
            skip_content(&mut reader, empty)?;
        } else if let Some(rule) = rules
            .iter()
            .filter(on_path)
            .find(|rule| rule.parents.len() == open.len() && rule.name.matches(name))
        {
            let mut fragment =
                capture_fragment(&mut reader, &start, empty, open.len() + 1, options)?;
            localize_fragment(&mut fragment, &scope, destination_default_ns)?;
            captured.push(Captured {
                rule: rule.id,
                ordinals: open.iter().skip(1).map(|element| element.ordinal).collect(),
                preceding: open.last().and_then(|parent| parent.preceding.clone()),
                fragment,
            });
        } else if let Some(step) = rules
            .iter()
            .filter(on_path)
            .filter_map(|rule| rule.parents.get(open.len()))
            .find(|step| **step == name)
        {
            let ordinal = open
                .last_mut()
                .map_or(0, |parent| parent.next_ordinal(step));
            if !empty {
                scope.push(&start)?;
                entered = Some(OpenElement {
                    name: step,
                    ordinal,
                    child_counts: Vec::new(),
                    preceding: None,
                });
            }
        } else {
            skip_content(&mut reader, empty)?;
        }

        if let Some(parent) = open.last_mut() {
            let preceding = parent.preceding.get_or_insert_default();
            preceding.clear();
            preceding.push_str(name);
        }
        open.extend(entered);
        if open.is_empty() {
            break;
        }
    }
    Ok(captured)
}

impl OpenElement {
    /// The ordinal of the next child named `name`.
    fn next_ordinal(&mut self, name: &'static str) -> u32 {
        match self.child_counts.iter_mut().find(|(n, _)| *n == name) {
            Some((_, count)) => {
                *count += 1;
                *count - 1
            }
            None => {
                self.child_counts.push((name, 1));
                0
            }
        }
    }
}

/// Pass over the content of the element whose start tag was read last.
fn skip_content(reader: &mut Reader<&[u8]>, empty: bool) -> Result<(), DeError> {
    let mut depth = usize::from(!empty);
    while depth > 0 {
        match reader.read_event()? {
            Event::Start(_) => depth += 1,
            Event::End(_) => depth -= 1,
            Event::Eof => return Err(DeError::UnexpectedEof),
            _ => {}
        }
    }
    Ok(())
}

/// Original part text and the parsed state it corresponds to.
///
/// Always compares equal so it never affects the owner's `PartialEq`;
/// `Debug` prints only the length of the text.
#[derive(Clone)]
pub struct PartSource<T>(Option<Arc<(String, T)>>);

impl<T> Default for PartSource<T> {
    fn default() -> Self {
        Self(None)
    }
}

impl<T> PartialEq for PartSource<T> {
    fn eq(&self, _other: &Self) -> bool {
        true
    }
}

impl<T> std::fmt::Debug for PartSource<T> {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_tuple("PartSource")
            .field(&self.0.as_ref().map(|source| source.0.len()))
            .finish()
    }
}

impl<T: PartialEq> PartSource<T> {
    /// Remember that `xml` parsed to `snapshot`.
    pub fn new(xml: String, snapshot: T) -> Self {
        Self(Some(Arc::new((xml, snapshot))))
    }

    /// The original text when `current` still equals the snapshot.
    pub fn unchanged<'a>(&'a self, current: &T) -> Option<&'a str> {
        let (xml, snapshot) = &**self.0.as_ref()?;
        (current == snapshot).then_some(xml.as_str())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::element_budget::{violation, ElementBudgetScope};

    const MAIN: &str = "urn:main";
    const OPTIONS: CaptureOptions = CaptureOptions {
        max_depth: MAX_FRAGMENT_DEPTH,
        keep_whitespace_text: false,
    };

    fn capture(xml: &str, rules: &[CaptureRule]) -> Vec<Captured> {
        capture_by_rules(xml.as_bytes(), rules, &["data"], OPTIONS, MAIN).unwrap()
    }

    fn capture_whole(xml: &str, options: CaptureOptions) -> XmlFragment {
        let rules = [CaptureRule {
            id: 0,
            parents: &[],
            name: NameMatch::AnyExcept(&[]),
        }];
        let mut captured = capture_by_rules(xml.as_bytes(), &rules, &[], options, "").unwrap();
        assert_eq!(captured.len(), 1);
        captured.remove(0).fragment
    }

    fn summary(captured: &[Captured]) -> Vec<(u16, &[u32], Option<&str>, String)> {
        captured
            .iter()
            .map(|c| {
                (
                    c.rule,
                    c.ordinals.as_slice(),
                    c.preceding.as_deref(),
                    c.fragment.to_xml_string(),
                )
            })
            .collect()
    }

    const NESTED: CaptureRule = CaptureRule {
        id: 7,
        parents: &["root", "list", "item"],
        name: NameMatch::Exact("ext"),
    };

    #[test]
    fn nested_rule_reports_ordinals_and_preceding_sibling() {
        let xml = r#"<?xml version="1.0"?><root xmlns="urn:main">
            <ext/><list/>
            <list><item/><other/><item><ext n="1"/><x/><ext n="2"><v>t</v></ext></item></list>
            <list><item><deep><ext/></deep></item><item/><item><ext n="3"/></item></list>
        </root>"#;
        assert_eq!(
            summary(&capture(xml, &[NESTED])),
            [
                (7, &[1, 1][..], None, r#"<ext n="1"/>"#.to_string()),
                (
                    7,
                    &[1, 1],
                    Some("x"),
                    r#"<ext n="2"><v>t</v></ext>"#.to_string()
                ),
                (7, &[2, 2], None, r#"<ext n="3"/>"#.to_string()),
            ]
        );
    }

    #[test]
    fn any_except_captures_the_rest_and_never_the_skip_list() {
        let rules = [
            CaptureRule {
                id: 1,
                parents: &["root"],
                name: NameMatch::Exact("special"),
            },
            CaptureRule {
                id: 2,
                parents: &["root"],
                name: NameMatch::AnyExcept(&["known", "list"]),
            },
            NESTED,
        ];
        let xml = r#"<root xmlns="urn:main"><known><a/></known><data><a/><special/></data><a/><special/><list><item><ext/></item></list><b/></root>"#;
        assert_eq!(
            summary(&capture(xml, &rules)),
            [
                (2, &[][..], Some("data"), "<a/>".to_string()),
                (1, &[], Some("a"), "<special/>".to_string()),
                (7, &[0, 0], None, "<ext/>".to_string()),
                (2, &[], Some("list"), "<b/>".to_string()),
            ]
        );
    }

    #[test]
    fn prefixed_root_matches_and_fragments_declare_their_prefixes() {
        let xml = r#"<x:root xmlns:x="urn:main" xmlns:r="urn:rel" xmlns:unused="urn:u"><x:list><x:item><x:ext r:id="rId1"/></x:item></x:list></x:root>"#;
        assert_eq!(
            summary(&capture(xml, &[NESTED])),
            [(
                7,
                &[0, 0][..],
                None,
                r#"<x:ext r:id="rId1" xmlns:r="urn:rel" xmlns:x="urn:main"/>"#.to_string()
            )]
        );
    }

    #[test]
    fn default_namespace_is_declared_only_when_it_differs() {
        let xml = r#"<root xmlns="urn:main"><list><item xmlns="urn:other"><ext/></item><item xmlns=""><ext/></item><item xmlns="urn:other"><ext xmlns="urn:main"/></item><item><ext/></item></list></root>"#;
        let captured = capture(xml, &[NESTED]);
        let written: Vec<String> = captured
            .iter()
            .map(|c| c.fragment.to_xml_string())
            .collect();
        assert_eq!(
            written,
            [
                r#"<ext xmlns="urn:other"/>"#,
                r#"<ext xmlns=""/>"#,
                r#"<ext xmlns="urn:main"/>"#,
                "<ext/>",
            ]
        );
    }

    #[test]
    fn localize_covers_uses_outside_a_nested_declaration() {
        let xml = r#"<root xmlns="urn:main" xmlns:a="urn:a" xmlns:b="urn:b"><list><item><ext><a:in xmlns:a="urn:inner"/><a:out/><b:in xmlns:b="urn:b2"/></ext></item></list></root>"#;
        let captured = capture(xml, &[NESTED]);
        assert_eq!(
            captured[0].fragment.attributes,
            [("xmlns:a".to_string(), "urn:a".to_string())]
        );
    }

    #[test]
    fn localize_declares_markup_compatibility_prefixes() {
        let xml = r#"<root xmlns="urn:main" xmlns:mc="urn:mc" xmlns:p="urn:p" xmlns:q="urn:q" xmlns:s="urn:s"><list><item><ext mc:Ignorable="q"><mc:Choice Requires="p"/><other Requires="s"/></ext></item></list></root>"#;
        let captured = capture(xml, &[NESTED]);
        let declared: Vec<&str> = captured[0]
            .fragment
            .attributes
            .iter()
            .filter_map(|(name, _)| declared_prefix(name))
            .collect();
        assert_eq!(declared, ["mc", "p", "q"]);
    }

    #[test]
    fn depth_limit_applies_to_fragments_only() {
        let options = CaptureOptions {
            max_depth: 5,
            keep_whitespace_text: false,
        };
        let nested = |inner: &str| {
            format!(
                r#"<root xmlns="urn:main"><u><u><u><u><u/></u></u></u></u><list><item><ext>{inner}</ext></item></list></root>"#
            )
        };
        let run = |xml: String| capture_by_rules(xml.as_bytes(), &[NESTED], &[], options, MAIN);
        assert_eq!(run(nested("<a/>")).unwrap().len(), 1);
        for inner in ["<a><b/></a>", "<a><b></b></a>"] {
            let error = run(nested(inner)).unwrap_err();
            assert!(matches!(error, DeError::Custom(_)));
            assert!(
                error.to_string().contains("deeper than 5 levels"),
                "{error}"
            );
        }
    }

    #[test]
    fn exhausted_budget_is_refused_like_a_typed_list() {
        let xml =
            r#"<root xmlns="urn:main"><list><item><ext n="1">text</ext></item></list></root>"#;
        let bytes = capture(xml, &[NESTED])[0].fragment.retained_bytes();
        assert_eq!(bytes, 3 * 48 + "extn1text".len());

        let run = || capture_by_rules(xml.as_bytes(), &[NESTED], &[], OPTIONS, MAIN);
        {
            let _scope = ElementBudgetScope::enter(bytes as u64);
            assert!(run().is_ok());
            assert!(violation().is_none());
        }
        let _scope = ElementBudgetScope::enter(bytes as u64 - 1);
        let error = run().unwrap_err();
        assert_eq!(error.to_string(), "typed XML element budget exceeded");
        assert!(violation().is_some());
    }

    #[test]
    fn inherited_declarations_are_charged_before_a_fragment_is_kept() {
        let xml = r#"<root xmlns="urn:main" xmlns:v="urn:vendor"><list><item><v:ext/></item></list></root>"#;
        let bytes = capture(xml, &[NESTED])[0].fragment.retained_bytes();
        assert_eq!(bytes, 2 * 48 + "v:extxmlns:vurn:vendor".len());

        let run = || capture_by_rules(xml.as_bytes(), &[NESTED], &[], OPTIONS, MAIN);
        {
            let _scope = ElementBudgetScope::enter(bytes as u64);
            assert!(run().is_ok());
            assert!(violation().is_none());
        }
        let _scope = ElementBudgetScope::enter(bytes as u64 - 1);
        let error = run().unwrap_err();
        assert_eq!(error.to_string(), "typed XML element budget exceeded");
        assert_eq!(violation().unwrap().observed, bytes as u64);
    }

    #[test]
    fn whitespace_text_is_kept_on_request() {
        let xml = "<t> <r>a\r\nb&#13;</r><r><![CDATA[ <x> ]]></r></t>";
        let keep = CaptureOptions {
            keep_whitespace_text: true,
            ..OPTIONS
        };
        assert_eq!(
            capture_whole(xml, keep).to_xml_string(),
            "<t> <r>a\nb&#13;</r><r> &lt;x&gt; </r></t>"
        );
        assert_eq!(
            capture_whole(xml, OPTIONS).to_xml_string(),
            "<t><r>a&#13;\nb&#13;</r><r> &lt;x&gt; </r></t>"
        );
    }

    #[test]
    fn write_xml_matches_the_serde_serializer() {
        let xml = r#"<a p="1 &lt;&gt;&amp;&quot;'&#9;&#10;&#13;"><b/><c>x &lt;&gt;&amp;"'&#9;&#10;&#13;</c>tail</a>"#;
        let fragment = capture_whole(xml, OPTIONS);
        assert_eq!(
            fragment.to_xml_string(),
            quick_xml::se::to_string_with_root("a", &fragment).unwrap()
        );
        assert_eq!(capture_whole(&fragment.to_xml_string(), OPTIONS), fragment);
    }

    #[test]
    fn walk_ends_with_the_root_and_rejects_a_truncated_document() {
        let item = "<root><list><item><ext/></item>";
        let complete = format!("{item}</list></root> <&");
        assert_eq!(capture(&complete, &[NESTED]).len(), 1);
        for truncated in [item.to_string(), format!("{item}<other>")] {
            let result = capture_by_rules(truncated.as_bytes(), &[NESTED], &[], OPTIONS, MAIN);
            assert!(result.is_err(), "{truncated}");
        }
    }

    #[test]
    fn accessors_edit_and_visit_the_tree() {
        let mut fragment =
            capture_whole(r#"<x:a id="1"><x:b/><c><b k="v"/></c><b/></x:a>"#, OPTIONS);
        assert_eq!(fragment.local_name(), "a");
        assert_eq!(fragment.children_named("b").count(), 2);
        fragment.set_attr("id", "2".to_string());
        fragment.set_attr("new", "3".to_string());
        assert_eq!(fragment.attr("id"), Some("2"));
        assert_eq!(fragment.attr("new"), Some("3"));
        assert_eq!(fragment.attr("absent"), None);

        let mut visited = Vec::new();
        fragment.for_each_mut(&mut |element| visited.push(element.name.clone()));
        assert_eq!(visited, ["x:a", "x:b", "c", "b", "b"]);
    }

    #[test]
    fn part_source_returns_the_text_only_while_unchanged() {
        let source = PartSource::new("<a/>".to_string(), 1);
        assert_eq!(source.unchanged(&1), Some("<a/>"));
        assert_eq!(source.unchanged(&2), None);
        assert_eq!(PartSource::default().unchanged(&1), None);
        assert_eq!(source, PartSource::default());
        assert_eq!(format!("{source:?}"), "PartSource(Some(4))");
    }
}
