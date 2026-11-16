//! Namespace resolution with constant-time prefix lookups.
//!
//! quick-xml's `NsReader` resolves a name by scanning every namespace
//! declaration in scope, so a part that declares many prefixes (on one
//! element or across deep nesting) makes every lookup linear in their count.
//! [`NamespaceResolver`] keeps one binding stack per prefix instead. It is
//! driven by the events of a plain `quick_xml::Reader` and returns the same
//! results and declaration errors as `NsReader`. Unlike `NsReader`, it
//! does not cap the number of bindings in scope, because lookups stay
//! constant-time however many are declared.

use std::collections::HashMap;

use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{
    LocalName, Namespace, NamespaceError, Prefix, PrefixDeclaration, QName, ResolveResult,
};

/// Namespace permanently bound to the `xml` prefix.
const XML_NAMESPACE: &str = "http://www.w3.org/XML/1998/namespace";
/// Namespace permanently bound to the `xmlns` prefix.
const XMLNS_NAMESPACE: &str = "http://www.w3.org/2000/xmlns/";

/// Tracks namespace declarations of open elements.
///
/// Call [`NamespaceResolver::observe`] with every event in reading order,
/// then resolve names of the most recent event. As with `NsReader`, an
/// `Empty` or `End` event's scope stays open until the next event is
/// observed, so its own name still resolves against its declarations.
#[derive(Debug, Default)]
pub struct NamespaceResolver {
    /// In-scope bindings per prefix (empty for the default namespace),
    /// innermost last. An empty namespace records an undeclaration.
    bindings: HashMap<String, Vec<String>>,
    /// Prefixes declared by open elements, in declaration order.
    declared: Vec<String>,
    /// Start offset into `declared` for each open element.
    scopes: Vec<usize>,
    /// Whether the scope of the last `Empty` or `End` event is still open.
    pending_pop: bool,
}

impl NamespaceResolver {
    /// Create a resolver with no declarations in scope.
    pub fn new() -> Self {
        Self::default()
    }

    /// Update the scopes for `event`, the event just read.
    ///
    /// Fails like `NsReader` when an element binds a reserved prefix or
    /// namespace incorrectly.
    pub fn observe(&mut self, event: &Event<'_>) -> Result<(), quick_xml::Error> {
        if std::mem::take(&mut self.pending_pop) {
            self.pop();
        }
        match event {
            Event::Start(start) => self.push(start),
            Event::Empty(start) => {
                self.pending_pop = true;
                self.push(start)
            }
            Event::End(_) => {
                self.pending_pop = true;
                Ok(())
            }
            _ => Ok(()),
        }
    }

    /// Resolve an element name; unprefixed names use the default namespace.
    pub fn resolve_element<'n>(&self, name: QName<'n>) -> (ResolveResult<'_>, LocalName<'n>) {
        let (local_name, prefix) = name.decompose();
        (self.resolve_prefix(prefix, true), local_name)
    }

    /// Resolve an attribute name; unprefixed names are never bound.
    pub fn resolve_attribute<'n>(&self, name: QName<'n>) -> (ResolveResult<'_>, LocalName<'n>) {
        let (local_name, prefix) = name.decompose();
        (self.resolve_prefix(prefix, false), local_name)
    }

    fn push(&mut self, start: &BytesStart<'_>) -> Result<(), quick_xml::Error> {
        self.scopes.push(self.declared.len());
        if !start.attributes_raw().contains("xmlns") {
            return Ok(());
        }
        for attribute in start.attributes().with_checks(false) {
            let Ok(attribute) = attribute else {
                break;
            };
            let namespace: &str = &attribute.value;
            let prefix = match attribute.key.as_namespace_binding() {
                Some(PrefixDeclaration::Default) => String::new(),
                Some(PrefixDeclaration::Named("xml")) => {
                    if namespace != XML_NAMESPACE {
                        return Err(
                            NamespaceError::InvalidXmlPrefixBind(namespace.to_owned()).into()
                        );
                    }
                    continue;
                }
                Some(PrefixDeclaration::Named("xmlns")) => {
                    return Err(NamespaceError::InvalidXmlnsPrefixBind(namespace.to_owned()).into());
                }
                Some(PrefixDeclaration::Named(prefix)) => {
                    if namespace == XML_NAMESPACE {
                        return Err(NamespaceError::InvalidPrefixForXml(prefix.to_owned()).into());
                    }
                    if namespace == XMLNS_NAMESPACE {
                        return Err(NamespaceError::InvalidPrefixForXmlns(prefix.to_owned()).into());
                    }
                    prefix.to_owned()
                }
                None => continue,
            };
            self.bindings
                .entry(prefix.clone())
                .or_default()
                .push(namespace.to_owned());
            self.declared.push(prefix);
        }
        Ok(())
    }

    fn pop(&mut self) {
        let Some(start) = self.scopes.pop() else {
            return;
        };
        for prefix in self.declared.drain(start..) {
            if let Some(stack) = self.bindings.get_mut(&prefix) {
                stack.pop();
                if stack.is_empty() {
                    self.bindings.remove(&prefix);
                }
            }
        }
    }

    fn resolve_prefix(&self, prefix: Option<Prefix<'_>>, use_default: bool) -> ResolveResult<'_> {
        let Some(prefix) = prefix else {
            if !use_default {
                return ResolveResult::Unbound;
            }
            return match self.innermost("") {
                Some(namespace) if !namespace.is_empty() => {
                    ResolveResult::Bound(Namespace(namespace))
                }
                _ => ResolveResult::Unbound,
            };
        };
        let prefix = prefix.into_inner();
        if prefix == "xml" {
            return ResolveResult::Bound(Namespace(XML_NAMESPACE));
        }
        if prefix == "xmlns" {
            return ResolveResult::Bound(Namespace(XMLNS_NAMESPACE));
        }
        match self.innermost(prefix) {
            Some(namespace) if !namespace.is_empty() => ResolveResult::Bound(Namespace(namespace)),
            _ => ResolveResult::Unknown(prefix.to_owned()),
        }
    }

    fn innermost(&self, prefix: &str) -> Option<&str> {
        self.bindings
            .get(prefix)
            .and_then(|stack| stack.last())
            .map(String::as_str)
    }
}

#[cfg(test)]
mod tests {
    use std::time::{Duration, Instant};

    use quick_xml::{NsReader, Reader};

    use super::*;

    /// Resolve every element and attribute of `xml` with both `NsReader`
    /// and [`NamespaceResolver`] and require identical results and errors.
    fn assert_parity(xml: &str) {
        let mut ns_reader = NsReader::from_str(xml);
        let mut reader = Reader::from_str(xml);
        let mut resolver = NamespaceResolver::new();
        loop {
            let expected = ns_reader.read_resolved_event();
            let actual = reader.read_event().and_then(|event| {
                resolver.observe(&event)?;
                Ok(event)
            });
            let (expected_ns, expected_event) = match expected {
                Ok(pair) => pair,
                Err(error) => {
                    assert_eq!(
                        actual.err().map(|error| error.to_string()),
                        Some(error.to_string())
                    );
                    return;
                }
            };
            let event = actual.unwrap();
            assert_eq!(event, expected_event);
            match &event {
                Event::Start(element) | Event::Empty(element) => {
                    assert_eq!(resolver.resolve_element(element.name()).0, expected_ns);
                    for attribute in element.attributes().with_checks(false).flatten() {
                        assert_eq!(
                            resolver.resolve_attribute(attribute.key),
                            ns_reader.resolver().resolve_attribute(attribute.key)
                        );
                    }
                }
                Event::End(element) => {
                    assert_eq!(resolver.resolve_element(element.name()).0, expected_ns);
                }
                Event::Eof => return,
                _ => {}
            }
        }
    }

    #[test]
    fn test_resolution_matches_ns_reader() {
        for xml in [
            r#"<root xmlns="urn:d" xmlns:p="urn:p1" p:a="1" b="2"><p:x/><y xmlns:p="urn:p2" p:a="3"><p:z/></y><p:x/></root>"#,
            r#"<root xmlns="urn:d"><a xmlns=""><b/></a><c/><p:d xmlns:p="urn:p"></p:d><p:e/></root>"#,
            r#"<p:root xmlns:p="urn:p"><p:a xmlns:p=""><p:b/></p:a><q:c/></p:root>"#,
            r#"<root xmlns:xml="http://www.w3.org/XML/1998/namespace" xml:lang="en"><xmlns:x/><a xmlns:p="urn:1" xmlns:p="urn:2"><p:b/></a></root>"#,
            r#"<root xmlns:p="urn:p"><p:a xmlns:p="urn:q" p:k="v"/><p:b p:k="v"/></root>"#,
        ] {
            assert_parity(xml);
        }
    }

    #[test]
    fn test_reserved_binding_errors_match_ns_reader() {
        for xml in [
            r#"<root xmlns:xml="urn:bad"/>"#,
            r#"<root xmlns:xmlns="urn:bad"/>"#,
            r#"<root><a xmlns:p="http://www.w3.org/2000/xmlns/"/></root>"#,
            r#"<root><a xmlns:p="http://www.w3.org/XML/1998/namespace"></a></root>"#,
        ] {
            assert_parity(xml);
        }
    }

    /// Read `xml` and resolve every element name; returns the elapsed time.
    fn time_resolve_all(xml: &str) -> Duration {
        let started = Instant::now();
        let mut reader = Reader::from_str(xml);
        let mut resolver = NamespaceResolver::new();
        loop {
            let event = reader.read_event().unwrap();
            resolver.observe(&event).unwrap();
            match &event {
                Event::Start(element) | Event::Empty(element) => {
                    std::hint::black_box(resolver.resolve_element(element.name()));
                }
                Event::Eof => break,
                _ => {}
            }
        }
        started.elapsed()
    }

    #[test]
    fn test_lookup_cost_does_not_grow_with_declarations_in_scope() {
        // Deep: every level declares the same prefix. Wide: one element
        // declares many prefixes. Both resolved in quadratic time before.
        let levels = 50_000;
        let deep = format!(
            r#"<root xmlns="urn:d">{}{}{}</root>"#,
            r#"<p:x xmlns:p="urn:p">"#.repeat(levels),
            "<a/>".repeat(levels),
            "</p:x>".repeat(levels)
        );
        let declarations: String = (0..20_000)
            .map(|i| format!(r#" xmlns:p{i}="urn:p""#))
            .collect();
        let wide = format!(
            r#"<root xmlns="urn:d"><x{declarations}>{}</x></root>"#,
            "<a/>".repeat(100_000)
        );
        let control = format!(
            r#"<root xmlns="urn:d">{}{}</root>"#,
            "<a/>".repeat(450_000),
            "<b></b>".repeat(levels)
        );
        let control_time = time_resolve_all(&control);
        let bound = control_time * 20 + Duration::from_secs(2);
        for (name, xml) in [("deep", deep), ("wide", wide)] {
            let elapsed = time_resolve_all(&xml);
            assert!(
                elapsed < bound,
                "{name}: {elapsed:?} exceeds {bound:?} (control {control_time:?})"
            );
        }
    }
}
