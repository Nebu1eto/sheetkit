//! Namespace-resolved XML trees for comparing package parts.

use quick_xml::escape::resolve_predefined_entity;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{QName, ResolveResult};
use quick_xml::{NsReader, XmlVersion};

/// Markup compatibility namespace.
pub const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

/// An attribute with its resolved namespace; "" means no namespace.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Attribute {
    pub ns: String,
    pub local: String,
    pub value: String,
}

/// An element with its resolved namespace, attributes, children and text.
/// Namespace declarations, comments and processing instructions are not kept.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Element {
    pub ns: String,
    pub local: String,
    pub attributes: Vec<Attribute>,
    pub children: Vec<Element>,
    /// All text and CDATA directly inside the element, concatenated.
    pub text: String,
}

impl Element {
    /// The value of the attribute `local` in namespace `ns` ("" = none).
    pub fn attribute(&self, ns: &str, local: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|attribute| attribute.ns == ns && attribute.local == local)
            .map(|attribute| attribute.value.as_str())
    }

    /// Calls `visit` for this element and every descendant, in document order.
    pub fn walk<'a>(&'a self, visit: &mut dyn FnMut(&'a Element)) {
        visit(self);
        for child in &self.children {
            child.walk(visit);
        }
    }
}

/// Parses `bytes` into a tree, or describes why the part is not a namespace
/// well-formed UTF-8 document.
pub fn parse_xml(bytes: &[u8]) -> Result<Element, String> {
    let text = std::str::from_utf8(bytes).map_err(|error| error.to_string())?;
    let mut reader = NsReader::from_str(text.trim_start_matches('\u{feff}'));
    let mut open: Vec<Element> = Vec::new();
    let mut root = None;
    loop {
        let event = reader.read_event().map_err(|error| error.to_string())?;
        match event {
            Event::Start(ref start) => open.push(element(&reader, start)?),
            Event::Empty(ref start) => {
                let finished = element(&reader, start)?;
                close(finished, &mut open, &mut root)?;
            }
            Event::End(_) => {
                let finished = open.pop().ok_or("end tag without a start tag")?;
                close(finished, &mut open, &mut root)?;
            }
            Event::Text(ref part) => push_text(&mut open, &part.xml10_content())?,
            Event::CData(ref part) => push_text(&mut open, &part.xml10_content())?,
            Event::GeneralRef(ref reference) => {
                let character = reference
                    .resolve_char_ref()
                    .map_err(|error| error.to_string())?;
                match character {
                    Some(character) => push_text(&mut open, character.encode_utf8(&mut [0; 4]))?,
                    None => {
                        let name = reference.xml10_content();
                        let value = resolve_predefined_entity(&name)
                            .ok_or_else(|| format!("undeclared entity {name}"))?;
                        push_text(&mut open, value)?;
                    }
                }
            }
            Event::Eof => break,
            Event::Decl(_) | Event::PI(_) | Event::Comment(_) | Event::DocType(_) => {}
        }
    }
    if let Some(unclosed) = open.last() {
        return Err(format!("element {} is not closed", unclosed.local));
    }
    root.ok_or_else(|| "no root element".to_string())
}

fn close(
    finished: Element,
    open: &mut [Element],
    root: &mut Option<Element>,
) -> Result<(), String> {
    if let Some(parent) = open.last_mut() {
        parent.children.push(finished);
    } else if root.replace(finished).is_some() {
        return Err("more than one root element".to_string());
    }
    Ok(())
}

fn push_text(open: &mut [Element], text: &str) -> Result<(), String> {
    match open.last_mut() {
        Some(parent) => parent.text.push_str(text),
        None if text.trim().is_empty() => {}
        None => return Err("text outside the root element".to_string()),
    }
    Ok(())
}

fn element(reader: &NsReader<&[u8]>, start: &BytesStart<'_>) -> Result<Element, String> {
    let (ns, local) = reader.resolver().resolve_element(start.name());
    let mut element = Element {
        ns: namespace(ns)?,
        local: local.into_inner().to_string(),
        ..Element::default()
    };
    for attribute in start.attributes() {
        let attribute = attribute.map_err(|error| error.to_string())?;
        if attribute.key.as_namespace_binding().is_some() {
            continue;
        }
        let (ns, local) = reader.resolver().resolve_attribute(attribute.key);
        let ns = namespace(ns)?;
        let local = local.into_inner().to_string();
        let mut value = attribute
            .normalized_value(XmlVersion::Implicit1_0)
            .map_err(|error| error.to_string())?
            .into_owned();
        if names_prefixes(&element, &ns, &local) {
            value = resolve_prefixes(reader, &value)?;
        }
        if element.attribute(&ns, &local).is_some() {
            return Err(format!("duplicate attribute {local} in {}", element.local));
        }
        element.attributes.push(Attribute { ns, local, value });
    }
    Ok(element)
}

/// Whether the value of this attribute is a list of namespace prefixes.
fn names_prefixes(element: &Element, ns: &str, local: &str) -> bool {
    match local {
        "Requires" => ns.is_empty() && element.ns == MC_NS,
        "Ignorable" | "MustUnderstand" => ns == MC_NS,
        _ => false,
    }
}

/// Replaces each prefix in a whitespace-separated list by its namespace, so
/// that lists compare equal when only the prefixes differ.
fn resolve_prefixes(reader: &NsReader<&[u8]>, value: &str) -> Result<String, String> {
    let mut namespaces = value
        .split_ascii_whitespace()
        .map(|prefix| {
            // quick-xml only hands out prefixes that are part of a name.
            let name = format!("{prefix}:name");
            let prefix = QName(&name).prefix();
            namespace(reader.resolver().resolve_prefix(prefix, false))
        })
        .collect::<Result<Vec<_>, _>>()?;
    namespaces.sort();
    Ok(namespaces.join(" "))
}

fn namespace(resolved: ResolveResult<'_>) -> Result<String, String> {
    match resolved {
        ResolveResult::Bound(namespace) => Ok(namespace.into_inner().to_string()),
        ResolveResult::Unbound => Ok(String::new()),
        ResolveResult::Unknown(prefix) => Err(format!("undeclared namespace prefix {prefix}")),
    }
}
