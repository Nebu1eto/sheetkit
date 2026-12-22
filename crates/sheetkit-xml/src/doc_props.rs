//! Document properties XML schema structures.
//!
//! Covers:
//! - Core properties (`docProps/core.xml`) - Dublin Core metadata
//! - Extended properties (`docProps/app.xml`) - application metadata
//! - Custom properties (`docProps/custom.xml`) - user-defined key/value pairs

use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, BytesText, Event};
use quick_xml::Reader;
use quick_xml::Writer;
use serde::ser::SerializeStruct;
use serde::{Deserialize, Serialize, Serializer};

use crate::namespaces;
use crate::raw::{
    capture_by_rules, capture_fragment, localize_fragment, CaptureOptions, CaptureRule, NameMatch,
    NamespaceScope, XmlFragment, MAX_FRAGMENT_DEPTH,
};

/// Core document properties (docProps/core.xml).
///
/// Uses Dublin Core namespaces (`dc:`, `dcterms:`, `cp:`).
/// Because quick-xml serde does not handle namespace prefixes well,
/// serialization and deserialization are done manually.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CoreProperties {
    pub title: Option<String>,
    pub subject: Option<String>,
    pub creator: Option<String>,
    pub keywords: Option<String>,
    pub description: Option<String>,
    pub last_modified_by: Option<String>,
    pub revision: Option<String>,
    pub created: Option<String>,
    pub modified: Option<String>,
    pub category: Option<String>,
    pub content_status: Option<String>,
    /// Elements without a field of their own, such as `cp:lastPrinted`.
    pub other: Vec<XmlFragment>,
}

/// Serialize `CoreProperties` to its XML string representation.
pub fn serialize_core_properties(props: &CoreProperties) -> String {
    let mut writer = Writer::new(Vec::new());

    // XML declaration
    writer
        .write_event(Event::Decl(BytesDecl::new(
            "1.0",
            Some("UTF-8"),
            Some("yes"),
        )))
        .unwrap();

    // Root element with namespaces
    let mut root = BytesStart::new("cp:coreProperties");
    root.push_attribute(("xmlns:cp", namespaces::CORE_PROPERTIES));
    root.push_attribute(("xmlns:dc", namespaces::DC));
    root.push_attribute(("xmlns:dcterms", namespaces::DC_TERMS));
    root.push_attribute(("xmlns:dcmitype", namespaces::DC_MITYPE));
    root.push_attribute(("xmlns:xsi", namespaces::XSI));
    writer.write_event(Event::Start(root)).unwrap();

    // Helper: write a simple text element
    fn write_element(writer: &mut Writer<Vec<u8>>, tag: &str, value: &str) {
        writer
            .write_event(Event::Start(BytesStart::new(tag)))
            .unwrap();
        writer
            .write_event(Event::Text(BytesText::new(value)))
            .unwrap();
        writer.write_event(Event::End(BytesEnd::new(tag))).unwrap();
    }

    // Helper: write dcterms element with xsi:type attribute
    fn write_dcterms_element(writer: &mut Writer<Vec<u8>>, tag: &str, value: &str) {
        let mut start = BytesStart::new(tag);
        start.push_attribute(("xsi:type", "dcterms:W3CDTF"));
        writer.write_event(Event::Start(start)).unwrap();
        writer
            .write_event(Event::Text(BytesText::new(value)))
            .unwrap();
        writer.write_event(Event::End(BytesEnd::new(tag))).unwrap();
    }

    if let Some(ref v) = props.title {
        write_element(&mut writer, "dc:title", v);
    }
    if let Some(ref v) = props.subject {
        write_element(&mut writer, "dc:subject", v);
    }
    if let Some(ref v) = props.creator {
        write_element(&mut writer, "dc:creator", v);
    }
    if let Some(ref v) = props.keywords {
        write_element(&mut writer, "cp:keywords", v);
    }
    if let Some(ref v) = props.description {
        write_element(&mut writer, "dc:description", v);
    }
    if let Some(ref v) = props.last_modified_by {
        write_element(&mut writer, "cp:lastModifiedBy", v);
    }
    if let Some(ref v) = props.revision {
        write_element(&mut writer, "cp:revision", v);
    }
    if let Some(ref v) = props.created {
        write_dcterms_element(&mut writer, "dcterms:created", v);
    }
    if let Some(ref v) = props.modified {
        write_dcterms_element(&mut writer, "dcterms:modified", v);
    }
    if let Some(ref v) = props.category {
        write_element(&mut writer, "cp:category", v);
    }
    if let Some(ref v) = props.content_status {
        write_element(&mut writer, "cp:contentStatus", v);
    }
    for fragment in &props.other {
        let xml = fragment.to_xml_string();
        writer.get_mut().extend_from_slice(xml.as_bytes());
    }

    writer
        .write_event(Event::End(BytesEnd::new("cp:coreProperties")))
        .unwrap();

    String::from_utf8(writer.into_inner()).unwrap()
}

fn xml_error(e: impl std::fmt::Display) -> String {
    format!("XML parse error: {e}")
}

/// Append the decoded content of a text or CDATA event to `buf`.
///
/// Other events are ignored. Entity references in text are unescaped;
/// CDATA content is taken verbatim.
fn append_text(buf: &mut String, event: &Event<'_>) -> Result<(), String> {
    match event {
        Event::Text(t) => buf.push_str(t),
        Event::GeneralRef(r) => crate::push_general_ref(buf, r).map_err(xml_error)?,
        Event::CData(c) => buf.push_str(c),
        _ => {}
    }
    Ok(())
}

/// Store `text` into the core property field named by the local name `tag`.
fn set_core_field(props: &mut CoreProperties, tag: &[u8], text: String) {
    let slot = match tag {
        b"title" => &mut props.title,
        b"subject" => &mut props.subject,
        b"creator" => &mut props.creator,
        b"keywords" => &mut props.keywords,
        b"description" => &mut props.description,
        b"lastModifiedBy" => &mut props.last_modified_by,
        b"revision" => &mut props.revision,
        b"created" => &mut props.created,
        b"modified" => &mut props.modified,
        b"category" => &mut props.category,
        b"contentStatus" => &mut props.content_status,
        _ => return,
    };
    *slot = Some(text);
}

/// Deserialize `CoreProperties` from an XML string.
///
/// Fields are read from direct children of the root element, matched by local
/// name regardless of namespace prefix. Values keep their exact text,
/// including empty and whitespace-only strings and CDATA sections. Every other
/// child goes to [`CoreProperties::other`], unless one of them nests deeper than
/// [`MAX_FRAGMENT_DEPTH`] or exceeds the active element budget.
pub fn deserialize_core_properties(xml: &str) -> Result<CoreProperties, String> {
    let mut reader = Reader::from_str(xml);

    let mut props = CoreProperties::default();
    let mut depth = 0usize;
    // Local name and accumulated text of the field element currently open.
    let mut current: Option<(Vec<u8>, String)> = None;

    loop {
        let event = reader.read_event().map_err(xml_error)?;
        match &event {
            Event::Start(e) => {
                depth += 1;
                if depth == 2 {
                    current = Some((e.local_name().as_ref().as_bytes().to_vec(), String::new()));
                }
            }
            Event::Empty(e) => {
                if depth == 1 {
                    set_core_field(
                        &mut props,
                        e.local_name().as_ref().as_bytes(),
                        String::new(),
                    );
                }
            }
            Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) => {
                if depth == 2 {
                    if let Some((_, buf)) = current.as_mut() {
                        append_text(buf, &event)?;
                    }
                }
            }
            Event::End(_) => {
                if depth == 2 {
                    if let Some((tag, text)) = current.take() {
                        set_core_field(&mut props, &tag, text);
                    }
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }

    const RULES: [CaptureRule; 1] = [CaptureRule {
        id: 0,
        parents: &["coreProperties"],
        name: NameMatch::AnyExcept(&[
            "title",
            "subject",
            "creator",
            "keywords",
            "description",
            "lastModifiedBy",
            "revision",
            "created",
            "modified",
            "category",
            "contentStatus",
        ]),
    }];
    let captured = capture_by_rules(xml.as_bytes(), &RULES, &[], RAW_CONTENT, "");
    let captured = captured.unwrap_or_default();
    props.other = captured.into_iter().map(|item| item.fragment).collect();
    Ok(props)
}

/// How property elements without a type are kept.
const RAW_CONTENT: CaptureOptions = CaptureOptions {
    max_depth: MAX_FRAGMENT_DEPTH,
    keep_whitespace_text: true,
};

/// Extended (application) properties (`docProps/app.xml`). Read a part with
/// [`parse_extended_properties`]: plain serde ignores what `other` holds.
#[derive(Debug, Clone, Default, PartialEq, Deserialize)]
#[serde(rename = "Properties")]
pub struct ExtendedProperties {
    #[serde(rename = "@xmlns", default = "default_extended_properties_ns")]
    pub xmlns: String,
    #[serde(rename = "@xmlns:vt", skip_serializing_if = "Option::is_none")]
    pub xmlns_vt: Option<String>,

    #[serde(rename = "Application", skip_serializing_if = "Option::is_none")]
    pub application: Option<String>,
    /// Protection level; a value outside `u32` reads as absent.
    #[serde(
        rename = "DocSecurity",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub doc_security: Option<u32>,
    #[serde(
        rename = "ScaleCrop",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub scale_crop: Option<bool>,
    #[serde(rename = "Company", skip_serializing_if = "Option::is_none")]
    pub company: Option<String>,
    #[serde(
        rename = "LinksUpToDate",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub links_up_to_date: Option<bool>,
    #[serde(
        rename = "SharedDoc",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub shared_doc: Option<bool>,
    #[serde(
        rename = "HyperlinksChanged",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub hyperlinks_changed: Option<bool>,
    #[serde(rename = "AppVersion", skip_serializing_if = "Option::is_none")]
    pub app_version: Option<String>,
    #[serde(rename = "Template", skip_serializing_if = "Option::is_none")]
    pub template: Option<String>,
    #[serde(rename = "Manager", skip_serializing_if = "Option::is_none")]
    pub manager: Option<String>,
    /// Elements without a field of their own, such as `HyperlinkBase` and
    /// `TitlesOfParts`. Only the names that the schema defines are written.
    #[serde(skip)]
    pub other: Vec<XmlFragment>,
}

// Written by hand because `other` holds elements of several names.
impl Serialize for ExtendedProperties {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let Self {
            xmlns,
            xmlns_vt,
            application,
            doc_security,
            scale_crop,
            company,
            links_up_to_date,
            shared_doc,
            hyperlinks_changed,
            app_version,
            template,
            manager,
            other,
        } = self;
        let mut root = serializer.serialize_struct("Properties", 12 + other.len())?;
        root.serialize_field("@xmlns", xmlns)?;
        macro_rules! optional {
            ($($key:literal => $value:ident),* $(,)?) => {
                $(if let Some(value) = $value {
                    root.serialize_field($key, value)?;
                })*
            };
        }
        // The elements of `other` with these names, which serde needs as constants.
        macro_rules! others {
            ($($name:literal),* $(,)?) => {
                $(for fragment in other.iter().filter(|child| child.local_name() == $name) {
                    root.serialize_field($name, fragment)?;
                })*
            };
        }
        // The schema leaves the order open; this is the one Excel uses.
        optional! {
            "@xmlns:vt" => xmlns_vt,
            "Template" => template,
        }
        others!("TotalTime", "Pages", "Words", "Characters");
        optional! {
            "Application" => application,
            "DocSecurity" => doc_security,
        }
        if doc_security.is_none() {
            others!("DocSecurity");
        }
        others!(
            "PresentationFormat",
            "Lines",
            "Paragraphs",
            "Slides",
            "Notes"
        );
        others!("HiddenSlides", "MMClips");
        optional!("ScaleCrop" => scale_crop);
        others!("HeadingPairs", "TitlesOfParts");
        optional! {
            "Manager" => manager,
            "Company" => company,
            "LinksUpToDate" => links_up_to_date,
        }
        others!("CharactersWithSpaces");
        optional!("SharedDoc" => shared_doc);
        others!("HyperlinkBase", "HLinks");
        optional! {
            "HyperlinksChanged" => hyperlinks_changed,
            "AppVersion" => app_version,
        }
        others!("DigSig");
        root.end()
    }
}

/// Parse `docProps/app.xml`, including the elements kept in
/// [`ExtendedProperties::other`].
///
/// Fails when serde rejects the part, when a kept element nests deeper than
/// [`MAX_FRAGMENT_DEPTH`], or when the active
/// [element budget](crate::element_budget) is exhausted.
pub fn parse_extended_properties(xml: &str) -> Result<ExtendedProperties, quick_xml::DeError> {
    const RULES: [CaptureRule; 1] = [CaptureRule {
        id: 0,
        parents: &["Properties"],
        name: NameMatch::AnyExcept(&[
            "Application",
            "ScaleCrop",
            "Company",
            "LinksUpToDate",
            "SharedDoc",
            "HyperlinksChanged",
            "AppVersion",
            "Template",
            "Manager",
        ]),
    }];
    let mut deserializer = quick_xml::de::Deserializer::from_str(xml);
    deserializer.event_buffer_size(crate::element_budget::event_buffer_limit());
    let mut props = ExtendedProperties::deserialize(&mut deserializer)?;
    let namespace = namespaces::EXTENDED_PROPERTIES;
    let captured = capture_by_rules(xml.as_bytes(), &RULES, &[], RAW_CONTENT, namespace)?;
    // A security level that the typed field cannot hold stays as text.
    let is_typed = |fragment: &XmlFragment| {
        props.doc_security.is_some() && fragment.local_name() == "DocSecurity"
    };
    let captured = captured.into_iter().map(|item| item.fragment);
    props.other = captured.filter(|fragment| !is_typed(fragment)).collect();
    Ok(props)
}

/// Custom properties collection (`docProps/custom.xml`).
///
/// Because the child value elements use a `vt:` namespace prefix that
/// quick-xml serde cannot handle, serialization/deserialization is manual.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CustomProperties {
    pub properties: Vec<CustomProperty>,
}

/// A single custom property entry.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct CustomProperty {
    pub fmtid: String,
    pub pid: u32,
    pub name: String,
    /// The typed value. Ignored when `raw_value` is set.
    pub value: CustomPropertyValue,
    /// The value element as read, when [`CustomPropertyValue`] cannot hold it
    /// (for example `vt:lpstr` or `vt:vector`). Written back in place of
    /// `value`, below a root that binds the prefix `vt`.
    pub raw_value: Option<XmlFragment>,
    /// The defined name whose content the property follows (`linkTarget`).
    pub link_target: Option<String>,
}

/// The typed value of a custom property.
#[derive(Debug, Clone, PartialEq)]
pub enum CustomPropertyValue {
    String(String),
    Int(i32),
    Float(f64),
    Bool(bool),
    DateTime(String),
}

impl Default for CustomPropertyValue {
    /// An empty string.
    fn default() -> Self {
        Self::String(String::new())
    }
}

/// Standard fmtid used for custom properties.
pub const CUSTOM_PROPERTY_FMTID: &str = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

/// Format a number as `xsd:double`, whose non-finite values are spelled `INF`,
/// `-INF`, and `NaN`.
fn format_double(value: f64) -> String {
    if value.is_infinite() {
        if value > 0.0 { "INF" } else { "-INF" }.to_string()
    } else {
        value.to_string()
    }
}

/// Serialize `CustomProperties` to its XML string representation.
pub fn serialize_custom_properties(props: &CustomProperties) -> String {
    let mut writer = Writer::new(Vec::new());

    // XML declaration
    writer
        .write_event(Event::Decl(BytesDecl::new(
            "1.0",
            Some("UTF-8"),
            Some("yes"),
        )))
        .unwrap();

    let mut root = BytesStart::new("Properties");
    root.push_attribute(("xmlns", namespaces::CUSTOM_PROPERTIES));
    root.push_attribute(("xmlns:vt", namespaces::VT));
    writer.write_event(Event::Start(root)).unwrap();

    for prop in &props.properties {
        let mut elem = BytesStart::new("property");
        elem.push_attribute(("fmtid", prop.fmtid.as_str()));
        elem.push_attribute(("pid", prop.pid.to_string().as_str()));
        elem.push_attribute(("name", prop.name.as_str()));
        if let Some(link_target) = &prop.link_target {
            elem.push_attribute(("linkTarget", link_target.as_str()));
        }
        writer.write_event(Event::Start(elem)).unwrap();

        if let Some(raw_value) = &prop.raw_value {
            writer
                .get_mut()
                .extend_from_slice(raw_value.to_xml_string().as_bytes());
            writer
                .write_event(Event::End(BytesEnd::new("property")))
                .unwrap();
            continue;
        }

        match &prop.value {
            CustomPropertyValue::String(s) => {
                writer
                    .write_event(Event::Start(BytesStart::new("vt:lpwstr")))
                    .unwrap();
                writer.write_event(Event::Text(BytesText::new(s))).unwrap();
                writer
                    .write_event(Event::End(BytesEnd::new("vt:lpwstr")))
                    .unwrap();
            }
            CustomPropertyValue::Int(n) => {
                writer
                    .write_event(Event::Start(BytesStart::new("vt:i4")))
                    .unwrap();
                writer
                    .write_event(Event::Text(BytesText::new(&n.to_string())))
                    .unwrap();
                writer
                    .write_event(Event::End(BytesEnd::new("vt:i4")))
                    .unwrap();
            }
            CustomPropertyValue::Float(f) => {
                writer
                    .write_event(Event::Start(BytesStart::new("vt:r8")))
                    .unwrap();
                writer
                    .write_event(Event::Text(BytesText::new(&format_double(*f))))
                    .unwrap();
                writer
                    .write_event(Event::End(BytesEnd::new("vt:r8")))
                    .unwrap();
            }
            CustomPropertyValue::Bool(b) => {
                writer
                    .write_event(Event::Start(BytesStart::new("vt:bool")))
                    .unwrap();
                writer
                    .write_event(Event::Text(BytesText::new(if *b {
                        "true"
                    } else {
                        "false"
                    })))
                    .unwrap();
                writer
                    .write_event(Event::End(BytesEnd::new("vt:bool")))
                    .unwrap();
            }
            CustomPropertyValue::DateTime(dt) => {
                writer
                    .write_event(Event::Start(BytesStart::new("vt:filetime")))
                    .unwrap();
                writer.write_event(Event::Text(BytesText::new(dt))).unwrap();
                writer
                    .write_event(Event::End(BytesEnd::new("vt:filetime")))
                    .unwrap();
            }
        }

        writer
            .write_event(Event::End(BytesEnd::new("property")))
            .unwrap();
    }

    writer
        .write_event(Event::End(BytesEnd::new("Properties")))
        .unwrap();

    String::from_utf8(writer.into_inner()).unwrap()
}

/// A `property` element whose closing tag has not been reached yet.
struct PendingProperty<'a> {
    fmtid: Option<String>,
    pid: Option<u32>,
    name: Option<String>,
    link_target: Option<String>,
    /// Element depth of the `property` element itself.
    depth: usize,
    /// Number of direct child elements seen; only the first is the value.
    value_children: usize,
    value_element: Option<ValueElement<'a>>,
    value_text: String,
}

/// The value element of a property and the reader state right after its start
/// tag, from which the element can be read again as a fragment.
struct ValueElement<'a> {
    start: BytesStart<'a>,
    empty: bool,
    reader: Reader<&'a [u8]>,
}

impl ValueElement<'_> {
    /// Read the element, a child of a `property` at `property_depth`, as a
    /// fragment to be written below the root of a new custom properties part.
    /// `scope` holds the declarations of the enclosing elements. Returns `None`
    /// when the element exceeds the depth limit or the element budget.
    fn capture(mut self, property_depth: usize, scope: &NamespaceScope) -> Option<XmlFragment> {
        let options = CaptureOptions {
            max_depth: MAX_FRAGMENT_DEPTH,
            keep_whitespace_text: true,
        };
        let mut fragment = capture_fragment(
            &mut self.reader,
            &self.start,
            self.empty,
            property_depth + 1,
            options,
        )
        .ok()?;
        localize_fragment(&mut fragment, scope, namespaces::CUSTOM_PROPERTIES).ok()?;
        // The root that the serializer writes already makes this declaration.
        fragment
            .attributes
            .retain(|(name, uri)| name != "xmlns:vt" || uri != namespaces::VT);
        Some(fragment)
    }
}

impl<'a> PendingProperty<'a> {
    fn from_start(e: &BytesStart<'_>, depth: usize) -> Result<Self, String> {
        let mut pending = Self {
            fmtid: None,
            pid: None,
            name: None,
            link_target: None,
            depth,
            value_children: 0,
            value_element: None,
            value_text: String::new(),
        };
        for attr in e.attributes().flatten() {
            let slot = match attr.key.as_ref().as_bytes() {
                b"fmtid" => &mut pending.fmtid,
                b"name" => &mut pending.name,
                b"linkTarget" => &mut pending.link_target,
                b"pid" => {
                    let raw = quick_xml::escape::unescape(&attr.value).map_err(xml_error)?;
                    pending.pid = raw.trim().parse().ok();
                    continue;
                }
                _ => continue,
            };
            *slot = Some(
                quick_xml::escape::unescape(&attr.value)
                    .map_err(xml_error)?
                    .into_owned(),
            );
        }
        Ok(pending)
    }

    /// Note a direct child element whose start tag `reader` has just read.
    fn start_value(&mut self, start: &BytesStart<'a>, empty: bool, reader: &Reader<&'a [u8]>) {
        self.value_children += 1;
        if self.value_children == 1 {
            self.value_element = Some(ValueElement {
                start: start.clone(),
                empty,
                reader: reader.clone(),
            });
        }
    }

    /// Convert the value element, or `None` when its type or content has no
    /// typed representation.
    fn typed_value(&mut self) -> Option<CustomPropertyValue> {
        let tag = self.value_element.as_ref()?.start.local_name();
        let text = std::mem::take(&mut self.value_text);
        Some(match tag.as_ref().as_bytes() {
            b"lpwstr" => CustomPropertyValue::String(text),
            b"i4" => CustomPropertyValue::Int(text.trim().parse().ok()?),
            b"r8" => CustomPropertyValue::Float(text.trim().parse().ok()?),
            b"bool" => {
                let t = text.trim();
                CustomPropertyValue::Bool(t == "true" || t == "1")
            }
            b"filetime" => CustomPropertyValue::DateTime(text.trim().to_string()),
            _ => return None,
        })
    }

    /// Build the property at its closing tag. `scope` holds the namespace
    /// declarations of the root and of the property. Returns `None` when a
    /// required attribute is missing or the value cannot be kept.
    fn finish(mut self, scope: Option<&NamespaceScope>) -> Option<CustomProperty> {
        let (value, raw_value) = match self.typed_value() {
            Some(value) => (value, None),
            None => {
                let raw = self.value_element?.capture(self.depth, scope?)?;
                (CustomPropertyValue::default(), Some(raw))
            }
        };
        Some(CustomProperty {
            fmtid: self.fmtid?,
            pid: self.pid?,
            name: self.name?,
            value,
            raw_value,
            link_target: self.link_target,
        })
    }
}

/// Deserialize `CustomProperties` from an XML string.
///
/// Each `property` element is finalized at its closing tag, so empty,
/// whitespace-only, and CDATA string values are preserved. Attribute values
/// are entity-decoded. Value elements are matched by local name regardless of
/// prefix. A value that [`CustomPropertyValue`] cannot hold (e.g. `vt:vector`)
/// is kept in `raw_value`. A property without a value, `fmtid`, `pid`, or
/// `name` is skipped, and so is one whose raw value nests deeper than
/// [`MAX_FRAGMENT_DEPTH`] or exceeds the active element budget.
pub fn deserialize_custom_properties(xml: &str) -> Result<CustomProperties, String> {
    let mut reader = Reader::from_str(xml);

    let mut props = CustomProperties::default();
    let mut depth = 0usize;
    let mut pending: Option<PendingProperty> = None;
    // `None` once a malformed declaration makes prefixes unreliable.
    let mut scope = Some(NamespaceScope::default());

    loop {
        let event = reader.read_event().map_err(xml_error)?;
        match &event {
            Event::Start(e) => {
                depth += 1;
                scope = scope.and_then(|mut scope| scope.push(e).ok().map(|()| scope));
                match pending.as_mut() {
                    None if e.local_name().as_ref().as_bytes() == b"property" => {
                        pending = Some(PendingProperty::from_start(e, depth)?);
                    }
                    Some(p) if depth == p.depth + 1 => p.start_value(e, false, &reader),
                    _ => {}
                }
            }
            Event::Empty(e) => {
                if let Some(p) = pending.as_mut() {
                    if depth == p.depth {
                        p.start_value(e, true, &reader);
                    }
                }
            }
            Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) => {
                if let Some(p) = pending.as_mut() {
                    if depth == p.depth + 1 && p.value_children == 1 {
                        append_text(&mut p.value_text, &event)?;
                    }
                }
            }
            Event::End(_) => {
                if pending.as_ref().is_some_and(|p| p.depth == depth) {
                    let finished = pending.take().and_then(|p| p.finish(scope.as_ref()));
                    props.properties.extend(finished);
                }
                if let Some(scope) = scope.as_mut() {
                    scope.pop();
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(props)
}

fn default_extended_properties_ns() -> String {
    namespaces::EXTENDED_PROPERTIES.to_string()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_core_properties_roundtrip() {
        let props = CoreProperties {
            title: Some("Test Title".to_string()),
            subject: Some("Test Subject".to_string()),
            creator: Some("Test Author".to_string()),
            keywords: Some("key1, key2".to_string()),
            description: Some("A description".to_string()),
            last_modified_by: Some("Editor".to_string()),
            revision: Some("3".to_string()),
            created: Some("2024-01-01T00:00:00Z".to_string()),
            modified: Some("2024-06-15T12:30:00Z".to_string()),
            category: Some("Reports".to_string()),
            content_status: Some("Draft".to_string()),
            ..Default::default()
        };

        let xml = serialize_core_properties(&props);
        let parsed = deserialize_core_properties(&xml).unwrap();
        assert_eq!(props, parsed);
    }

    #[test]
    fn test_core_properties_empty_fields() {
        let props = CoreProperties::default();
        let xml = serialize_core_properties(&props);
        let parsed = deserialize_core_properties(&xml).unwrap();
        assert_eq!(props, parsed);
    }

    #[test]
    fn test_core_properties_partial_fields() {
        let props = CoreProperties {
            title: Some("Only Title".to_string()),
            creator: Some("Only Author".to_string()),
            ..Default::default()
        };

        let xml = serialize_core_properties(&props);
        let parsed = deserialize_core_properties(&xml).unwrap();
        assert_eq!(props, parsed);
    }

    #[test]
    fn test_core_properties_serialized_format() {
        let props = CoreProperties {
            title: Some("My Title".to_string()),
            creator: Some("Author Name".to_string()),
            created: Some("2024-01-01T00:00:00Z".to_string()),
            ..Default::default()
        };

        let xml = serialize_core_properties(&props);
        assert!(xml.contains("<cp:coreProperties"));
        assert!(xml.contains("xmlns:cp="));
        assert!(xml.contains("xmlns:dc="));
        assert!(xml.contains("xmlns:dcterms="));
        assert!(xml.contains("<dc:title>My Title</dc:title>"));
        assert!(xml.contains("<dc:creator>Author Name</dc:creator>"));
        assert!(xml.contains("xsi:type=\"dcterms:W3CDTF\""));
        assert!(xml.contains("<dcterms:created"));
        assert!(xml.contains("2024-01-01T00:00:00Z</dcterms:created>"));
    }

    #[test]
    fn test_parse_real_excel_core_xml() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Budget Report</dc:title>
  <dc:subject>Finance</dc:subject>
  <dc:creator>John Doe</dc:creator>
  <cp:keywords>budget, 2024</cp:keywords>
  <dc:description>Annual budget report</dc:description>
  <cp:lastModifiedBy>Jane Smith</cp:lastModifiedBy>
  <cp:revision>5</cp:revision>
  <dcterms:created xsi:type="dcterms:W3CDTF">2024-01-15T08:00:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2024-06-20T16:45:00Z</dcterms:modified>
  <cp:category>Financial</cp:category>
  <cp:contentStatus>Final</cp:contentStatus>
</cp:coreProperties>"#;

        let props = deserialize_core_properties(xml).unwrap();
        assert_eq!(props.title.as_deref(), Some("Budget Report"));
        assert_eq!(props.subject.as_deref(), Some("Finance"));
        assert_eq!(props.creator.as_deref(), Some("John Doe"));
        assert_eq!(props.keywords.as_deref(), Some("budget, 2024"));
        assert_eq!(props.description.as_deref(), Some("Annual budget report"));
        assert_eq!(props.last_modified_by.as_deref(), Some("Jane Smith"));
        assert_eq!(props.revision.as_deref(), Some("5"));
        assert_eq!(props.created.as_deref(), Some("2024-01-15T08:00:00Z"));
        assert_eq!(props.modified.as_deref(), Some("2024-06-20T16:45:00Z"));
        assert_eq!(props.category.as_deref(), Some("Financial"));
        assert_eq!(props.content_status.as_deref(), Some("Final"));
    }

    #[test]
    fn test_extended_properties_serde_roundtrip() {
        let props = ExtendedProperties {
            xmlns: namespaces::EXTENDED_PROPERTIES.to_string(),
            xmlns_vt: Some(namespaces::VT.to_string()),
            application: Some("SheetKit".to_string()),
            doc_security: Some(0),
            scale_crop: Some(false),
            company: Some("Acme Corp".to_string()),
            links_up_to_date: Some(false),
            shared_doc: Some(false),
            hyperlinks_changed: Some(false),
            app_version: Some("1.0.0".to_string()),
            template: None,
            manager: Some("Boss".to_string()),
            ..Default::default()
        };

        let xml = quick_xml::se::to_string(&props).unwrap();
        let parsed: ExtendedProperties = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(props, parsed);
    }

    #[test]
    fn test_extended_properties_skip_none_fields() {
        let props = ExtendedProperties {
            xmlns: namespaces::EXTENDED_PROPERTIES.to_string(),
            xmlns_vt: None,
            application: Some("Test".to_string()),
            doc_security: None,
            scale_crop: None,
            company: None,
            links_up_to_date: None,
            shared_doc: None,
            hyperlinks_changed: None,
            app_version: None,
            template: None,
            manager: None,
            ..Default::default()
        };

        let xml = quick_xml::se::to_string(&props).unwrap();
        assert!(xml.contains("<Application>Test</Application>"));
        assert!(!xml.contains("DocSecurity"));
        assert!(!xml.contains("Company"));
    }

    #[test]
    fn untyped_properties_survive_a_rewrite() {
        let app = r#"<p:Properties xmlns:p="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:t="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><p:DocSecurity>-1</p:DocSecurity><p:TitlesOfParts><t:vector size="1" baseType="lpstr"><t:lpstr> A &amp; B </t:lpstr></t:vector></p:TitlesOfParts><p:Company>C</p:Company><p:HyperlinkBase>x/</p:HyperlinkBase><p:Unknown/></p:Properties>"#;
        let props = parse_extended_properties(app).unwrap();
        assert_eq!(props.doc_security, None);
        assert_eq!(props.company.as_deref(), Some("C"));
        assert_eq!(props.other.len(), 4);
        let written = quick_xml::se::to_string(&props).unwrap();
        let reread = parse_extended_properties(&written).unwrap();
        let names: Vec<_> = reread.other.iter().map(XmlFragment::local_name).collect();
        assert_eq!(names, ["DocSecurity", "TitlesOfParts", "HyperlinkBase"]);
        assert!(written.contains(">-1</"), "{written}");
        assert!(
            written.contains("<t:lpstr> A &amp; B </t:lpstr>"),
            "{written}"
        );
        assert_eq!(quick_xml::se::to_string(&reread).unwrap(), written);

        let core = r#"<c:coreProperties xmlns:c="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>T</dc:title><c:lastPrinted>2024-01-01T00:00:00Z</c:lastPrinted><dc:language>en</dc:language></c:coreProperties>"#;
        let props = deserialize_core_properties(core).unwrap();
        assert_eq!(props.other.len(), 2);
        let written = serialize_core_properties(&props);
        assert_eq!(deserialize_core_properties(&written).unwrap(), props);
    }

    #[test]
    fn test_custom_properties_roundtrip() {
        let props = CustomProperties {
            properties: vec![
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 2,
                    name: "Project".to_string(),
                    value: CustomPropertyValue::String("SheetKit".to_string()),
                    ..Default::default()
                },
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 3,
                    name: "Version".to_string(),
                    value: CustomPropertyValue::Int(42),
                    ..Default::default()
                },
            ],
        };

        let xml = serialize_custom_properties(&props);
        let parsed = deserialize_custom_properties(&xml).unwrap();
        assert_eq!(props, parsed);
    }

    #[test]
    fn test_custom_properties_all_value_types() {
        let props = CustomProperties {
            properties: vec![
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 2,
                    name: "StringProp".to_string(),
                    value: CustomPropertyValue::String("hello".to_string()),
                    ..Default::default()
                },
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 3,
                    name: "IntProp".to_string(),
                    value: CustomPropertyValue::Int(-7),
                    ..Default::default()
                },
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 4,
                    name: "FloatProp".to_string(),
                    value: CustomPropertyValue::Float(3.15),
                    ..Default::default()
                },
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 5,
                    name: "BoolProp".to_string(),
                    value: CustomPropertyValue::Bool(true),
                    ..Default::default()
                },
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 6,
                    name: "DateProp".to_string(),
                    value: CustomPropertyValue::DateTime("2024-01-01T00:00:00Z".to_string()),
                    ..Default::default()
                },
            ],
        };

        let xml = serialize_custom_properties(&props);
        let parsed = deserialize_custom_properties(&xml).unwrap();
        assert_eq!(props.properties.len(), parsed.properties.len());
        for (orig, p) in props.properties.iter().zip(parsed.properties.iter()) {
            assert_eq!(orig.name, p.name);
            assert_eq!(orig.value, p.value);
        }
    }

    #[test]
    fn test_custom_properties_empty() {
        let props = CustomProperties::default();
        let xml = serialize_custom_properties(&props);
        let parsed = deserialize_custom_properties(&xml).unwrap();
        assert!(parsed.properties.is_empty());
    }

    #[test]
    fn test_custom_properties_serialized_format() {
        let props = CustomProperties {
            properties: vec![CustomProperty {
                fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                pid: 2,
                name: "MyProp".to_string(),
                value: CustomPropertyValue::String("MyValue".to_string()),
                ..Default::default()
            }],
        };

        let xml = serialize_custom_properties(&props);
        assert!(xml.contains("<Properties"));
        assert!(xml.contains("xmlns:vt="));
        assert!(xml.contains("<property"));
        assert!(xml.contains("fmtid="));
        assert!(xml.contains("pid=\"2\""));
        assert!(xml.contains("name=\"MyProp\""));
        assert!(xml.contains("<vt:lpwstr>MyValue</vt:lpwstr>"));
    }

    #[test]
    fn test_custom_properties_bool_false() {
        let props = CustomProperties {
            properties: vec![CustomProperty {
                fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                pid: 2,
                name: "Flag".to_string(),
                value: CustomPropertyValue::Bool(false),
                ..Default::default()
            }],
        };

        let xml = serialize_custom_properties(&props);
        let parsed = deserialize_custom_properties(&xml).unwrap();
        assert_eq!(parsed.properties[0].value, CustomPropertyValue::Bool(false));
    }

    fn string_prop(pid: u32, name: &str, value: &str) -> CustomProperty {
        CustomProperty {
            fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
            pid,
            name: name.to_string(),
            value: CustomPropertyValue::String(value.to_string()),
            ..Default::default()
        }
    }

    #[test]
    fn test_custom_properties_special_chars_and_empty_values_multi_cycle() {
        let props = CustomProperties {
            properties: vec![
                string_prop(2, "A&B", "x&y"),
                string_prop(3, "<lt>", "<v>"),
                string_prop(4, "q\"uote'apos", "\"'"),
                string_prop(5, "Empty", ""),
                string_prop(6, "Spaces", "  "),
                string_prop(7, "Padded", " a "),
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 8,
                    name: "Count&Co".to_string(),
                    value: CustomPropertyValue::Int(3),
                    ..Default::default()
                },
            ],
        };

        let mut current = props.clone();
        for _ in 0..3 {
            let xml = serialize_custom_properties(&current);
            current = deserialize_custom_properties(&xml).unwrap();
            assert_eq!(current, props);
        }
    }

    #[test]
    fn test_custom_properties_cdata_and_pretty_printed_values() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name='Cd&amp;ata'>
    <vt:lpwstr><![CDATA[a<b>&amp;]]></vt:lpwstr>
  </property>
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Mixed"><vt:lpwstr>x &amp; <![CDATA[<y>]]></vt:lpwstr></property>
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="SelfClosed"><vt:lpwstr/></property>
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="5" name="Num">
    <vt:i4> 7 </vt:i4>
  </property>
</Properties>"#;

        let parsed = deserialize_custom_properties(xml).unwrap();
        assert_eq!(
            parsed.properties,
            vec![
                string_prop(2, "Cd&ata", "a<b>&amp;"),
                string_prop(3, "Mixed", "x & <y>"),
                string_prop(4, "SelfClosed", ""),
                CustomProperty {
                    fmtid: CUSTOM_PROPERTY_FMTID.to_string(),
                    pid: 5,
                    name: "Num".to_string(),
                    value: CustomPropertyValue::Int(7),
                    ..Default::default()
                },
            ]
        );

        let again = deserialize_custom_properties(&serialize_custom_properties(&parsed)).unwrap();
        assert_eq!(again, parsed);
    }

    #[test]
    fn test_custom_properties_vector_value_does_not_leak_inner_items() {
        let xml = r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Vec"><vt:vector size="1" baseType="lpwstr"><vt:lpwstr>inner</vt:lpwstr></vt:vector></property>
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="After"><vt:lpwstr>ok</vt:lpwstr></property>
</Properties>"#;

        let parsed = deserialize_custom_properties(xml).unwrap();
        assert_eq!(parsed.properties.len(), 2);
        let vector = &parsed.properties[0];
        assert_eq!(vector.value, CustomPropertyValue::default());
        assert_eq!(
            vector.raw_value.as_ref().unwrap().to_xml_string(),
            r#"<vt:vector size="1" baseType="lpwstr"><vt:lpwstr>inner</vt:lpwstr></vt:vector>"#
        );
        assert_eq!(parsed.properties[1], string_prop(3, "After", "ok"));
    }

    #[test]
    fn test_custom_properties_keep_unconverted_values_and_link_targets() {
        let kept = [
            r#"name="Ansi"><vt:lpstr> a &amp; b </vt:lpstr></property>"#,
            r#"name="Void"><vt:empty/></property>"#,
            r#"name="Wide"><vt:i4>99999999999</vt:i4></property>"#,
            r#"name="Linked" linkTarget="A&amp;B"><vt:r8>1.5</vt:r8></property>"#,
            r#"name="Endless"><vt:r8>-INF</vt:r8></property>"#,
        ];
        let mut xml = format!(
            r#"<Properties xmlns="{}" xmlns:vt="{}">"#,
            namespaces::CUSTOM_PROPERTIES,
            namespaces::VT
        );
        for (pid, rest) in (2..).zip(kept) {
            xml.push_str(&format!(
                r#"<property fmtid="{CUSTOM_PROPERTY_FMTID}" pid="{pid}" {rest}"#
            ));
        }
        xml.push_str("</Properties>");

        let parsed = deserialize_custom_properties(&xml).unwrap();
        let raw: Vec<bool> = parsed
            .properties
            .iter()
            .map(|p| p.raw_value.is_some())
            .collect();
        assert_eq!(raw, [true, true, true, false, false]);
        assert_eq!(parsed.properties[3].link_target.as_deref(), Some("A&B"));

        let written = serialize_custom_properties(&parsed);
        assert_eq!(written.split_once("?>").unwrap().1, xml);
    }

    #[test]
    fn test_custom_properties_raw_value_carries_foreign_declarations() {
        let xml = format!(
            r#"<p:Properties xmlns:p="{}" xmlns="{}" xmlns:x="urn:x"><p:property fmtid="{CUSTOM_PROPERTY_FMTID}" pid="2" name="V"><vector x:a="1"><lpstr>v</lpstr></vector></p:property></p:Properties>"#,
            namespaces::CUSTOM_PROPERTIES,
            namespaces::VT
        );
        let parsed = deserialize_custom_properties(&xml).unwrap();
        let raw = parsed.properties[0].raw_value.as_ref().unwrap();
        assert_eq!(raw.attr("xmlns"), Some(namespaces::VT));
        assert_eq!(raw.attr("xmlns:x"), Some("urn:x"));
        let written = serialize_custom_properties(&parsed);
        assert_eq!(deserialize_custom_properties(&written).unwrap(), parsed);
    }

    #[test]
    fn test_custom_properties_too_deep_value_does_not_fail_the_part() {
        let deep = format!(
            "{}{}",
            "<vt:vector>".repeat(MAX_FRAGMENT_DEPTH),
            "</vt:vector>".repeat(MAX_FRAGMENT_DEPTH)
        );
        let xml = format!(
            r#"<Properties xmlns="{}" xmlns:vt="{}"><property fmtid="{CUSTOM_PROPERTY_FMTID}" pid="2" name="Deep">{deep}</property><property fmtid="{CUSTOM_PROPERTY_FMTID}" pid="3" name="After"><vt:lpwstr>ok</vt:lpwstr></property></Properties>"#,
            namespaces::CUSTOM_PROPERTIES,
            namespaces::VT
        );
        let parsed = deserialize_custom_properties(&xml).unwrap();
        assert_eq!(parsed.properties, vec![string_prop(3, "After", "ok")]);
    }

    #[test]
    fn test_core_properties_special_chars_and_empty_values_multi_cycle() {
        let props = CoreProperties {
            title: Some("A&B <c> \"d\" 'e'".to_string()),
            subject: Some(String::new()),
            creator: Some("  ".to_string()),
            keywords: Some(" k1, k2 ".to_string()),
            ..Default::default()
        };

        let mut current = props.clone();
        for _ in 0..3 {
            let xml = serialize_core_properties(&current);
            current = deserialize_core_properties(&xml).unwrap();
            assert_eq!(current, props);
        }
    }

    #[test]
    fn test_core_properties_cdata_and_alternate_prefixes() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<core:coreProperties xmlns:core="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:d="http://purl.org/dc/elements/1.1/">
  <d:title><![CDATA[T<1>&]]></d:title>
  <d:creator/>
  <core:keywords>a &amp; b</core:keywords>
</core:coreProperties>"#;

        let props = deserialize_core_properties(xml).unwrap();
        assert_eq!(props.title.as_deref(), Some("T<1>&"));
        assert_eq!(props.creator.as_deref(), Some(""));
        assert_eq!(props.keywords.as_deref(), Some("a & b"));
        assert_eq!(props.subject, None);
    }

    #[test]
    fn test_core_and_custom_properties_resolve_references_like_unescape() {
        let core = r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title> T &amp; t&#33;&#x41; <![CDATA[<c>]]>&lt;</dc:title></cp:coreProperties>"#;
        let props = deserialize_core_properties(core).unwrap();
        assert_eq!(props.title.as_deref(), Some(" T & t!A <c><"));
        assert!(deserialize_core_properties(&core.replace("&amp;", "&nbsp;")).is_err());
        assert!(deserialize_core_properties(&core.replace("&#33;", "&#0;")).is_err());

        let custom = r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Proj&#101;ct&#10;x"><vt:lpwstr>Sheet&amp;Kit&#33;</vt:lpwstr></property></Properties>"#;
        let props = deserialize_custom_properties(custom).unwrap();
        assert_eq!(props.properties.len(), 1);
        assert_eq!(props.properties[0].name, "Project\nx");
        assert_eq!(
            props.properties[0].value,
            CustomPropertyValue::String("Sheet&Kit!".to_string())
        );
        assert!(deserialize_custom_properties(&custom.replace("&amp;", "&nbsp;")).is_err());
    }

    #[test]
    fn test_extended_properties_special_chars_and_empty_values() {
        let props = ExtendedProperties {
            xmlns: namespaces::EXTENDED_PROPERTIES.to_string(),
            xmlns_vt: Some(namespaces::VT.to_string()),
            company: Some("A&B <c> \"d\" 'e'".to_string()),
            manager: Some(String::new()),
            ..Default::default()
        };

        let mut current = props.clone();
        for _ in 0..3 {
            let xml = quick_xml::se::to_string(&current).unwrap();
            current = quick_xml::de::from_str(&xml).unwrap();
            assert_eq!(current, props);
        }
    }
}
