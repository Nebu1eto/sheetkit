//! Direct writer for the shared string table.
//!
//! [`write_shared_strings`] writes the table root and every plain item itself, and
//! hands each item with rich-text runs or phonetic content to quick-xml's
//! serializer, so under [`CharPolicy::Keep`] its output equals
//! `quick_xml::se::to_string` of the equivalent [`Sst`](crate::shared_strings::Sst)
//! byte for byte. Each text value is encoded as `ST_Xstring` and escaped
//! straight into the output, and under [`CharPolicy::Drop`] attribute values
//! are cleared of characters XML 1.0 cannot carry, so no separate save
//! filter pass runs over the written markup.

use crate::raw::{XmlFragment, XmlFragmentChild};
use crate::shared_strings::{
    BoolVal, Color, FontCharset, FontFamily, FontName, FontScheme, FontSize, PhoneticText, RPr, Si,
    Underline, VertAlign, R, T,
};
use crate::sheet_writer::{CharPolicy, SheetWriteError, WorksheetSink, Writer};

/// Root attributes of a shared string table.
#[derive(Debug, Clone, Copy)]
pub struct SharedStringsRoot<'a> {
    /// The `xmlns` attribute.
    pub xmlns: &'a str,
    /// The `count` attribute, omitted when `None`.
    pub count: Option<u32>,
    /// The `uniqueCount` attribute, omitted when `None`.
    pub unique_count: Option<u32>,
}

/// One item of a shared string table.
#[derive(Debug, Clone, Copy)]
pub enum SharedStringItem<'a> {
    /// A plain item, written as an `si` holding one `t` with this
    /// `xml:space` value and text.
    Text {
        /// The `xml:space` attribute, omitted when `None`.
        xml_space: Option<&'a str>,
        /// The decoded text.
        value: &'a str,
    },
    /// A stored item, written as quick-xml writes it.
    Item(&'a Si),
}

/// Writes the shared string table, without the XML declaration, to the sink.
///
/// The root and plain items go to [`WorksheetSink::direct`] in
/// pieces of about 64 KiB; an item with runs or phonetic content goes to
/// [`WorksheetSink::serialized`] as quick-xml writes it. The first sink
/// error stops the writer and returns [`SheetWriteError::Sink`].
pub fn write_shared_strings<'a, S: WorksheetSink>(
    root: SharedStringsRoot<'_>,
    items: impl IntoIterator<Item = SharedStringItem<'a>>,
    policy: CharPolicy,
    sink: &mut S,
) -> Result<(), SheetWriteError> {
    let mut writer = Writer::new(sink, policy);
    writer.buffer.push_str("<sst");
    writer.push_attribute("xmlns", root.xmlns);
    if let Some(count) = root.count {
        writer.push_u32_attribute("count", count);
    }
    if let Some(unique_count) = root.unique_count {
        writer.push_u32_attribute("uniqueCount", unique_count);
    }
    let mut items = items.into_iter().peekable();
    if items.peek().is_none() {
        writer.buffer.push_str("/>");
        return writer.flush();
    }
    writer.buffer.push('>');
    for item in items {
        match item {
            SharedStringItem::Text { xml_space, value } => {
                writer.buffer.push_str("<si>");
                push_t(&mut writer, xml_space, value);
                writer.buffer.push_str("</si>");
            }
            SharedStringItem::Item(si) if !si.r.is_empty() || si.has_phonetics() => {
                writer.serialize_element("si", si)?;
            }
            SharedStringItem::Item(Si { t: None, .. }) => {
                writer.buffer.push_str("<si/>");
            }
            SharedStringItem::Item(Si { t: Some(t), .. }) => {
                writer.buffer.push_str("<si>");
                push_t(&mut writer, t.xml_space.as_deref(), &t.value);
                writer.buffer.push_str("</si>");
            }
        }
        writer.flush_when_full()?;
    }
    writer.buffer.push_str("</sst>");
    writer.flush()
}

/// A `t` element as quick-xml writes [`T`]: `<t/>` for empty text.
fn push_t<S: WorksheetSink>(writer: &mut Writer<'_, S>, xml_space: Option<&str>, value: &str) {
    writer.buffer.push_str("<t");
    if let Some(xml_space) = xml_space {
        writer.push_attribute("xml:space", xml_space);
    }
    if value.is_empty() {
        writer.buffer.push_str("/>");
        return;
    }
    writer.buffer.push('>');
    writer.push_text(&crate::xstring::encode(value));
    writer.buffer.push_str("</t>");
}

/// Most bytes one input byte becomes: a C0 control or the underscore of a
/// literal escape is written as the seven bytes of `_xHHHH_`; markup
/// references are at most six bytes (`&quot;`).
const BYTE_EXPANSION: u64 = 7;

/// Generous bound on the markup around one element or attribute.
const MARKUP_BOUND: u64 = 64;

/// Longest decimal text of a `u32`.
const U32_TEXT_BOUND: u64 = 10;

/// Bound on the `Display` text of an `f64`; the longest is 327 bytes, the
/// negative smallest subnormal written out in full.
const F64_TEXT_BOUND: u64 = 400;

fn text_bound(value: &str) -> u64 {
    u64::try_from(value.len())
        .unwrap_or(u64::MAX)
        .saturating_mul(BYTE_EXPANSION)
}

fn optional_text_bound(value: Option<&str>) -> u64 {
    value.map_or(0, text_bound)
}

/// An upper bound on the bytes [`write_shared_strings`] writes for the
/// table under either policy, computed from value lengths alone.
pub fn shared_strings_len_bound<'a>(
    root: SharedStringsRoot<'_>,
    items: impl IntoIterator<Item = SharedStringItem<'a>>,
) -> u64 {
    let SharedStringsRoot {
        xmlns,
        count: _,
        unique_count: _,
    } = root;
    let root_bound = MARKUP_BOUND
        .saturating_mul(3)
        .saturating_add(U32_TEXT_BOUND.saturating_mul(2))
        .saturating_add(text_bound(xmlns));
    items.into_iter().fold(root_bound, |total, item| {
        let item_bound = match item {
            SharedStringItem::Text { xml_space, value } => {
                MARKUP_BOUND.saturating_add(t_bound_parts(xml_space, value))
            }
            SharedStringItem::Item(si) => si_bound(si),
        };
        total.saturating_add(item_bound)
    })
}

fn t_bound_parts(xml_space: Option<&str>, value: &str) -> u64 {
    MARKUP_BOUND
        .saturating_mul(2)
        .saturating_add(optional_text_bound(xml_space))
        .saturating_add(text_bound(value))
}

fn t_bound(t: &T) -> u64 {
    let T { xml_space, value } = t;
    t_bound_parts(xml_space.as_deref(), value)
}

fn si_bound(si: &Si) -> u64 {
    let Si {
        t,
        r,
        r_ph,
        phonetic_pr,
    } = si;
    r.iter()
        .map(run_bound)
        .chain(r_ph.iter().map(phonetic_text_bound))
        .chain(phonetic_pr.as_deref().map(fragment_bound))
        .fold(
            MARKUP_BOUND.saturating_add(t.as_ref().map_or(0, t_bound)),
            u64::saturating_add,
        )
}

fn phonetic_text_bound(run: &PhoneticText) -> u64 {
    let PhoneticText { sb: _, eb: _, t } = run;
    MARKUP_BOUND
        .saturating_add(U32_TEXT_BOUND.saturating_mul(2))
        .saturating_add(t_bound(t))
}

/// The element name is written twice, or once in longer form as the field
/// name; every byte of it is counted as an escaped one.
fn fragment_bound(fragment: &XmlFragment) -> u64 {
    let XmlFragment {
        name,
        attributes,
        children,
    } = fragment;
    let attributes = attributes.iter().map(|(name, value)| {
        MARKUP_BOUND
            .saturating_add(text_bound(name))
            .saturating_add(text_bound(value))
    });
    let children = children.iter().map(|child| match child {
        XmlFragmentChild::Element(element) => fragment_bound(element),
        XmlFragmentChild::Text(text) => text_bound(text),
    });
    attributes.chain(children).fold(
        MARKUP_BOUND.saturating_add(text_bound(name)),
        u64::saturating_add,
    )
}

fn run_bound(run: &R) -> u64 {
    let R { r_pr, t } = run;
    MARKUP_BOUND
        .saturating_add(r_pr.as_ref().map_or(0, run_properties_bound))
        .saturating_add(t_bound(t))
}

fn run_properties_bound(r_pr: &RPr) -> u64 {
    let RPr {
        r_font,
        charset,
        family,
        b,
        i,
        strike,
        outline,
        shadow,
        condense,
        extend,
        color,
        sz,
        u,
        vert_align,
        scheme,
    } = r_pr;
    let r_font = r_font.as_ref().map_or(0, |FontName { val }| {
        MARKUP_BOUND.saturating_add(text_bound(val))
    });
    let charset = charset
        .as_ref()
        .map_or(0, |FontCharset { val: _ }| MARKUP_BOUND + U32_TEXT_BOUND);
    let family = family
        .as_ref()
        .map_or(0, |FontFamily { val: _ }| MARKUP_BOUND + U32_TEXT_BOUND);
    let flags = [b, i, strike, outline, shadow, condense, extend]
        .into_iter()
        .map(|flag| flag.as_ref().map_or(0, |BoolVal { val: _ }| MARKUP_BOUND))
        .fold(0u64, u64::saturating_add);
    let color = color.as_ref().map_or(
        0,
        |Color {
             auto: _,
             indexed: _,
             rgb,
             theme: _,
             tint: _,
         }| {
            MARKUP_BOUND
                .saturating_mul(6)
                .saturating_add(optional_text_bound(rgb.as_deref()))
                .saturating_add(U32_TEXT_BOUND.saturating_mul(2))
                .saturating_add(F64_TEXT_BOUND)
        },
    );
    let sz = sz
        .as_ref()
        .map_or(0, |FontSize { val: _ }| MARKUP_BOUND + F64_TEXT_BOUND);
    let u = u.as_ref().map_or(0, |Underline { val }| {
        MARKUP_BOUND.saturating_add(optional_text_bound(val.as_deref()))
    });
    let vert_align = vert_align.as_ref().map_or(0, |VertAlign { val }| {
        MARKUP_BOUND.saturating_add(text_bound(val))
    });
    let scheme = scheme.as_ref().map_or(0, |FontScheme { val }| {
        MARKUP_BOUND.saturating_add(text_bound(val))
    });
    [
        r_font, charset, family, flags, color, sz, u, vert_align, scheme,
    ]
    .into_iter()
    .fold(MARKUP_BOUND, u64::saturating_add)
}
