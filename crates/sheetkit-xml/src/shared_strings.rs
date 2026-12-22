//! Shared Strings XML schema structures.
//!
//! Represents `xl/sharedStrings.xml` in the OOXML package.

use std::fmt;

use serde::de::{Error, IgnoredAny, MapAccess, Visitor};
use serde::{Deserialize, Deserializer, Serialize};

use crate::element_budget;
use crate::namespaces;
use crate::raw::XmlFragment;
pub use crate::styles::{
    BoolVal, Color, FontCharset, FontFamily, FontName, FontScheme, FontSize, Underline, VertAlign,
};

/// Shared String Table root element (`xl/sharedStrings.xml`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename = "sst")]
pub struct Sst {
    #[serde(rename = "@xmlns", default = "crate::default_spreadsheet_ml_ns")]
    pub xmlns: String,

    /// Total reference count of shared strings in the workbook.
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    /// Number of unique string entries.
    #[serde(rename = "@uniqueCount", skip_serializing_if = "Option::is_none")]
    pub unique_count: Option<u32>,

    /// Shared string items.
    #[serde(
        rename = "si",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub items: Vec<Si>,
}

/// Shared String Item.
///
/// Phonetic content is not part of the item's text. It is read leniently: a
/// malformed `rPh` or `phoneticPr` keeps what it can instead of failing the part.
#[derive(Debug, Clone, PartialEq, Serialize, Default)]
pub struct Si {
    /// Plain text content.
    #[serde(rename = "t", skip_serializing_if = "Option::is_none")]
    pub t: Option<T>,

    /// Rich text runs (formatted text).
    #[serde(rename = "r")]
    pub r: Vec<R>,

    /// Phonetic guides (furigana) over parts of the text.
    #[serde(rename = "rPh")]
    pub r_ph: Vec<PhoneticText>,

    /// Display settings of the phonetic guides, kept as raw XML; boxed
    /// because most tables have none.
    #[serde(rename = "phoneticPr", skip_serializing_if = "Option::is_none")]
    pub phonetic_pr: Option<Box<XmlFragment>>,
}

/// Element name of [`Si::phonetic_pr`].
const PHONETIC_PR: &str = "phoneticPr";

/// The runs of an item, charged to the element budget.
struct Runs(Vec<R>);

impl<'de> Deserialize<'de> for Runs {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        element_budget::deserialize_vec(deserializer).map(Self)
    }
}

impl<'de> Deserialize<'de> for Si {
    /// Like the derived implementation for `t` and `r`. Every `rPh` is read on
    /// its own rather than as a list, so no sibling is buffered for it.
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct SiVisitor;

        impl<'de> Visitor<'de> for SiVisitor {
            type Value = Si;

            fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str("struct Si")
            }

            fn visit_map<A: MapAccess<'de>>(self, mut map: A) -> Result<Si, A::Error> {
                let mut t: Option<Option<T>> = None;
                let mut r: Option<Runs> = None;
                let mut item = Si::default();
                while let Some(key) = map.next_key::<String>()? {
                    match key.as_str() {
                        "t" if t.is_some() => return Err(A::Error::duplicate_field("t")),
                        "t" => t = Some(map.next_value()?),
                        "r" if r.is_some() => return Err(A::Error::duplicate_field("r")),
                        "r" => r = Some(map.next_value()?),
                        "rPh" => {
                            let run = map.next_value()?;
                            if !item.push_phonetic_text(run) {
                                return Err(element_budget::exhausted());
                            }
                        }
                        PHONETIC_PR if item.phonetic_pr.is_none() => {
                            let PhoneticProperties(properties) = map.next_value()?;
                            if !item.set_phonetic_properties(properties) {
                                return Err(element_budget::exhausted());
                            }
                        }
                        _ => {
                            map.next_value::<IgnoredAny>()?;
                        }
                    }
                }
                item.t = t.flatten();
                item.r = r.map_or_else(Vec::new, |Runs(runs)| runs);
                Ok(item)
            }
        }

        deserializer.deserialize_struct("Si", &["t", "r", "rPh", PHONETIC_PR], SiVisitor)
    }
}

impl Si {
    /// Whether the item holds phonetic guides or their display settings.
    pub fn has_phonetics(&self) -> bool {
        !self.r_ph.is_empty() || self.phonetic_pr.is_some()
    }

    /// Keep `run`; `false` when the element budget is exhausted.
    pub(crate) fn push_phonetic_text(&mut self, run: PhoneticText) -> bool {
        self.r_ph.push(run);
        element_budget::charge(std::mem::size_of::<PhoneticText>() as u64)
    }

    /// Keep `properties`; `false` when the element budget is exhausted.
    pub(crate) fn set_phonetic_properties(&mut self, properties: XmlFragment) -> bool {
        let bytes = properties.retained_bytes() as u64;
        self.phonetic_pr = Some(Box::new(properties));
        element_budget::charge(bytes)
    }
}

/// A phonetic guide (`rPh`) of a shared string item.
#[derive(Debug, Clone, PartialEq, Serialize, Default)]
pub struct PhoneticText {
    /// First character of the base text the guide applies to.
    #[serde(rename = "@sb", skip_serializing_if = "Option::is_none")]
    pub sb: Option<u32>,

    /// End (exclusive) of the base text the guide applies to.
    #[serde(rename = "@eb", skip_serializing_if = "Option::is_none")]
    pub eb: Option<u32>,

    /// The phonetic text.
    #[serde(rename = "t")]
    pub t: T,
}

impl<'de> Deserialize<'de> for PhoneticText {
    /// Unparsable positions read as absent, a missing `t` as empty text; only
    /// the first `t` counts and other content is ignored.
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct PhoneticTextVisitor;

        impl<'de> Visitor<'de> for PhoneticTextVisitor {
            type Value = PhoneticText;

            fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str("a phonetic run")
            }

            fn visit_map<A: MapAccess<'de>>(self, mut map: A) -> Result<Self::Value, A::Error> {
                let (mut sb, mut eb, mut t) = (None, None, None);
                while let Some(key) = map.next_key::<String>()? {
                    match key.as_str() {
                        "@sb" => sb = map.next_value::<String>()?.trim().parse().ok(),
                        "@eb" => eb = map.next_value::<String>()?.trim().parse().ok(),
                        "t" if t.is_none() => {
                            let LenientText(text) = map.next_value()?;
                            t = Some(text);
                        }
                        _ => {
                            map.next_value::<IgnoredAny>()?;
                        }
                    }
                }
                Ok(PhoneticText {
                    sb,
                    eb,
                    t: t.unwrap_or_default(),
                })
            }
        }

        deserializer.deserialize_struct("PhoneticText", &["@sb", "@eb", "t"], PhoneticTextVisitor)
    }
}

/// A `t` element whose child elements, invalid there, are ignored.
struct LenientText(T);

impl<'de> Deserialize<'de> for LenientText {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct TextVisitor;

        impl<'de> Visitor<'de> for TextVisitor {
            type Value = LenientText;

            fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str("a text element")
            }

            fn visit_map<A: MapAccess<'de>>(self, mut map: A) -> Result<Self::Value, A::Error> {
                let mut xml_space = None;
                let mut value = String::new();
                while let Some(key) = map.next_key::<String>()? {
                    match key.as_str() {
                        "@xml:space" | "@space" => xml_space = Some(map.next_value()?),
                        "$text" => value.push_str(&map.next_value::<String>()?),
                        _ => {
                            map.next_value::<IgnoredAny>()?;
                        }
                    }
                }
                let value = crate::xstring::decode_owned(value);
                Ok(LenientText(T { xml_space, value }))
            }
        }

        deserializer.deserialize_struct("T", &["@xml:space", "@space", "$text"], TextVisitor)
    }
}

/// The attributes of `phoneticPr` that the schema defines, as a fragment.
pub(crate) struct PhoneticProperties(pub(crate) XmlFragment);

impl<'de> Deserialize<'de> for PhoneticProperties {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct PropertiesVisitor;

        impl<'de> Visitor<'de> for PropertiesVisitor {
            type Value = PhoneticProperties;

            fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str("phonetic properties")
            }

            fn visit_map<A: MapAccess<'de>>(self, mut map: A) -> Result<Self::Value, A::Error> {
                let mut properties = XmlFragment {
                    name: PHONETIC_PR.to_string(),
                    ..Default::default()
                };
                while let Some(key) = map.next_key::<String>()? {
                    match key.strip_prefix('@') {
                        Some(name @ ("fontId" | "type" | "alignment"))
                            if properties.attr(name).is_none() =>
                        {
                            properties
                                .attributes
                                .push((name.to_string(), map.next_value()?));
                        }
                        _ => {
                            map.next_value::<IgnoredAny>()?;
                        }
                    }
                }
                Ok(PhoneticProperties(properties))
            }
        }

        deserializer.deserialize_struct(
            PHONETIC_PR,
            &["@fontId", "@type", "@alignment"],
            PropertiesVisitor,
        )
    }
}

/// Text element with optional space preservation.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct T {
    #[serde(
        rename = "@xml:space",
        alias = "@space",
        skip_serializing_if = "Option::is_none"
    )]
    pub xml_space: Option<String>,

    /// Decoded text; written and read as `ST_Xstring` (see [`crate::xstring`]).
    #[serde(
        rename = "$value",
        default,
        serialize_with = "crate::xstring::serialize",
        deserialize_with = "crate::xstring::deserialize"
    )]
    pub value: String,
}

/// Rich text run.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct R {
    /// Run properties (formatting).
    #[serde(rename = "rPr", skip_serializing_if = "Option::is_none")]
    pub r_pr: Option<RPr>,

    /// Text content.
    #[serde(rename = "t")]
    pub t: T,
}

/// Run properties (text formatting within a rich text run).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct RPr {
    #[serde(rename = "rFont", skip_serializing_if = "Option::is_none")]
    pub r_font: Option<FontName>,

    /// Character set of the font.
    #[serde(
        rename = "charset",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_charset"
    )]
    pub charset: Option<FontCharset>,

    #[serde(rename = "family", skip_serializing_if = "Option::is_none")]
    pub family: Option<FontFamily>,

    #[serde(rename = "b", skip_serializing_if = "Option::is_none")]
    pub b: Option<BoolVal>,

    #[serde(rename = "i", skip_serializing_if = "Option::is_none")]
    pub i: Option<BoolVal>,

    #[serde(rename = "strike", skip_serializing_if = "Option::is_none")]
    pub strike: Option<BoolVal>,

    /// Outlined characters.
    #[serde(
        rename = "outline",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_flag"
    )]
    pub outline: Option<BoolVal>,

    /// Shadowed characters.
    #[serde(
        rename = "shadow",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_flag"
    )]
    pub shadow: Option<BoolVal>,

    /// Condensed text (Macintosh only).
    #[serde(
        rename = "condense",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_flag"
    )]
    pub condense: Option<BoolVal>,

    /// Extended text (Macintosh only).
    #[serde(
        rename = "extend",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_flag"
    )]
    pub extend: Option<BoolVal>,

    #[serde(rename = "color", skip_serializing_if = "Option::is_none")]
    pub color: Option<Color>,

    #[serde(rename = "sz", skip_serializing_if = "Option::is_none")]
    pub sz: Option<FontSize>,

    #[serde(rename = "u", skip_serializing_if = "Option::is_none")]
    pub u: Option<Underline>,

    #[serde(rename = "vertAlign", skip_serializing_if = "Option::is_none")]
    pub vert_align: Option<VertAlign>,

    #[serde(rename = "scheme", skip_serializing_if = "Option::is_none")]
    pub scheme: Option<FontScheme>,
}

impl Default for Sst {
    fn default() -> Self {
        Self {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            count: Some(0),
            unique_count: Some(0),
            items: vec![],
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_rich_text_properties_preserve_values_and_schema_order() {
        let xml = r#"<rPr><rFont val="Calibri"/><family val="2"/><b val="true"/><i val="false"/><strike val="true"/><color rgb="FF112233"/><sz val="11"/><u val="singleAccounting"/><vertAlign val="superscript"/><scheme val="minor"/></rPr>"#;

        let properties: RPr = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(properties.strike.as_ref().unwrap().val, Some(true));
        assert_eq!(
            properties.u.as_ref().unwrap().val,
            Some("singleAccounting".to_string())
        );
        assert_eq!(properties.vert_align.as_ref().unwrap().val, "superscript");

        let serialized = quick_xml::se::to_string(&properties).unwrap();
        assert!(serialized.find("<rFont").unwrap() < serialized.find("<family").unwrap());
        assert!(serialized.find("<strike").unwrap() < serialized.find("<color").unwrap());
        assert!(serialized.find("<sz").unwrap() < serialized.find("<u ").unwrap());
        assert!(serialized.find("<u ").unwrap() < serialized.find("<vertAlign").unwrap());
        let reparsed: RPr = quick_xml::de::from_str(&serialized).unwrap();
        assert_eq!(properties, reparsed);
    }

    // NOTE: quick-xml's serde Deserializer trims leading whitespace from text
    // events by default (via internal StartTrimmer). This means text like " text"
    // becomes "text" after deserialization. For production use, the higher-level
    // reader should handle whitespace preservation using the raw Reader API.
    // Tests here verify the serde round-trip behavior as-is.

    #[test]
    fn test_sst_default() {
        let sst = Sst::default();
        assert_eq!(sst.xmlns, namespaces::SPREADSHEET_ML);
        assert_eq!(sst.count, Some(0));
        assert_eq!(sst.unique_count, Some(0));
        assert!(sst.items.is_empty());
    }

    #[test]
    fn test_sst_roundtrip() {
        let sst = Sst {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            count: Some(3),
            unique_count: Some(2),
            items: vec![
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Hello".to_string(),
                    }),
                    ..Default::default()
                },
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "World".to_string(),
                    }),
                    ..Default::default()
                },
            ],
        };
        let xml = quick_xml::se::to_string(&sst).unwrap();
        let parsed: Sst = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(sst.count, parsed.count);
        assert_eq!(sst.unique_count, parsed.unique_count);
        assert_eq!(sst.items.len(), parsed.items.len());
        assert_eq!(
            sst.items[0].t.as_ref().unwrap().value,
            parsed.items[0].t.as_ref().unwrap().value
        );
    }

    #[test]
    fn test_sst_with_plain_strings() {
        let sst = Sst {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            count: Some(2),
            unique_count: Some(2),
            items: vec![
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Name".to_string(),
                    }),
                    ..Default::default()
                },
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Age".to_string(),
                    }),
                    ..Default::default()
                },
            ],
        };
        let xml = quick_xml::se::to_string(&sst).unwrap();
        assert!(xml.contains("Name"));
        assert!(xml.contains("Age"));
    }

    #[test]
    fn test_sst_with_rich_text() {
        let sst = Sst {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            count: Some(1),
            unique_count: Some(1),
            items: vec![Si {
                r: vec![
                    R {
                        r_pr: Some(RPr {
                            r_font: Some(FontName {
                                val: "Calibri".to_string(),
                            }),
                            b: Some(BoolVal { val: None }),
                            sz: Some(FontSize { val: 11.0 }),
                            ..Default::default()
                        }),
                        t: T {
                            xml_space: None,
                            value: "Bold".to_string(),
                        },
                    },
                    R {
                        t: T {
                            xml_space: None,
                            value: " Normal".to_string(),
                        },
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
        };

        let xml = quick_xml::se::to_string(&sst).unwrap();
        let parsed: Sst = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.items.len(), 1);
        assert!(parsed.items[0].t.is_none());
        assert_eq!(parsed.items[0].r.len(), 2);
        assert!(parsed.items[0].r[0].r_pr.is_some());
        assert!(parsed.items[0].r[0].r_pr.as_ref().unwrap().b.is_some());
        assert_eq!(parsed.items[0].r[0].t.value, "Bold");
        // String text keeps its surrounding whitespace.
        assert_eq!(parsed.items[0].r[1].t.value, " Normal");
    }

    #[test]
    fn test_parse_real_excel_shared_strings() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="3">
  <si><t>Name</t></si>
  <si><t>Value</t></si>
  <si><t>Description</t></si>
</sst>"#;

        let parsed: Sst = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(parsed.count, Some(4));
        assert_eq!(parsed.unique_count, Some(3));
        assert_eq!(parsed.items.len(), 3);
        assert_eq!(parsed.items[0].t.as_ref().unwrap().value, "Name");
        assert_eq!(parsed.items[1].t.as_ref().unwrap().value, "Value");
        assert_eq!(parsed.items[2].t.as_ref().unwrap().value, "Description");
    }

    #[test]
    fn test_parse_real_excel_rich_text_shared_strings() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si>
    <r>
      <rPr><b/><sz val="11"/><rFont val="Calibri"/></rPr>
      <t>Bold</t>
    </r>
    <r>
      <t> text</t>
    </r>
  </si>
</sst>"#;

        let parsed: Sst = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(parsed.items.len(), 1);
        let item = &parsed.items[0];
        assert!(item.t.is_none());
        assert_eq!(item.r.len(), 2);
        assert!(item.r[0].r_pr.is_some());
        assert!(item.r[0].r_pr.as_ref().unwrap().b.is_some());
        assert_eq!(item.r[0].t.value, "Bold");
        assert_eq!(item.r[1].t.value, " text");
    }

    #[test]
    fn test_text_with_space_preservation() {
        let t = T {
            xml_space: Some("preserve".to_string()),
            value: "  leading spaces  ".to_string(),
        };
        let xml = quick_xml::se::to_string(&t).unwrap();
        assert!(xml.contains("xml:space=\"preserve\""));
        let parsed: T = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.xml_space, Some("preserve".to_string()));
        assert_eq!(parsed.value, "  leading spaces  ");
    }

    #[test]
    fn test_empty_sst_roundtrip() {
        let sst = Sst::default();
        let xml = quick_xml::se::to_string(&sst).unwrap();
        let parsed: Sst = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.items.is_empty());
        assert_eq!(parsed.count, Some(0));
        assert_eq!(parsed.unique_count, Some(0));
    }

    #[test]
    fn test_sst_serialize_structure() {
        let sst = Sst {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            count: Some(1),
            unique_count: Some(1),
            items: vec![Si {
                t: Some(T {
                    xml_space: None,
                    value: "test".to_string(),
                }),
                ..Default::default()
            }],
        };
        let xml = quick_xml::se::to_string(&sst).unwrap();
        assert!(xml.contains("<sst"));
        assert!(xml.contains("<si>"));
        assert!(xml.contains("<t>"));
        assert!(xml.contains("test"));
    }

    /// Parse with serde and with the direct reader, which must agree.
    fn parse_both(xml: &str) -> Sst {
        let serde: Sst = quick_xml::de::from_str(xml).unwrap();
        let options = crate::sst_reader::SstReadOptions {
            raw_text: xml.contains(":space"),
            event_buffer_limit: None,
        };
        let direct = crate::sst_reader::read_shared_strings(xml.as_bytes(), &options)
            .unwrap()
            .unwrap_or_else(|| panic!("left to serde: {xml}"));
        assert_eq!(direct, serde, "{xml}");
        serde
    }

    #[test]
    fn rich_shared_strings_reserialize_without_loss() {
        let xml = concat!(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">"#,
            r#"<si><t>&#26481;</t><rPh sb="0" eb="1"><t xml:space="preserve"> x_x0041_</t></rPh><rPh sb="1" eb="2"><t>y</t></rPh><phoneticPr fontId="1" type="Hiragana" alignment="center"/></si>"#,
            r#"<si><r><rPr><rFont val="MS Gothic"/><charset val="128"/><outline/><shadow/><condense val="0"/><extend/><color indexed="10"/><sz val="11"/></rPr><t>r</t></r><rPh sb="0" eb="1"><t>z</t></rPh><phoneticPr fontId="2"/></si>"#,
            "</sst>"
        );
        let sst = parse_both(xml);
        assert_eq!(sst.items[0].r_ph[0].t.value, " xA");
        assert_eq!(sst.items[0].t.as_ref().unwrap().value, "\u{6771}");
        let written = quick_xml::se::to_string(&sst).unwrap();
        assert_eq!(
            crate::styles::xml_inventory(&written),
            crate::styles::xml_inventory(
                &xml.replace("x_x0041_", "xA")
                    .replace("&#26481;", "\u{6771}")
            )
        );
        assert!(written.contains(r#"<rFont val="MS Gothic"/><charset val="128"/><outline/>"#));
        assert_eq!(parse_both(&written), sst);
    }

    #[test]
    fn malformed_phonetic_content_keeps_what_it_can() {
        let run = |sb, eb, value: &str| PhoneticText {
            sb,
            eb,
            t: T {
                xml_space: None,
                value: value.to_string(),
            },
        };
        for (guide, expected) in [
            (r#"<rPh sb="0" eb="1"/>"#, run(Some(0), Some(1), "")),
            (
                r#"<rPh sb="-1" eb="1.5"><t>p</t></rPh>"#,
                run(None, None, "p"),
            ),
            (
                "<rPh><u><v/></u>x<t>p<b/>q</t><t>r</t></rPh>",
                run(None, None, "pq"),
            ),
        ] {
            for text in ["<t>a</t>", "<r><t>a</t></r>"] {
                let sst = parse_both(&format!("<sst><si>{text}{guide}</si></sst>"));
                assert_eq!(
                    sst.items[0].r_ph,
                    std::slice::from_ref(&expected),
                    "{guide}"
                );
            }
        }
        let sst = parse_both(
            r#"<sst><si><t>a</t><phoneticPr fontId="1" a="b"><u/></phoneticPr><phoneticPr fontId="2"/></si></sst>"#,
        );
        let properties = sst.items[0].phonetic_pr.as_ref().unwrap();
        assert_eq!(properties.to_xml_string(), r#"<phoneticPr fontId="1"/>"#);
    }

    #[test]
    fn phonetic_content_is_charged_to_the_element_budget() {
        let guides = "<rPh><t>p</t></rPh>".repeat(100);
        for xml in [
            format!("<sst><si><t>a</t>{guides}</si></sst>"),
            format!(
                r#"<sst><si><t>a</t><phoneticPr fontId="{}"/></si></sst>"#,
                "1".repeat(4096)
            ),
        ] {
            let _scope = element_budget::ElementBudgetScope::enter(4096);
            assert!(quick_xml::de::from_str::<Sst>(&xml).is_err());
            assert!(element_budget::violation().is_some());
        }
    }
}
