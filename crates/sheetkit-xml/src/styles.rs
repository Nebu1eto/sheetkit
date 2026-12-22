//! Styles XML schema structures.
//!
//! Represents `xl/styles.xml` in the OOXML package. Read a part with
//! [`parse_stylesheet_xml`]: plain serde ignores the content that the model keeps
//! as raw fragments (colors, table style definitions, extension lists, number
//! formats in `mc:AlternateContent`).

use std::fmt;
use std::marker::PhantomData;

use quick_xml::events::Event;
use quick_xml::DeError;
use serde::de::Visitor;
use serde::ser::SerializeStruct;
use serde::{Deserialize, Deserializer, Serialize, Serializer};

use crate::namespaces;
use crate::raw::{
    capture_by_rules, charge_attributes, local_name, name_prefix, read_attributes, CaptureOptions,
    CaptureRule, NameMatch, PartSource, XmlFragment, MAX_FRAGMENT_DEPTH,
};
use crate::worksheet::ElementWriter;
use crate::worksheet_capture::ALTERNATE_CONTENT;

/// Deserialize an optional attribute whose unparsable values read as absent,
/// so that one bad value does not make the whole part unreadable.
fn lenient<'de, D: Deserializer<'de>, V>(
    deserializer: D,
    parse: fn(&str) -> Option<V>,
) -> Result<Option<V>, D::Error> {
    struct Lenient<V>(fn(&str) -> Option<V>, PhantomData<V>);

    impl<V> Visitor<'_> for Lenient<V> {
        type Value = Option<V>;

        fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
            formatter.write_str("an attribute value")
        }

        fn visit_str<E: serde::de::Error>(self, value: &str) -> Result<Self::Value, E> {
            Ok((self.0)(value))
        }
    }

    deserializer.deserialize_str(Lenient(parse, PhantomData))
}

fn parse_u32(text: &str) -> Option<u32> {
    text.trim().parse().ok()
}

pub(crate) fn lenient_u32<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<u32>, D::Error> {
    lenient(deserializer, parse_u32)
}

pub(crate) fn lenient_i32<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<i32>, D::Error> {
    lenient(deserializer, |text| text.trim().parse().ok())
}

pub(crate) fn lenient_bool<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<bool>, D::Error> {
    lenient(deserializer, crate::boolean::parse)
}

/// The `val` attribute of a font property element, as written.
#[derive(Deserialize)]
struct RawVal {
    #[serde(rename = "@val", default)]
    val: Option<String>,
}

/// Read an on/off font property; an unknown spelling reads as absent.
pub(crate) fn lenient_flag<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<BoolVal>, D::Error> {
    Ok(match RawVal::deserialize(deserializer)?.val {
        Some(text) if !text.trim().is_empty() => {
            crate::boolean::parse(&text).map(|val| BoolVal { val: Some(val) })
        }
        _ => Some(BoolVal { val: None }),
    })
}

/// Read a character set; a missing value and one outside `xsd:int` read as
/// absent.
pub(crate) fn lenient_charset<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<FontCharset>, D::Error> {
    let raw = RawVal::deserialize(deserializer)?;
    Ok(raw
        .val
        .and_then(|text| text.trim().parse().ok())
        .map(|val| FontCharset { val }))
}

/// Read a font family; a value outside `u32` reads as absent. The schema allows
/// 0 to 14, but earlier editions allowed every integer.
fn lenient_family<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<FontFamily>, D::Error> {
    let raw = RawVal::deserialize(deserializer)?;
    Ok(raw
        .val
        .and_then(|text| parse_u32(&text))
        .map(|val| FontFamily { val }))
}

/// Read a vertical alignment; a missing value reads as absent.
fn lenient_vert_align<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<VertAlign>, D::Error> {
    let raw = RawVal::deserialize(deserializer)?;
    Ok(raw.val.map(|val| VertAlign { val }))
}

/// Write a list container whose `count` is the number of items it holds.
fn serialize_list<S: Serializer, T: Serialize>(
    serializer: S,
    name: &'static str,
    item: &'static str,
    items: &[T],
) -> Result<S::Ok, S::Error> {
    let mut list = serializer.serialize_struct(name, 2)?;
    list.serialize_field("@count", &items.len())?;
    list.serialize_field(item, items)?;
    list.end()
}

/// Implement `Serialize` for list containers through [`serialize_list`].
macro_rules! serialize_counted {
    ($($container:ident . $field:ident as $item:literal),+ $(,)?) => {$(
        impl Serialize for $container {
            /// Writes the actual number of items, whatever `count` holds.
            fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
                serialize_list(serializer, stringify!($container), $item, &self.$field)
            }
        }
    )+};
}

serialize_counted! {
    Fonts.fonts as "font",
    Fills.fills as "fill",
    Borders.borders as "border",
    CellStyleXfs.xfs as "xf",
    CellXfs.xfs as "xf",
    CellStyles.cell_styles as "cellStyle",
    Dxfs.dxfs as "dxf",
}

/// Stylesheet root element (`xl/styles.xml`).
#[derive(Debug, Clone, PartialEq, Deserialize)]
#[serde(rename = "styleSheet")]
pub struct StyleSheet {
    #[serde(rename = "@xmlns", default = "crate::default_spreadsheet_ml_ns")]
    pub xmlns: String,

    #[serde(rename = "numFmts", skip_serializing_if = "Option::is_none")]
    pub num_fmts: Option<NumFmts>,

    #[serde(rename = "fonts")]
    pub fonts: Fonts,

    #[serde(rename = "fills")]
    pub fills: Fills,

    #[serde(rename = "borders")]
    pub borders: Borders,

    #[serde(rename = "cellStyleXfs", skip_serializing_if = "Option::is_none")]
    pub cell_style_xfs: Option<CellStyleXfs>,

    #[serde(rename = "cellXfs")]
    pub cell_xfs: CellXfs,

    #[serde(rename = "cellStyles", skip_serializing_if = "Option::is_none")]
    pub cell_styles: Option<CellStyles>,

    #[serde(rename = "dxfs", skip_serializing_if = "Option::is_none")]
    pub dxfs: Option<Dxfs>,

    #[serde(rename = "tableStyles", skip_serializing_if = "Option::is_none")]
    pub table_styles: Option<TableStyles>,

    /// Custom color palette and recently used colors, kept as raw XML.
    #[serde(
        rename = "colors",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub colors: Option<XmlFragment>,

    /// Extension list, kept as raw XML.
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,

    /// Original part text, set by [`parse_stylesheet_xml`].
    #[serde(skip)]
    pub source: PartSource<Self>,
}

/// Namespace of `formatCode16`; the prefix is the one Excel uses.
const X16R2: &str = "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main";

// Written by hand because the root declares the namespace of `formatCode16`
// only when a number format has one.
impl Serialize for StyleSheet {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let Self {
            xmlns,
            num_fmts,
            fonts,
            fills,
            borders,
            cell_style_xfs,
            cell_xfs,
            cell_styles,
            dxfs,
            table_styles,
            colors,
            ext_lst,
            source: _,
        } = self;
        let cell_formats = num_fmts.iter().flat_map(|formats| &formats.num_fmts);
        let dxf_formats = dxfs.iter().flat_map(|dxfs| &dxfs.dxfs);
        let has_format_code16 = cell_formats
            .filter(|format| !format.in_alternate)
            .chain(dxf_formats.filter_map(|dxf| dxf.num_fmt.as_ref()))
            .any(|format| format.format_code16.is_some());

        let mut root = serializer.serialize_struct("styleSheet", 15)?;
        root.serialize_field("@xmlns", xmlns)?;
        if has_format_code16 {
            root.serialize_field("@xmlns:mc", namespaces::MC)?;
            root.serialize_field("@mc:Ignorable", "x16r2")?;
            root.serialize_field("@xmlns:x16r2", X16R2)?;
        }
        macro_rules! optional {
            ($($key:literal => $value:ident),* $(,)?) => {
                $(if let Some(value) = $value {
                    root.serialize_field($key, value)?;
                })*
            };
        }
        optional!("numFmts" => num_fmts);
        root.serialize_field("fonts", fonts)?;
        root.serialize_field("fills", fills)?;
        root.serialize_field("borders", borders)?;
        optional!("cellStyleXfs" => cell_style_xfs);
        root.serialize_field("cellXfs", cell_xfs)?;
        optional! {
            "cellStyles" => cell_styles,
            "dxfs" => dxfs,
            "tableStyles" => table_styles,
            "colors" => colors,
            "extLst" => ext_lst,
        }
        root.end()
    }
}

impl StyleSheet {
    /// The text this stylesheet was parsed from while it is unchanged since.
    pub fn unchanged_source(&self) -> Option<&str> {
        self.source.unchanged(self)
    }
}

const RULE_COLORS: u16 = 0;
const RULE_EXT_LST: u16 = 1;
const RULE_TABLE_STYLE: u16 = 2;
const RULE_DXF_EXT_LST: u16 = 3;
const RULE_NUM_FMT_ALTERNATE: u16 = 4;
const RULE_CELL_XF_EXT_LST: u16 = 5;
const RULE_STYLE_XF_EXT_LST: u16 = 6;
const RULE_CELL_STYLE_EXT_LST: u16 = 7;

const STYLESHEET_RULES: [CaptureRule; 8] = [
    CaptureRule {
        id: RULE_COLORS,
        parents: &["styleSheet"],
        name: NameMatch::Exact("colors"),
    },
    CaptureRule {
        id: RULE_EXT_LST,
        parents: &["styleSheet"],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_TABLE_STYLE,
        parents: &["styleSheet", "tableStyles"],
        name: NameMatch::Exact("tableStyle"),
    },
    CaptureRule {
        id: RULE_DXF_EXT_LST,
        parents: &["styleSheet", "dxfs", "dxf"],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_NUM_FMT_ALTERNATE,
        parents: &["styleSheet", "numFmts"],
        name: NameMatch::Exact(ALTERNATE_CONTENT),
    },
    CaptureRule {
        id: RULE_CELL_XF_EXT_LST,
        parents: &["styleSheet", "cellXfs", "xf"],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_STYLE_XF_EXT_LST,
        parents: &["styleSheet", "cellStyleXfs", "xf"],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_CELL_STYLE_EXT_LST,
        parents: &["styleSheet", "cellStyles", "cellStyle"],
        name: NameMatch::Exact("extLst"),
    },
];

/// Parse `xl/styles.xml`, including the content kept as raw fragments, and
/// remember the text for [`StyleSheet::unchanged_source`].
///
/// Fails when serde rejects the part, when a kept fragment nests deeper than
/// [`MAX_FRAGMENT_DEPTH`], or when the active
/// [element budget](crate::element_budget) is exhausted.
pub fn parse_stylesheet_xml(xml: &str) -> Result<StyleSheet, DeError> {
    let mut deserializer = quick_xml::de::Deserializer::from_str(xml);
    deserializer.event_buffer_size(crate::element_budget::event_buffer_limit());
    let mut sheet = StyleSheet::deserialize(&mut deserializer)?;

    let options = CaptureOptions {
        max_depth: MAX_FRAGMENT_DEPTH,
        keep_whitespace_text: false,
    };
    let captured = capture_by_rules(
        xml.as_bytes(),
        &STYLESHEET_RULES,
        &[],
        options,
        namespaces::SPREADSHEET_ML,
    )?;
    if !captured.is_empty() {
        let ignorable = IgnorablePrefixes::of_root(xml)?;
        for item in captured {
            let mut fragment = item.fragment;
            ignorable.keep_on(&mut fragment)?;
            let index = item
                .ordinals
                .last()
                .and_then(|&index| usize::try_from(index).ok());
            match item.rule {
                RULE_COLORS => {
                    sheet.colors.get_or_insert(fragment);
                }
                RULE_EXT_LST => {
                    sheet.ext_lst.get_or_insert(fragment);
                }
                RULE_TABLE_STYLE => {
                    if let Some(table_styles) = sheet.table_styles.as_mut() {
                        table_styles.table_styles.push(fragment);
                    }
                }
                RULE_NUM_FMT_ALTERNATE => {
                    if let Some(num_fmts) = sheet.num_fmts.as_mut() {
                        num_fmts.keep_alternate(fragment);
                    }
                }
                RULE_CELL_XF_EXT_LST => {
                    let xf = index.and_then(|index| sheet.cell_xfs.xfs.get_mut(index));
                    if let Some(xf) = xf {
                        xf.ext_lst.get_or_insert_with(|| Box::new(fragment));
                    }
                }
                RULE_STYLE_XF_EXT_LST => {
                    let xf =
                        index.and_then(|index| sheet.cell_style_xfs.as_mut()?.xfs.get_mut(index));
                    if let Some(xf) = xf {
                        xf.ext_lst.get_or_insert_with(|| Box::new(fragment));
                    }
                }
                RULE_CELL_STYLE_EXT_LST => {
                    let style = index
                        .and_then(|index| sheet.cell_styles.as_mut()?.cell_styles.get_mut(index));
                    if let Some(style) = style {
                        style.ext_lst.get_or_insert(fragment);
                    }
                }
                _ => {
                    let dxf = index.and_then(|index| sheet.dxfs.as_mut()?.dxfs.get_mut(index));
                    if let Some(dxf) = dxf {
                        dxf.ext_lst.get_or_insert(fragment);
                    }
                }
            }
        }
    }

    let snapshot = sheet.clone();
    sheet.source = PartSource::new(xml.to_string(), snapshot);
    Ok(sheet)
}

/// Namespaces that the root's `mc:Ignorable` lets a reader skip. The rewritten
/// root has no such attribute, so fragments that use one of them carry their own.
#[derive(Default)]
pub(crate) struct IgnorablePrefixes {
    /// Markup compatibility prefix and its namespace.
    compatibility: (String, String),
    /// Ignorable prefixes and their namespaces.
    prefixes: Vec<(String, String)>,
}

impl IgnorablePrefixes {
    /// Collect them from the root element of `xml`.
    pub(crate) fn of_root(xml: &str) -> Result<Self, DeError> {
        let mut reader = quick_xml::Reader::from_str(xml);
        let attributes = loop {
            match reader.read_event()? {
                Event::Start(root) | Event::Empty(root) => break read_attributes(&root, true)?,
                Event::Eof => return Ok(Self::default()),
                _ => {}
            }
        };
        let bound = |prefix: &str| {
            attributes
                .iter()
                .find(|(name, _)| name.strip_prefix("xmlns:") == Some(prefix))
                .map(|(_, uri)| (prefix.to_string(), uri.clone()))
        };
        let Some((name, list)) = attributes
            .iter()
            .find(|(name, _)| local_name(name) == "Ignorable")
        else {
            return Ok(Self::default());
        };
        let Some(compatibility) = name_prefix(name).and_then(bound) else {
            return Ok(Self::default());
        };
        Ok(Self {
            compatibility,
            prefixes: list.split_whitespace().filter_map(bound).collect(),
        })
    }

    /// Mark the ignorable namespaces that `fragment` declares on its root.
    /// Fails when the element budget does not cover the added attributes.
    pub(crate) fn keep_on(&self, fragment: &mut XmlFragment) -> Result<(), DeError> {
        let used: Vec<&str> = self
            .prefixes
            .iter()
            .filter(|(prefix, uri)| fragment.attr(&format!("xmlns:{prefix}")) == Some(uri.as_str()))
            .map(|(prefix, _)| prefix.as_str())
            .collect();
        let (prefix, uri) = &self.compatibility;
        let name = format!("{prefix}:Ignorable");
        if used.is_empty() || fragment.attr(&name).is_some() {
            return Ok(());
        }
        let mut added = vec![
            (format!("xmlns:{prefix}"), uri.clone()),
            (name, used.join(" ")),
        ];
        added.retain(|(name, value)| fragment.attr(name) != Some(value.as_str()));
        charge_attributes(&added)?;
        for (name, value) in added {
            fragment.set_attr(&name, value);
        }
        Ok(())
    }
}

/// Number formats container.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
pub struct NumFmts {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "numFmt",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub num_fmts: Vec<NumFmt>,

    /// Number formats offered in several forms (`mc:AlternateContent`), kept as
    /// raw XML and written after the plain ones. `num_fmts` lists what they
    /// define, marked with [`NumFmt::in_alternate`].
    #[serde(skip)]
    pub alternates: Vec<XmlFragment>,
}

impl NumFmts {
    /// Keep `alternate` and list the formats of its `mc:Fallback`, or of its
    /// first `mc:Choice` when it has none.
    fn keep_alternate(&mut self, alternate: XmlFragment) {
        let fallback = alternate.children_named("Fallback").next();
        let branch = fallback.or_else(|| alternate.children_named("Choice").next());
        let formats = branch.into_iter().flat_map(|b| b.children_named("numFmt"));
        self.num_fmts.extend(formats.filter_map(|format| {
            let code16 = format
                .attributes
                .iter()
                .find(|(name, _)| local_name(name) == "formatCode16");
            Some(NumFmt {
                num_fmt_id: format.attr("numFmtId").and_then(parse_u32)?,
                format_code: format.attr("formatCode")?.to_string(),
                format_code16: code16.map(|(_, code)| code.clone()),
                in_alternate: true,
            })
        }));
        self.alternates.push(alternate);
    }
}

impl Serialize for NumFmts {
    /// Writes the actual number of formats, whatever `count` holds.
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut list = ElementWriter::begin(serializer, "NumFmts", &self.alternates)?;
        list.field("@count", &self.num_fmts.len())?;
        for format in self.num_fmts.iter().filter(|format| !format.in_alternate) {
            list.field("numFmt", format)?;
        }
        for alternate in &self.alternates {
            list.extra(alternate)?;
        }
        list.end()
    }
}

/// Individual number format.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct NumFmt {
    #[serde(rename = "@numFmtId")]
    pub num_fmt_id: u32,

    #[serde(rename = "@formatCode")]
    pub format_code: String,

    /// Form of the code for current Excel versions (`x16r2:formatCode16`), which
    /// then ignore `format_code`. The prefix is declared by [`StyleSheet`].
    #[serde(
        rename(serialize = "@x16r2:formatCode16", deserialize = "@formatCode16"),
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub format_code16: Option<String>,

    /// Whether one of [`NumFmts::alternates`] defines the format.
    #[serde(skip)]
    pub in_alternate: bool,
}

/// Fonts container.
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct Fonts {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "font",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub fonts: Vec<Font>,
}

/// Individual font definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Font {
    #[serde(rename = "b", skip_serializing_if = "Option::is_none")]
    pub b: Option<BoolVal>,

    #[serde(rename = "i", skip_serializing_if = "Option::is_none")]
    pub i: Option<BoolVal>,

    #[serde(rename = "strike", skip_serializing_if = "Option::is_none")]
    pub strike: Option<BoolVal>,

    /// Condensed text (Macintosh only).
    #[serde(
        rename = "condense",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_flag"
    )]
    pub condense: Option<BoolVal>,

    /// Extended text (Macintosh only).
    #[serde(
        rename = "extend",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_flag"
    )]
    pub extend: Option<BoolVal>,

    /// Outlined characters.
    #[serde(
        rename = "outline",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_flag"
    )]
    pub outline: Option<BoolVal>,

    /// Shadowed characters.
    #[serde(
        rename = "shadow",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_flag"
    )]
    pub shadow: Option<BoolVal>,

    #[serde(rename = "u", skip_serializing_if = "Option::is_none")]
    pub u: Option<Underline>,

    /// Superscript or subscript.
    #[serde(
        rename = "vertAlign",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_vert_align"
    )]
    pub vert_align: Option<VertAlign>,

    #[serde(rename = "sz", skip_serializing_if = "Option::is_none")]
    pub sz: Option<FontSize>,

    #[serde(rename = "color", skip_serializing_if = "Option::is_none")]
    pub color: Option<Color>,

    #[serde(rename = "name", skip_serializing_if = "Option::is_none")]
    pub name: Option<FontName>,

    #[serde(
        rename = "family",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_family"
    )]
    pub family: Option<FontFamily>,

    /// Character set of the font.
    #[serde(
        rename = "charset",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_charset"
    )]
    pub charset: Option<FontCharset>,

    #[serde(rename = "scheme", skip_serializing_if = "Option::is_none")]
    pub scheme: Option<FontScheme>,
}

/// Fills container.
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct Fills {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "fill",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub fills: Vec<Fill>,
}

/// Individual fill definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Fill {
    #[serde(rename = "patternFill", skip_serializing_if = "Option::is_none")]
    pub pattern_fill: Option<PatternFill>,

    #[serde(rename = "gradientFill", skip_serializing_if = "Option::is_none")]
    pub gradient_fill: Option<GradientFill>,
}

/// Pattern fill definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PatternFill {
    #[serde(rename = "@patternType", skip_serializing_if = "Option::is_none")]
    pub pattern_type: Option<String>,

    #[serde(rename = "fgColor", skip_serializing_if = "Option::is_none")]
    pub fg_color: Option<Color>,

    #[serde(rename = "bgColor", skip_serializing_if = "Option::is_none")]
    pub bg_color: Option<Color>,
}

/// Gradient fill definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct GradientFill {
    /// Gradient type: "linear" or "path".
    #[serde(rename = "@type", skip_serializing_if = "Option::is_none")]
    pub gradient_type: Option<String>,

    /// Rotation angle in degrees for linear gradients.
    #[serde(rename = "@degree", skip_serializing_if = "Option::is_none")]
    pub degree: Option<f64>,

    /// Left coordinate for path gradients (0.0-1.0).
    #[serde(rename = "@left", skip_serializing_if = "Option::is_none")]
    pub left: Option<f64>,

    /// Right coordinate for path gradients (0.0-1.0).
    #[serde(rename = "@right", skip_serializing_if = "Option::is_none")]
    pub right: Option<f64>,

    /// Top coordinate for path gradients (0.0-1.0).
    #[serde(rename = "@top", skip_serializing_if = "Option::is_none")]
    pub top: Option<f64>,

    /// Bottom coordinate for path gradients (0.0-1.0).
    #[serde(rename = "@bottom", skip_serializing_if = "Option::is_none")]
    pub bottom: Option<f64>,

    /// Gradient stops.
    #[serde(
        rename = "stop",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub stops: Vec<GradientStop>,
}

/// A single gradient stop with position and color.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct GradientStop {
    /// Position of this stop (0.0-1.0).
    #[serde(rename = "@position")]
    pub position: f64,

    /// Color at this stop.
    pub color: Color,
}

/// Borders container.
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct Borders {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "border",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub borders: Vec<Border>,
}

/// Individual border definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Border {
    #[serde(
        rename = "@diagonalUp",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub diagonal_up: Option<bool>,

    #[serde(
        rename = "@diagonalDown",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub diagonal_down: Option<bool>,

    /// Whether an outline border applies to the outer edges only.
    #[serde(
        rename = "@outline",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub outline: Option<bool>,

    /// Leading edge border.
    #[serde(rename = "start", skip_serializing_if = "Option::is_none")]
    pub start: Option<BorderSide>,

    /// Trailing edge border.
    #[serde(rename = "end", skip_serializing_if = "Option::is_none")]
    pub end: Option<BorderSide>,

    #[serde(rename = "left", skip_serializing_if = "Option::is_none")]
    pub left: Option<BorderSide>,

    #[serde(rename = "right", skip_serializing_if = "Option::is_none")]
    pub right: Option<BorderSide>,

    #[serde(rename = "top", skip_serializing_if = "Option::is_none")]
    pub top: Option<BorderSide>,

    #[serde(rename = "bottom", skip_serializing_if = "Option::is_none")]
    pub bottom: Option<BorderSide>,

    #[serde(rename = "diagonal", skip_serializing_if = "Option::is_none")]
    pub diagonal: Option<BorderSide>,

    /// Inner vertical border (differential formats).
    #[serde(rename = "vertical", skip_serializing_if = "Option::is_none")]
    pub vertical: Option<BorderSide>,

    /// Inner horizontal border (differential formats).
    #[serde(rename = "horizontal", skip_serializing_if = "Option::is_none")]
    pub horizontal: Option<BorderSide>,
}

/// Border side definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct BorderSide {
    #[serde(rename = "@style", skip_serializing_if = "Option::is_none")]
    pub style: Option<String>,

    #[serde(rename = "color", skip_serializing_if = "Option::is_none")]
    pub color: Option<Color>,
}

/// Cell style XFs container (base style formats).
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct CellStyleXfs {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "xf",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub xfs: Vec<Xf>,
}

/// Cell XFs container (applied cell formats).
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct CellXfs {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "xf",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub xfs: Vec<Xf>,
}

/// Cell format entry.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Xf {
    #[serde(rename = "@numFmtId", skip_serializing_if = "Option::is_none")]
    pub num_fmt_id: Option<u32>,

    #[serde(rename = "@fontId", skip_serializing_if = "Option::is_none")]
    pub font_id: Option<u32>,

    #[serde(rename = "@fillId", skip_serializing_if = "Option::is_none")]
    pub fill_id: Option<u32>,

    #[serde(rename = "@borderId", skip_serializing_if = "Option::is_none")]
    pub border_id: Option<u32>,

    #[serde(rename = "@xfId", skip_serializing_if = "Option::is_none")]
    pub xf_id: Option<u32>,

    #[serde(
        rename = "@applyNumberFormat",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub apply_number_format: Option<bool>,

    #[serde(
        rename = "@applyFont",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub apply_font: Option<bool>,

    #[serde(
        rename = "@applyFill",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub apply_fill: Option<bool>,

    #[serde(
        rename = "@applyBorder",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub apply_border: Option<bool>,

    #[serde(
        rename = "@applyAlignment",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub apply_alignment: Option<bool>,

    #[serde(
        rename = "@applyProtection",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub apply_protection: Option<bool>,

    #[serde(
        rename = "@quotePrefix",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub quote_prefix: Option<bool>,

    /// Whether a pivot table drop-down button is shown.
    #[serde(
        rename = "@pivotButton",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub pivot_button: Option<bool>,

    #[serde(rename = "alignment", skip_serializing_if = "Option::is_none")]
    pub alignment: Option<Alignment>,

    #[serde(rename = "protection", skip_serializing_if = "Option::is_none")]
    pub protection: Option<Protection>,

    /// Extension list, for example of a cell check box, kept as raw XML; boxed
    /// because most formats have none.
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<Box<XmlFragment>>,
}

/// Cell alignment.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Alignment {
    #[serde(rename = "@horizontal", skip_serializing_if = "Option::is_none")]
    pub horizontal: Option<String>,

    #[serde(rename = "@vertical", skip_serializing_if = "Option::is_none")]
    pub vertical: Option<String>,

    #[serde(
        rename = "@wrapText",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub wrap_text: Option<bool>,

    #[serde(
        rename = "@textRotation",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub text_rotation: Option<u32>,

    #[serde(
        rename = "@indent",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub indent: Option<u32>,

    #[serde(
        rename = "@shrinkToFit",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub shrink_to_fit: Option<bool>,

    /// Indent change relative to the cell format (differential formats).
    #[serde(
        rename = "@relativeIndent",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_i32"
    )]
    pub relative_indent: Option<i32>,

    /// Whether the last line of justified text is justified as well.
    #[serde(
        rename = "@justifyLastLine",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub justify_last_line: Option<bool>,

    /// Reading order: 0 context, 1 left to right, 2 right to left.
    #[serde(
        rename = "@readingOrder",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub reading_order: Option<u32>,
}

/// Cell protection.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Protection {
    #[serde(
        rename = "@locked",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub locked: Option<bool>,

    #[serde(
        rename = "@hidden",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub hidden: Option<bool>,
}

/// Cell styles container.
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct CellStyles {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "cellStyle",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub cell_styles: Vec<CellStyle>,
}

/// Individual named cell style.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CellStyle {
    /// Name of the style, empty when the file has none.
    #[serde(rename = "@name", default, skip_serializing_if = "String::is_empty")]
    pub name: String,

    #[serde(rename = "@xfId")]
    pub xf_id: u32,

    #[serde(rename = "@builtinId", skip_serializing_if = "Option::is_none")]
    pub builtin_id: Option<u32>,

    /// Outline level of a built-in outline style.
    #[serde(
        rename = "@iLevel",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub i_level: Option<u32>,

    /// Whether the style is hidden in the user interface.
    #[serde(
        rename = "@hidden",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub hidden: Option<bool>,

    /// Whether a built-in style was modified.
    #[serde(
        rename = "@customBuiltin",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub custom_builtin: Option<bool>,

    /// Extension list, kept as raw XML.
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,
}

/// Differential formats container (for conditional formatting).
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct Dxfs {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "dxf",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub dxfs: Vec<Dxf>,
}

/// Individual differential format.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Dxf {
    #[serde(rename = "font", skip_serializing_if = "Option::is_none")]
    pub font: Option<Font>,

    #[serde(rename = "numFmt", skip_serializing_if = "Option::is_none")]
    pub num_fmt: Option<NumFmt>,

    #[serde(rename = "fill", skip_serializing_if = "Option::is_none")]
    pub fill: Option<Fill>,

    /// Cell alignment.
    #[serde(rename = "alignment", skip_serializing_if = "Option::is_none")]
    pub alignment: Option<Alignment>,

    #[serde(rename = "border", skip_serializing_if = "Option::is_none")]
    pub border: Option<Border>,

    /// Cell protection.
    #[serde(rename = "protection", skip_serializing_if = "Option::is_none")]
    pub protection: Option<Protection>,

    /// Extension list, kept as raw XML.
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,
}

/// Table styles container.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
pub struct TableStyles {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(rename = "@defaultTableStyle", skip_serializing_if = "Option::is_none")]
    pub default_table_style: Option<String>,

    #[serde(rename = "@defaultPivotStyle", skip_serializing_if = "Option::is_none")]
    pub default_pivot_style: Option<String>,

    /// Custom `tableStyle` definitions, kept as raw XML.
    #[serde(rename = "tableStyle", skip_deserializing, default)]
    pub table_styles: Vec<XmlFragment>,
}

impl Serialize for TableStyles {
    /// Writes the actual number of definitions, whatever `count` holds.
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut element = serializer.serialize_struct("TableStyles", 4)?;
        element.serialize_field("@count", &self.table_styles.len())?;
        if let Some(name) = &self.default_table_style {
            element.serialize_field("@defaultTableStyle", name)?;
        }
        if let Some(name) = &self.default_pivot_style {
            element.serialize_field("@defaultPivotStyle", name)?;
        }
        element.serialize_field("tableStyle", &self.table_styles)?;
        element.end()
    }
}

/// Color definition (used across fonts, fills, borders).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Color {
    #[serde(
        rename = "@auto",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub auto: Option<bool>,

    #[serde(
        rename = "@indexed",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub indexed: Option<u32>,

    #[serde(rename = "@rgb", skip_serializing_if = "Option::is_none")]
    pub rgb: Option<String>,

    #[serde(
        rename = "@theme",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub theme: Option<u32>,

    #[serde(rename = "@tint", skip_serializing_if = "Option::is_none")]
    pub tint: Option<f64>,
}

/// Boolean value wrapper (used for bold, italic, etc.).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BoolVal {
    #[serde(
        rename = "@val",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub val: Option<bool>,
}

/// Underline.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Underline {
    #[serde(rename = "@val", skip_serializing_if = "Option::is_none")]
    pub val: Option<String>,
}

/// Vertical text alignment: `superscript`, `subscript`, or `baseline`.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct VertAlign {
    #[serde(rename = "@val")]
    pub val: String,
}

/// Font character set.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct FontCharset {
    #[serde(rename = "@val")]
    pub val: i32,
}

/// Font size.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct FontSize {
    #[serde(rename = "@val")]
    pub val: f64,
}

/// Font name.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct FontName {
    #[serde(rename = "@val")]
    pub val: String,
}

/// Font family.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct FontFamily {
    #[serde(rename = "@val")]
    pub val: u32,
}

/// Font scheme (theme-based).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct FontScheme {
    #[serde(rename = "@val")]
    pub val: String,
}

impl Default for StyleSheet {
    /// Creates an Excel-compatible minimal default stylesheet.
    ///
    /// This includes:
    /// - 1 default font (Calibri, 11pt)
    /// - 2 required fills (none, gray125)
    /// - 1 empty border
    /// - 1 cellStyleXf
    /// - 1 cellXf (Normal style)
    /// - 1 cellStyle ("Normal")
    fn default() -> Self {
        Self {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            num_fmts: None,
            fonts: Fonts {
                count: Some(1),
                fonts: vec![Font {
                    sz: Some(FontSize { val: 11.0 }),
                    color: Some(Color {
                        theme: Some(1),
                        ..Default::default()
                    }),
                    name: Some(FontName {
                        val: "Calibri".to_string(),
                    }),
                    family: Some(FontFamily { val: 2 }),
                    scheme: Some(FontScheme {
                        val: "minor".to_string(),
                    }),
                    ..Default::default()
                }],
            },
            fills: Fills {
                count: Some(2),
                fills: vec![
                    Fill {
                        pattern_fill: Some(PatternFill {
                            pattern_type: Some("none".to_string()),
                            fg_color: None,
                            bg_color: None,
                        }),
                        ..Default::default()
                    },
                    Fill {
                        pattern_fill: Some(PatternFill {
                            pattern_type: Some("gray125".to_string()),
                            fg_color: None,
                            bg_color: None,
                        }),
                        ..Default::default()
                    },
                ],
            },
            borders: Borders {
                count: Some(1),
                borders: vec![Border {
                    left: Some(BorderSide {
                        ..Default::default()
                    }),
                    right: Some(BorderSide {
                        ..Default::default()
                    }),
                    top: Some(BorderSide {
                        ..Default::default()
                    }),
                    bottom: Some(BorderSide {
                        ..Default::default()
                    }),
                    diagonal: Some(BorderSide {
                        ..Default::default()
                    }),
                    ..Default::default()
                }],
            },
            cell_style_xfs: Some(CellStyleXfs {
                count: Some(1),
                xfs: vec![Xf {
                    num_fmt_id: Some(0),
                    font_id: Some(0),
                    fill_id: Some(0),
                    border_id: Some(0),
                    ..Default::default()
                }],
            }),
            cell_xfs: CellXfs {
                count: Some(1),
                xfs: vec![Xf {
                    num_fmt_id: Some(0),
                    font_id: Some(0),
                    fill_id: Some(0),
                    border_id: Some(0),
                    xf_id: Some(0),
                    ..Default::default()
                }],
            },
            cell_styles: Some(CellStyles {
                count: Some(1),
                cell_styles: vec![CellStyle {
                    name: "Normal".to_string(),
                    builtin_id: Some(0),
                    ..Default::default()
                }],
            }),
            dxfs: None,
            table_styles: None,
            colors: None,
            ext_lst: None,
            source: PartSource::default(),
        }
    }
}

/// Every element, attribute, and text of a document as sorted paths, with
/// boolean spellings unified: what a rewrite must not lose.
#[cfg(test)]
pub(crate) fn xml_inventory(xml: &str) -> Vec<String> {
    fn enter(
        start: &quick_xml::events::BytesStart<'_>,
        parent: &str,
        items: &mut Vec<String>,
    ) -> String {
        let path = format!("{parent}/{}", local_name(start.name().as_ref()));
        for (name, value) in read_attributes(start, false).unwrap() {
            let value = match value.as_str() {
                "true" => "1",
                "false" => "0",
                other => other,
            };
            items.push(format!("{path}@{name}={value}"));
        }
        items.push(path.clone());
        path
    }

    let mut reader = quick_xml::Reader::from_str(xml);
    let mut open = vec![String::new()];
    let mut items = Vec::new();
    loop {
        let parent = open.last().cloned().unwrap();
        match reader.read_event().unwrap() {
            Event::Start(start) => open.push(enter(&start, &parent, &mut items)),
            Event::Empty(start) => {
                enter(&start, &parent, &mut items);
            }
            Event::End(_) => {
                open.pop();
            }
            Event::Text(text) if !text.trim().is_empty() => {
                items.push(format!("{parent}#{}", &*text));
            }
            Event::Eof => break,
            _ => {}
        }
    }
    items.sort();
    items
}

#[cfg(test)]
mod tests {
    use super::*;

    const RICH_STYLES: &str = concat!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
        r#"<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>"#,
        r#"<font><b/><condense val="0"/><extend/><outline/><shadow/><vertAlign val="superscript"/><sz val="11"/><color indexed="8"/><name val="MS Gothic"/><charset val="128"/></font></fonts>"#,
        r#"<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>"#,
        r#"<borders count="2"><border outline="0"><left/><right/><top/><bottom/><diagonal/></border>"#,
        r#"<border><start style="thin"/><end style="thick"/></border></borders>"#,
        r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
        r#"<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#,
        r#"<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" pivotButton="1" quotePrefix="1" applyAlignment="1">"#,
        r#"<alignment horizontal="distributed" justifyLastLine="1" readingOrder="2" relativeIndent="-1"/></xf></cellXfs>"#,
        r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0" customBuiltin="1" hidden="1" iLevel="1"/></cellStyles>"#,
        r#"<dxfs count="2"><dxf><font><b/></font></dxf><dxf><font><b/></font><alignment horizontal="center"/>"#,
        r#"<border><left/><vertical style="thin"/><horizontal style="thin"/></border><protection locked="0"/>"#,
        r#"<extLst><ext uri="{D}"><note>x</note></ext></extLst></dxf></dxfs>"#,
        r#"<tableStyles count="2" defaultTableStyle="Mine"><tableStyle name="Mine" pivot="0" count="1"><tableStyleElement type="wholeTable" dxfId="0"/></tableStyle><tableStyle name="Other" count="0"/></tableStyles>"#,
        r#"<colors><indexedColors><rgbColor rgb="00112233"/></indexedColors><mruColors><color rgb="FF010203"/></mruColors></colors>"#,
        r#"<extLst><ext uri="{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}" xmlns:x14="urn:x14"><x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1"/></ext></extLst>"#,
        "</styleSheet>"
    );

    #[test]
    fn rich_stylesheet_reserializes_without_loss() {
        let sheet = parse_stylesheet_xml(RICH_STYLES).unwrap();
        let written = quick_xml::se::to_string(&sheet).unwrap();
        assert_eq!(xml_inventory(&written), xml_inventory(RICH_STYLES));
        // The fixture is in schema order, so the output must keep that order.
        let elements = |xml: &str| -> Vec<String> {
            xml.split('<')
                .skip(1)
                .filter(|tag| !tag.starts_with(['/', '?']))
                .map(|tag| tag.split([' ', '/', '>']).next().unwrap_or("").to_string())
                .collect()
        };
        assert_eq!(elements(&written), elements(RICH_STYLES));
        assert!(sheet.dxfs.as_ref().unwrap().dxfs[0].ext_lst.is_none());
        assert_eq!(parse_stylesheet_xml(&written).unwrap(), sheet);
    }

    #[test]
    fn unchanged_source_holds_until_the_model_changes() {
        let mut sheet = parse_stylesheet_xml(RICH_STYLES).unwrap();
        assert_eq!(sheet.unchanged_source(), Some(RICH_STYLES));
        assert_eq!(sheet, parse_stylesheet_xml(RICH_STYLES).unwrap());
        assert_eq!(sheet.clone().unchanged_source(), Some(RICH_STYLES));

        sheet.fonts.fonts.push(Font::default());
        assert_eq!(sheet.unchanged_source(), None);
        let written = quick_xml::se::to_string(&sheet).unwrap();
        assert!(written.contains(r#"<fonts count="3">"#), "{written}");
        sheet.fonts.fonts.pop();
        assert_eq!(sheet.unchanged_source(), Some(RICH_STYLES));

        sheet.colors = None;
        assert_eq!(sheet.unchanged_source(), None);
        assert_eq!(StyleSheet::default().unchanged_source(), None);
    }

    #[test]
    fn extended_number_formats_and_cell_formats_survive_a_rewrite() {
        let xml = format!(
            r#"<styleSheet xmlns="{main}" xmlns:mc="{mc}" mc:Ignorable="n" xmlns:n="{X16R2}" xmlns:x14="urn:x14"><numFmts count="3"><mc:AlternateContent><mc:Choice Requires="n"><numFmt numFmtId="166" formatCode="0.0" n:formatCode16="0.00"/></mc:Choice><mc:Fallback><numFmt numFmtId="166" formatCode="0.0"/></mc:Fallback></mc:AlternateContent><numFmt numFmtId="164" formatCode="d/m" n:formatCode16="[$-x]d&quot;/&quot;m"/><numFmt numFmtId="165" formatCode="0"/></numFmts><fonts count="1"><font><family val="-1"/><charset val="-1"/></font></fonts><fills count="0"/><borders count="0"/><cellStyleXfs count="2"><xf/><xf><extLst><ext uri="s"/></extLst></xf></cellStyleXfs><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="0"><extLst><ext uri="x"><x14:a b="1"/></ext></extLst></xf><xf/></cellXfs><cellStyles count="2"><cellStyle name="Normal" xfId="0"><extLst/></cellStyle><cellStyle xfId="0"/></cellStyles></styleSheet>"#,
            main = namespaces::SPREADSHEET_ML,
            mc = namespaces::MC,
        );
        let sheet = parse_stylesheet_xml(&xml).unwrap();
        let formats = sheet.num_fmts.as_ref().unwrap();
        let listed: Vec<_> = formats
            .num_fmts
            .iter()
            .map(|format| {
                (
                    format.num_fmt_id,
                    format.format_code.as_str(),
                    format.in_alternate,
                )
            })
            .collect();
        assert_eq!(
            listed,
            [(164, "d/m", false), (165, "0", false), (166, "0.0", true)]
        );
        assert!(sheet.cell_xfs.xfs[0].ext_lst.is_none());
        assert_eq!(sheet.fonts.fonts[0].family, None);

        let written = quick_xml::se::to_string(&sheet).unwrap();
        let root = format!(
            r#"<styleSheet xmlns="{}" xmlns:mc="{}" mc:Ignorable="x16r2" xmlns:x16r2="{X16R2}"><numFmts count="3">"#,
            namespaces::SPREADSHEET_ML,
            namespaces::MC,
        );
        assert!(written.starts_with(&root), "{written}");
        for text in [
            r#"<numFmt numFmtId="164" formatCode="d/m" x16r2:formatCode16="[$-x]d&quot;/&quot;m"/>"#,
            r#"n:formatCode16="0.00"/></mc:Choice><mc:Fallback><numFmt numFmtId="166" formatCode="0.0"/>"#,
            r#"<charset val="-1"/>"#,
            r#"<cellStyleXfs count="2"><xf/><xf><extLst><ext uri="s"/></extLst></xf></cellStyleXfs>"#,
            r#"<ext uri="x"><x14:a b="1"/></ext></extLst></xf><xf/></cellXfs>"#,
            r#"<cellStyle name="Normal" xfId="0"><extLst/></cellStyle><cellStyle xfId="0"/>"#,
        ] {
            assert!(written.contains(text), "{text}: {written}");
        }
        let mut reread = parse_stylesheet_xml(&written).unwrap();
        assert_eq!(quick_xml::se::to_string(&reread).unwrap(), written);

        // The root names the namespace only while a format uses it.
        for format in &mut reread.num_fmts.as_mut().unwrap().num_fmts {
            format.format_code16 = None;
        }
        let plain = quick_xml::se::to_string(&reread).unwrap();
        assert!(
            !plain.starts_with(&root) && !plain.contains("x16r2"),
            "{plain}"
        );
    }

    #[test]
    fn unparsable_style_values_read_as_absent() {
        let alignment =
            r#"horizontal="distributed" justifyLastLine="1" readingOrder="2" relativeIndent="-1""#;
        let xml = RICH_STYLES
            .replace(
                alignment,
                r#"horizontal="left" textRotation="-45" indent="1.5" readingOrder="x" justifyLastLine="maybe""#,
            )
            .replace(r#"<charset val="128"/>"#, r#"<charset val="wide"/>"#)
            .replace(r#"<shadow/>"#, r#"<shadow val="maybe"/>"#)
            .replace(r#"<vertAlign val="superscript"/>"#, "<vertAlign/>")
            .replace(r#"<color indexed="8"/>"#, r#"<color indexed="-8"/>"#);
        let sheet = parse_stylesheet_xml(&xml).unwrap();
        assert_eq!(
            sheet.cell_xfs.xfs[1].alignment,
            Some(Alignment {
                horizontal: Some("left".to_string()),
                ..Default::default()
            })
        );
        let font = &sheet.fonts.fonts[1];
        assert_eq!((&font.charset, &font.vert_align), (&None, &None));
        assert_eq!(
            (&font.shadow, &font.color),
            (&None, &Some(Color::default()))
        );
    }

    #[test]
    fn fragments_carry_the_root_declarations_they_rely_on() {
        let xml = RICH_STYLES
            .replace(
                "<styleSheet ",
                r#"<styleSheet xmlns:mc="urn:mc" mc:Ignorable="x14ac xr9" xmlns:x14ac="urn:x14ac" xmlns:xr9="urn:xr9" "#,
            )
            .replace(r#"name="Mine" pivot"#, r#"name="Mine" xr9:uid="{1}" pivot"#);
        let sheet = parse_stylesheet_xml(&xml).unwrap();
        let styles = &sheet.table_styles.as_ref().unwrap().table_styles;
        assert_eq!(styles[0].attr("xr9:uid"), Some("{1}"));
        assert_eq!(styles[0].attr("xmlns:xr9"), Some("urn:xr9"));
        assert_eq!(styles[0].attr("xmlns:mc"), Some("urn:mc"));
        assert_eq!(styles[0].attr("mc:Ignorable"), Some("xr9"));
        assert_eq!(styles[1].attr("mc:Ignorable"), None);
    }

    #[test]
    fn test_xf_apply_protection_and_quote_prefix_roundtrip() {
        let xml = r#"<xf numFmtId="0" applyProtection="true" quotePrefix="true"><protection locked="false"/></xf>"#;

        let xf: Xf = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(xf.apply_protection, Some(true));
        assert_eq!(xf.quote_prefix, Some(true));

        let serialized = quick_xml::se::to_string(&xf).unwrap();
        assert!(serialized.contains("applyProtection=\"true\""));
        assert!(serialized.contains("quotePrefix=\"true\""));
        let reparsed: Xf = quick_xml::de::from_str(&serialized).unwrap();
        assert_eq!(xf, reparsed);
    }

    #[test]
    fn test_stylesheet_default() {
        let ss = StyleSheet::default();
        assert_eq!(ss.xmlns, namespaces::SPREADSHEET_ML);

        // 1 default font
        assert_eq!(ss.fonts.fonts.len(), 1);
        assert_eq!(ss.fonts.count, Some(1));
        let font = &ss.fonts.fonts[0];
        assert_eq!(font.sz.as_ref().unwrap().val, 11.0);
        assert_eq!(font.name.as_ref().unwrap().val, "Calibri");
        assert_eq!(font.family.as_ref().unwrap().val, 2);
        assert_eq!(font.scheme.as_ref().unwrap().val, "minor");

        // 2 required fills (none, gray125)
        assert_eq!(ss.fills.fills.len(), 2);
        assert_eq!(ss.fills.count, Some(2));
        assert_eq!(
            ss.fills.fills[0]
                .pattern_fill
                .as_ref()
                .unwrap()
                .pattern_type,
            Some("none".to_string())
        );
        assert_eq!(
            ss.fills.fills[1]
                .pattern_fill
                .as_ref()
                .unwrap()
                .pattern_type,
            Some("gray125".to_string())
        );

        // 1 border
        assert_eq!(ss.borders.borders.len(), 1);
        assert_eq!(ss.borders.count, Some(1));

        // 1 cellStyleXf
        assert!(ss.cell_style_xfs.is_some());
        assert_eq!(ss.cell_style_xfs.as_ref().unwrap().xfs.len(), 1);

        // 1 cellXf
        assert_eq!(ss.cell_xfs.xfs.len(), 1);
        assert_eq!(ss.cell_xfs.count, Some(1));
        let xf = &ss.cell_xfs.xfs[0];
        assert_eq!(xf.num_fmt_id, Some(0));
        assert_eq!(xf.font_id, Some(0));
        assert_eq!(xf.fill_id, Some(0));
        assert_eq!(xf.border_id, Some(0));

        // 1 cellStyle
        assert!(ss.cell_styles.is_some());
        let styles = ss.cell_styles.as_ref().unwrap();
        assert_eq!(styles.cell_styles.len(), 1);
        assert_eq!(styles.cell_styles[0].name, "Normal");
        assert_eq!(styles.cell_styles[0].xf_id, 0);
        assert_eq!(styles.cell_styles[0].builtin_id, Some(0));
    }

    #[test]
    fn test_stylesheet_roundtrip() {
        let ss = StyleSheet::default();
        let xml = quick_xml::se::to_string(&ss).unwrap();
        let parsed: StyleSheet = quick_xml::de::from_str(&xml).unwrap();

        assert_eq!(ss.xmlns, parsed.xmlns);
        assert_eq!(ss.fonts.fonts.len(), parsed.fonts.fonts.len());
        assert_eq!(ss.fills.fills.len(), parsed.fills.fills.len());
        assert_eq!(ss.borders.borders.len(), parsed.borders.borders.len());
        assert_eq!(ss.cell_xfs.xfs.len(), parsed.cell_xfs.xfs.len());
    }

    #[test]
    fn test_parse_real_excel_styles_minimal() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1">
    <font>
      <sz val="11"/>
      <color theme="1"/>
      <name val="Calibri"/>
      <family val="2"/>
      <scheme val="minor"/>
    </font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1">
    <border>
      <left/>
      <right/>
      <top/>
      <bottom/>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>"#;

        let parsed: StyleSheet = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(parsed.fonts.fonts.len(), 1);
        assert_eq!(parsed.fonts.fonts[0].sz.as_ref().unwrap().val, 11.0);
        assert_eq!(parsed.fonts.fonts[0].name.as_ref().unwrap().val, "Calibri");
        assert_eq!(parsed.fills.fills.len(), 2);
        assert_eq!(parsed.borders.borders.len(), 1);
        assert_eq!(parsed.cell_xfs.xfs.len(), 1);
        assert_eq!(parsed.cell_xfs.xfs[0].num_fmt_id, Some(0));
    }

    #[test]
    fn test_font_with_bold_italic() {
        let font = Font {
            b: Some(BoolVal { val: None }),
            i: Some(BoolVal { val: None }),
            sz: Some(FontSize { val: 12.0 }),
            name: Some(FontName {
                val: "Arial".to_string(),
            }),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&font).unwrap();
        assert!(xml.contains("<b"));
        assert!(xml.contains("<i"));
        let parsed: Font = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.b.is_some());
        assert!(parsed.i.is_some());
        assert_eq!(parsed.sz.unwrap().val, 12.0);
    }

    #[test]
    fn test_font_boolean_values_parse_ooxml_lexical_forms() {
        let font: Font = quick_xml::de::from_str(
            r#"<font><b val="0"/><i val="1"/><strike val="false"/></font>"#,
        )
        .unwrap();

        assert_eq!(font.b.unwrap().val, Some(false));
        assert_eq!(font.i.unwrap().val, Some(true));
        assert_eq!(font.strike.unwrap().val, Some(false));
    }

    #[test]
    fn test_font_boolean_value_without_val_remains_unspecified() {
        let font: Font = quick_xml::de::from_str(r#"<font><b/></font>"#).unwrap();

        assert_eq!(font.b.unwrap().val, None);
    }

    #[test]
    fn test_color_rgb() {
        let color = Color {
            rgb: Some("FF0000FF".to_string()),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&color).unwrap();
        assert!(xml.contains("rgb=\"FF0000FF\""));
        let parsed: Color = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.rgb, Some("FF0000FF".to_string()));
    }

    #[test]
    fn test_color_theme_with_tint() {
        let color = Color {
            theme: Some(4),
            tint: Some(0.399_975_585_192_419_2),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&color).unwrap();
        let parsed: Color = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.theme, Some(4));
        assert!(parsed.tint.is_some());
    }

    #[test]
    fn test_border_with_style() {
        let border = Border {
            left: Some(BorderSide {
                style: Some("thin".to_string()),
                color: Some(Color {
                    auto: Some(true),
                    ..Default::default()
                }),
            }),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&border).unwrap();
        assert!(xml.contains("style=\"thin\""));
        let parsed: Border = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(
            parsed.left.as_ref().unwrap().style,
            Some("thin".to_string())
        );
        assert_eq!(
            parsed.left.as_ref().unwrap().color.as_ref().unwrap().auto,
            Some(true)
        );
    }

    #[test]
    fn test_xf_with_alignment() {
        let xf = Xf {
            num_fmt_id: Some(0),
            font_id: Some(0),
            fill_id: Some(0),
            border_id: Some(0),
            xf_id: Some(0),
            apply_alignment: Some(true),
            alignment: Some(Alignment {
                horizontal: Some("center".to_string()),
                vertical: Some("center".to_string()),
                wrap_text: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&xf).unwrap();
        assert!(xml.contains("alignment"));
        assert!(xml.contains("horizontal=\"center\""));
        let parsed: Xf = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.alignment.is_some());
        let align = parsed.alignment.unwrap();
        assert_eq!(align.horizontal, Some("center".to_string()));
        assert_eq!(align.vertical, Some("center".to_string()));
        assert_eq!(align.wrap_text, Some(true));
    }

    #[test]
    fn test_num_fmt() {
        let nf = NumFmt {
            num_fmt_id: 164,
            format_code: "#,##0.00_ ".to_string(),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&nf).unwrap();
        let parsed: NumFmt = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.num_fmt_id, 164);
        assert_eq!(parsed.format_code, "#,##0.00_ ");
    }

    #[test]
    fn test_optional_fields_not_serialized() {
        let ss = StyleSheet::default();
        let xml = quick_xml::se::to_string(&ss).unwrap();
        // numFmts is None, so it should not appear
        assert!(!xml.contains("numFmts"));
        // dxfs is None
        assert!(!xml.contains("dxfs"));
        // tableStyles is None
        assert!(!xml.contains("tableStyles"));
    }

    #[test]
    fn test_cell_style_roundtrip() {
        let style = CellStyle {
            name: "Heading 1".to_string(),
            xf_id: 1,
            builtin_id: Some(16),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&style).unwrap();
        let parsed: CellStyle = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.name, "Heading 1");
        assert_eq!(parsed.xf_id, 1);
        assert_eq!(parsed.builtin_id, Some(16));
    }
}
