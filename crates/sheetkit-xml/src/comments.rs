//! Comments XML schema structures.
//!
//! Represents `xl/comments{N}.xml` in the OOXML package.

use std::fmt;

use serde::de::{IgnoredAny, MapAccess, Visitor};
use serde::ser::SerializeStruct;
use serde::{Deserialize, Deserializer, Serialize, Serializer};

use crate::namespaces;
use crate::raw::{
    capture_by_rules, charge_attributes, CaptureOptions, CaptureRule, NameMatch, PartSource,
    XmlFragment, MAX_FRAGMENT_DEPTH,
};
pub use crate::shared_strings::{BoolVal as BoldFlag, FontSize, RPr as CommentRunProperties};
use crate::shared_strings::{
    Color, FontCharset, FontFamily, FontName, FontScheme, PhoneticProperties, PhoneticText,
    Underline, VertAlign,
};

/// Comments root element.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename = "comments")]
pub struct Comments {
    #[serde(rename = "@xmlns", default = "crate::default_spreadsheet_ml_ns")]
    pub xmlns: String,

    #[serde(rename = "authors")]
    pub authors: Authors,

    #[serde(rename = "commentList")]
    pub comment_list: CommentList,

    /// Extension list, filled by [`parse_comments_xml`].
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,

    /// Source text and the state it was parsed into.
    #[serde(skip)]
    pub source: PartSource<Self>,
}

impl Comments {
    /// The original part text when the model is unchanged since it was parsed.
    ///
    /// Always `None` for a model that was not read with [`parse_comments_xml`].
    pub fn unchanged_source(&self) -> Option<&str> {
        self.source.unchanged(self)
    }
}

/// Authors container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Authors {
    #[serde(rename = "author", default)]
    pub authors: Vec<String>,
}

/// Comment list container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CommentList {
    #[serde(rename = "comment", default)]
    pub comments: Vec<Comment>,
}

/// Individual comment.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Comment {
    #[serde(rename = "@ref")]
    pub r#ref: String,

    #[serde(rename = "@authorId")]
    pub author_id: u32,

    /// Unique identifier (GUID) of the comment.
    #[serde(rename = "@guid", skip_serializing_if = "Option::is_none", default)]
    pub guid: Option<String>,

    /// Identifier of the legacy shape. Kept as written, because nothing in
    /// SheetKit reads it and producers disagree on its meaning.
    #[serde(rename = "@shapeId", skip_serializing_if = "Option::is_none", default)]
    pub shape_id: Option<String>,

    #[serde(rename = "text")]
    pub text: CommentText,

    /// Display properties of the note box, filled by [`parse_comments_xml`].
    #[serde(
        rename = "commentPr",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub comment_pr: Option<Box<XmlFragment>>,

    /// The markup compatibility block that some producers write in place of
    /// [`Self::comment_pr`], filled by [`parse_comments_xml`].
    #[serde(
        rename = "mc:AlternateContent",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub alternate_content: Option<Box<XmlFragment>>,
}

/// Comment text content.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CommentText {
    /// Text runs in document order; see [`CommentRun::direct`].
    pub runs: Vec<CommentRun>,

    /// Phonetic guides (furigana); not part of the comment's text.
    pub r_ph: Vec<PhoneticText>,

    /// Display settings of the phonetic guides.
    pub phonetic_pr: Option<Box<XmlFragment>>,
}

impl Serialize for CommentText {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut element = serializer.serialize_struct("CommentText", 4)?;
        for run in &self.runs {
            if run.direct && run.rpr.is_none() {
                element.serialize_field("t", &RunText::new(run))?;
            } else {
                element.serialize_field("r", run)?;
            }
        }
        element.serialize_field("rPh", &self.r_ph)?;
        if let Some(properties) = &self.phonetic_pr {
            element.serialize_field("phoneticPr", properties)?;
        }
        element.end()
    }
}

impl<'de> Deserialize<'de> for CommentText {
    fn deserialize<D>(deserializer: D) -> Result<Self, D::Error>
    where
        D: Deserializer<'de>,
    {
        let elements = CommentTextElements::deserialize(deserializer)?;
        let mut text = Self::default();
        for element in elements.content {
            match element {
                CommentTextElement::Run(run) => text.runs.push(run),
                CommentTextElement::DirectText(DecodedText(t)) => text.runs.push(CommentRun {
                    t,
                    direct: true,
                    ..Default::default()
                }),
                CommentTextElement::Phonetic(guide) => text.r_ph.push(guide),
                CommentTextElement::PhoneticProperties(PhoneticProperties(properties)) => {
                    text.phonetic_pr = Some(Box::new(properties));
                }
                CommentTextElement::Unknown => {}
            }
        }
        Ok(text)
    }
}

#[derive(Deserialize)]
struct CommentTextElements {
    #[serde(rename = "$value", default)]
    content: Vec<CommentTextElement>,
}

#[derive(Deserialize)]
enum CommentTextElement {
    #[serde(rename = "r")]
    Run(CommentRun),
    #[serde(rename = "t")]
    DirectText(DecodedText),
    #[serde(rename = "rPh")]
    Phonetic(PhoneticText),
    #[serde(rename = "phoneticPr")]
    PhoneticProperties(PhoneticProperties),
    #[serde(other)]
    Unknown,
}

/// A text run within a comment.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
pub struct CommentRun {
    #[serde(rename = "rPr", default, deserialize_with = "lenient_run_properties")]
    pub rpr: Option<CommentRunProperties>,

    /// Decoded text; written and read as `ST_Xstring` (see [`crate::xstring`]).
    /// `xml:space="preserve"` is written when the text needs it, as for shared
    /// strings.
    #[serde(deserialize_with = "crate::xstring::deserialize")]
    pub t: String,

    /// The text was a `t` element directly below `text`, without a run. It is
    /// written that way again unless the run has properties.
    #[serde(skip)]
    pub direct: bool,
}

impl Serialize for CommentRun {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut element = serializer.serialize_struct("CommentRun", 2)?;
        if let Some(properties) = &self.rpr {
            element.serialize_field("rPr", properties)?;
        }
        element.serialize_field("t", &RunText::new(self))?;
        element.end()
    }
}

/// A `t` element, decoded. It is read as a string because serde structs drop
/// text made only of white space.
#[derive(Deserialize)]
#[serde(transparent)]
struct DecodedText(#[serde(deserialize_with = "crate::xstring::deserialize")] String);

/// The `t` element of a run, borrowed for writing.
#[derive(Serialize)]
struct RunText<'a> {
    #[serde(rename = "@xml:space", skip_serializing_if = "Option::is_none")]
    xml_space: Option<&'a str>,
    #[serde(rename = "$value", serialize_with = "crate::xstring::serialize")]
    value: &'a str,
}

impl<'a> RunText<'a> {
    fn new(run: &'a CommentRun) -> Self {
        let text = run.t.as_str();
        let needs_preserve = text.starts_with(' ')
            || text.ends_with(' ')
            || text.contains("  ")
            || text.contains(['\n', '\r', '\t']);
        Self {
            xml_space: needs_preserve.then_some("preserve"),
            value: text,
        }
    }
}

/// Run properties read so that a missing, unparsable or repeated value of one
/// property never makes the notes of a sheet unreadable: a bad value reads as
/// absent and the last of several equal elements counts.
struct LenientRunProperties(CommentRunProperties);

fn lenient_run_properties<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<CommentRunProperties>, D::Error> {
    LenientRunProperties::deserialize(deserializer).map(|LenientRunProperties(rpr)| Some(rpr))
}

/// An on/off run property.
#[derive(Deserialize)]
#[serde(transparent)]
struct Flag(#[serde(deserialize_with = "crate::styles::lenient_flag")] Option<BoldFlag>);

/// The `charset` run property.
#[derive(Deserialize)]
#[serde(transparent)]
struct Charset(#[serde(deserialize_with = "crate::styles::lenient_charset")] Option<FontCharset>);

/// The attributes of the other run properties, as written.
#[derive(Deserialize)]
struct RawProperty {
    #[serde(rename = "@val")]
    val: Option<String>,
    #[serde(rename = "@auto")]
    auto: Option<String>,
    #[serde(rename = "@indexed")]
    indexed: Option<String>,
    #[serde(rename = "@rgb")]
    rgb: Option<String>,
    #[serde(rename = "@theme")]
    theme: Option<String>,
    #[serde(rename = "@tint")]
    tint: Option<String>,
}

/// The parsed attribute, or `None` when it is absent or not a number.
fn number<N: std::str::FromStr>(text: Option<String>) -> Option<N> {
    text?.trim().parse().ok()
}

/// Like [`number`], also without `NaN` and infinities.
fn finite(text: Option<String>) -> Option<f64> {
    number(text).filter(|value: &f64| value.is_finite())
}

impl RawProperty {
    fn into_color(self) -> Color {
        Color {
            auto: self.auto.as_deref().and_then(crate::boolean::parse),
            indexed: number(self.indexed),
            rgb: self.rgb,
            theme: number(self.theme),
            tint: finite(self.tint),
        }
    }
}

impl<'de> Deserialize<'de> for LenientRunProperties {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct PropertiesVisitor;

        impl<'de> Visitor<'de> for PropertiesVisitor {
            type Value = LenientRunProperties;

            fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str("run properties")
            }

            fn visit_map<A: MapAccess<'de>>(self, mut map: A) -> Result<Self::Value, A::Error> {
                let mut rpr = CommentRunProperties::default();
                while let Some(key) = map.next_key::<String>()? {
                    match key.as_str() {
                        "b" => rpr.b = map.next_value::<Flag>()?.0,
                        "i" => rpr.i = map.next_value::<Flag>()?.0,
                        "strike" => rpr.strike = map.next_value::<Flag>()?.0,
                        "outline" => rpr.outline = map.next_value::<Flag>()?.0,
                        "shadow" => rpr.shadow = map.next_value::<Flag>()?.0,
                        "condense" => rpr.condense = map.next_value::<Flag>()?.0,
                        "extend" => rpr.extend = map.next_value::<Flag>()?.0,
                        "charset" => rpr.charset = map.next_value::<Charset>()?.0,
                        "rFont" | "family" | "color" | "sz" | "u" | "vertAlign" | "scheme" => {
                            let raw: RawProperty = map.next_value()?;
                            match key.as_str() {
                                "rFont" => rpr.r_font = raw.val.map(|val| FontName { val }),
                                "family" => {
                                    rpr.family = number(raw.val).map(|val| FontFamily { val })
                                }
                                "color" => rpr.color = Some(raw.into_color()),
                                "sz" => rpr.sz = finite(raw.val).map(|val| FontSize { val }),
                                "u" => rpr.u = Some(Underline { val: raw.val }),
                                "vertAlign" => {
                                    rpr.vert_align = raw.val.map(|val| VertAlign { val })
                                }
                                _ => rpr.scheme = raw.val.map(|val| FontScheme { val }),
                            }
                        }
                        _ => {
                            map.next_value::<IgnoredAny>()?;
                        }
                    }
                }
                Ok(LenientRunProperties(rpr))
            }
        }

        deserializer.deserialize_struct(
            "CommentRunProperties",
            &[
                "rFont",
                "charset",
                "family",
                "b",
                "i",
                "strike",
                "outline",
                "shadow",
                "condense",
                "extend",
                "color",
                "sz",
                "u",
                "vertAlign",
                "scheme",
            ],
            PropertiesVisitor,
        )
    }
}

impl Default for Comments {
    fn default() -> Self {
        Self {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            authors: Authors {
                ..Default::default()
            },
            comment_list: CommentList {
                ..Default::default()
            },
            ext_lst: None,
            source: PartSource::default(),
        }
    }
}

const COMMENT_PR: u16 = 0;
const ALTERNATE_CONTENT: u16 = 1;
const EXT_LST: u16 = 2;

const COMMENT_PATH: &[&str] = &["comments", "commentList", "comment"];

/// The content of a comments part that the typed model keeps as raw XML.
const COMMENTS_RULES: [CaptureRule; 3] = [
    CaptureRule {
        id: COMMENT_PR,
        parents: COMMENT_PATH,
        name: NameMatch::Exact("commentPr"),
    },
    CaptureRule {
        id: ALTERNATE_CONTENT,
        parents: COMMENT_PATH,
        name: NameMatch::Exact("AlternateContent"),
    },
    CaptureRule {
        id: EXT_LST,
        parents: &["comments"],
        name: NameMatch::Exact("extLst"),
    },
];

/// Fill the raw XML fields of `comments`, which was read from `xml`.
fn capture_fragments(xml: &str, comments: &mut Comments) -> Result<(), quick_xml::DeError> {
    // Most parts hold none of these, so they need no second pass.
    if !["commentPr", "AlternateContent", "extLst"]
        .iter()
        .any(|name| xml.contains(name))
    {
        return Ok(());
    }
    let options = CaptureOptions {
        max_depth: MAX_FRAGMENT_DEPTH,
        keep_whitespace_text: false,
    };
    for captured in capture_by_rules(
        xml.as_bytes(),
        &COMMENTS_RULES,
        &[],
        options,
        &comments.xmlns,
    )? {
        let mut fragment = captured.fragment;
        if captured.rule == EXT_LST {
            comments.ext_lst.get_or_insert(fragment);
            continue;
        }
        // The ordinals are those of `commentList` and `comment`.
        let Some(comment) = captured
            .ordinals
            .get(1)
            .and_then(|&index| comments.comment_list.comments.get_mut(index as usize))
        else {
            continue;
        };
        if captured.rule == COMMENT_PR {
            comment.comment_pr.get_or_insert(Box::new(fragment));
        } else {
            // The element is written with this prefix, whatever the source used.
            if fragment.attr("xmlns:mc") != Some(namespaces::MC) {
                let declaration = [("xmlns:mc".to_string(), namespaces::MC.to_string())];
                charge_attributes(&declaration)?;
                fragment.set_attr("xmlns:mc", namespaces::MC.to_string());
            }
            comment.alternate_content.get_or_insert(Box::new(fragment));
        }
    }
    Ok(())
}

/// Parse a comments part and remember the text for
/// [`Comments::unchanged_source`]. Only this function fills the raw XML
/// fields; plain serde leaves them empty.
///
/// Fails when serde rejects the part, when raw XML nests deeper than
/// [`MAX_FRAGMENT_DEPTH`], or when the active
/// [element budget](crate::element_budget) is exhausted. The caller enters the
/// budget scope.
pub fn parse_comments_xml(xml: &str) -> Result<Comments, quick_xml::DeError> {
    let mut deserializer = quick_xml::de::Deserializer::from_str(xml);
    deserializer.event_buffer_size(crate::element_budget::event_buffer_limit());
    let mut comments = Comments::deserialize(&mut deserializer)?;
    capture_fragments(xml, &mut comments)?;
    let snapshot = comments.clone();
    comments.source = PartSource::new(xml.to_string(), snapshot);
    Ok(comments)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_comments_default() {
        let comments = Comments::default();
        assert_eq!(comments.xmlns, namespaces::SPREADSHEET_ML);
        assert!(comments.authors.authors.is_empty());
        assert!(comments.comment_list.comments.is_empty());
    }

    #[test]
    fn test_comments_roundtrip() {
        let comments = Comments {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            authors: Authors {
                authors: vec!["Author1".to_string()],
            },
            comment_list: CommentList {
                comments: vec![Comment {
                    r#ref: "A1".to_string(),
                    text: CommentText {
                        runs: vec![CommentRun {
                            t: "This is a comment".to_string(),
                            ..Default::default()
                        }],
                        ..Default::default()
                    },
                    ..Default::default()
                }],
            },
            ..Default::default()
        };

        let xml = quick_xml::se::to_string(&comments).unwrap();
        assert!(xml.contains("A1"));
        assert!(xml.contains("This is a comment"));
        assert!(xml.contains("Author1"));

        let parsed: Comments = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.authors.authors.len(), 1);
        assert_eq!(parsed.comment_list.comments.len(), 1);
        assert_eq!(parsed.comment_list.comments[0].r#ref, "A1");
        assert_eq!(parsed.comment_list.comments[0].author_id, 0);
        assert_eq!(
            parsed.comment_list.comments[0].text.runs[0].t,
            "This is a comment"
        );
    }

    #[test]
    fn test_comment_text_deserializes_direct_rich_and_mixed_text_in_order() {
        let xml = r#"
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Author</author></authors>
  <commentList>
    <comment ref="A1" authorId="0"><text><t>plain text &amp; more</t></text></comment>
    <comment ref="A2" authorId="0"><text><r><rPr><b/></rPr><t>rich text</t></r></text></comment>
    <comment ref="A3" authorId="0"><text><t>first part</t><r><t>middle part</t></r><t>last part</t></text></comment>
  </commentList>
</comments>"#;

        let parsed: Comments = quick_xml::de::from_str(xml).unwrap();
        let direct = &parsed.comment_list.comments[0].text;
        assert_eq!(
            direct
                .runs
                .iter()
                .map(|run| run.t.as_str())
                .collect::<String>(),
            "plain text & more"
        );
        assert!(direct.runs[0].rpr.is_none());

        let rich = &parsed.comment_list.comments[1].text;
        assert_eq!(rich.runs[0].t, "rich text");
        assert!(rich.runs[0].rpr.is_some());

        let mixed = &parsed.comment_list.comments[2].text;
        assert_eq!(
            mixed
                .runs
                .iter()
                .map(|run| run.t.as_str())
                .collect::<String>(),
            "first partmiddle partlast part"
        );

        let serialized = quick_xml::se::to_string(&parsed).unwrap();
        assert_eq!(serialized.matches("plain text &amp; more").count(), 1);
        assert_eq!(serialized.matches("rich text").count(), 1);
        assert_eq!(serialized.matches("first part").count(), 1);
        let reparsed: Comments = quick_xml::de::from_str(&serialized).unwrap();
        assert_eq!(reparsed, parsed);
    }

    #[test]
    fn test_comments_source_is_kept_until_the_model_changes() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ann</author></authors><commentList><comment ref="A1" authorId="0"><text><r><rPr><i/><color rgb="FFFF0000"/><rFont val="Arial"/></rPr><t>note</t></r></text></comment></commentList></comments>"#;
        let parsed = parse_comments_xml(xml).unwrap();
        assert_eq!(parsed.unchanged_source(), Some(xml));
        assert_eq!(parsed.clone().unchanged_source(), Some(xml));

        let without_source: Comments = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(without_source.unchanged_source(), None);
        assert_eq!(parsed, without_source);

        let mut edited = parsed.clone();
        edited.comment_list.comments[0].text.runs[0].t.push('!');
        assert_eq!(edited.unchanged_source(), None);
        assert_eq!(parsed.unchanged_source(), Some(xml));
    }

    /// A comments part around `body`, the content of `comments`.
    fn part(body: &str) -> String {
        format!(
            r#"<comments xmlns="{}">{body}</comments>"#,
            namespaces::SPREADSHEET_ML
        )
    }

    /// A comments part with one note whose `text` holds `content`.
    fn note(content: &str) -> String {
        part(&format!(
            r#"<authors><author>Ann</author></authors><commentList><comment ref="A1" authorId="0"><text>{content}</text></comment></commentList>"#
        ))
    }

    fn rewrite(xml: &str) -> String {
        quick_xml::se::to_string(&parse_comments_xml(xml).unwrap()).unwrap()
    }

    #[test]
    fn run_formatting_and_note_attributes_survive_a_rewrite() {
        let xml = part(concat!(
            r#"<authors><author>Ann</author></authors><commentList>"#,
            r#"<comment ref="A1" authorId="0" guid="{G1}" shapeId="1025"><text>"#,
            r#"<r><rPr><rFont val="Tahoma"/><charset val="1"/><family val="2"/><b val="0"/><i/><strike/>"#,
            r#"<outline/><shadow val="0"/><condense/><extend/><color indexed="81"/><sz val="9"/><u val="double"/>"#,
            r#"<vertAlign val="superscript"/><scheme val="minor"/></rPr><t xml:space="preserve"> Ann: </t></r>"#,
            r#"<r><rPr><b/><color theme="1" tint="-0.25"/><u/></rPr><t>x_x0001_</t></r></text></comment>"#,
            r#"<comment ref="A2" authorId="0" shapeId="0"><text><t>plain</t></text></comment>"#,
            r#"<comment ref="A3" authorId="0"><text><t xml:space="preserve"> </t></text></comment>"#,
            r#"</commentList>"#,
        ));
        // Booleans are written as words, as in every other part.
        assert_eq!(rewrite(&xml), xml.replace("val=\"0\"", "val=\"false\""));

        let parsed = parse_comments_xml(&xml).unwrap();
        assert_eq!(parsed.unchanged_source(), Some(xml.as_str()));
        let comments = &parsed.comment_list.comments;
        assert_eq!(comments[0].text.runs[0].t, " Ann: ");
        assert_eq!(comments[0].text.runs[1].t, "x\u{1}");
        assert_eq!(comments[1].text.runs[0].t, "plain");
    }

    #[test]
    fn note_box_properties_and_extensions_survive_a_rewrite() {
        let xml = part(concat!(
            r#"<authors><author>Ann</author></authors><commentList>"#,
            r#"<comment ref="A1" authorId="0"><text><t>a</t></text></comment>"#,
            r#"<comment ref="A2" authorId="0"><text><t>b</t></text><commentPr autoFill="0"><anchor moveWithCells="1"/></commentPr></comment>"#,
            r#"<comment ref="A3" authorId="0"><text><t>c</t></text><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="v2" xmlns:v2="urn:v2"><commentPr locked="0"/></mc:Choice><mc:Fallback/></mc:AlternateContent></comment>"#,
            r#"</commentList><extLst><ext uri="{U1}"/></extLst>"#,
        ));
        assert_eq!(rewrite(&xml), xml);
        assert_eq!(
            parse_comments_xml(&xml).unwrap().unchanged_source(),
            Some(xml.as_str())
        );
    }

    #[test]
    fn phonetic_guides_are_kept_apart_from_the_note_text() {
        let xml = note(
            r#"<r><t>base</t></r><rPh sb="0" eb="2"><t>guide</t></rPh><phoneticPr fontId="1"/>"#,
        );
        assert_eq!(rewrite(&xml), xml);
        let parsed = parse_comments_xml(&xml).unwrap();
        let runs = &parsed.comment_list.comments[0].text.runs;
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].t, "base");
    }

    #[test]
    fn invalid_run_properties_do_not_fail_the_part() {
        let xml = note(concat!(
            r#"<r><rPr><b val="maybe"/><i/><i/><color rgb="FF00FF00" theme="x" tint="y"/><color/>"#,
            r#"<rFont/><family val="roman"/><charset/><sz/><u val="wavy"/><vertAlign/><scheme/>"#,
            r#"<unknown><deep/></unknown></rPr><t>a</t></r>"#,
        ));
        let parsed = parse_comments_xml(&xml).unwrap();
        let rpr = parsed.comment_list.comments[0].text.runs[0].rpr.as_ref();
        assert_eq!(
            rpr,
            Some(&CommentRunProperties {
                i: Some(BoldFlag { val: None }),
                color: Some(Color::default()),
                u: Some(Underline {
                    val: Some("wavy".to_string())
                }),
                ..Default::default()
            })
        );
    }

    #[test]
    fn white_space_in_note_text_is_kept_and_marked_as_significant() {
        for (t, value, written) in [
            ("<t/>", "", "<t/>"),
            ("<t>a b</t>", "a b", "<t>a b</t>"),
            ("<t> </t>", " ", "<t xml:space=\"preserve\"> </t>"),
            ("<t>a  b</t>", "a  b", "<t xml:space=\"preserve\">a  b</t>"),
            (
                "<t xml:space=\"preserve\">\n a\nb</t>",
                "\n a\nb",
                "<t xml:space=\"preserve\">\n a\nb</t>",
            ),
            (
                "<t><![CDATA[ <x>]]></t>",
                " <x>",
                "<t xml:space=\"preserve\"> &lt;x&gt;</t>",
            ),
        ] {
            for (xml, expected) in [
                (note(t), note(written)),
                (
                    note(&format!("<r>{t}</r>")),
                    note(&format!("<r>{written}</r>")),
                ),
            ] {
                let parsed = parse_comments_xml(&xml).unwrap();
                assert_eq!(
                    parsed.comment_list.comments[0].text.runs[0].t, value,
                    "{xml}"
                );
                assert_eq!(rewrite(&xml), expected);
            }
        }
    }
}
