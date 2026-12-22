//! Comments XML schema structures.
//!
//! Represents `xl/comments{N}.xml` in the OOXML package.

use serde::{Deserialize, Deserializer, Serialize};

use crate::namespaces;
use crate::raw::PartSource;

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

    #[serde(rename = "text")]
    pub text: CommentText,
}

/// Comment text content.
#[derive(Debug, Clone, PartialEq, Serialize, Default)]
pub struct CommentText {
    #[serde(rename = "r", default)]
    pub runs: Vec<CommentRun>,
}

impl<'de> Deserialize<'de> for CommentText {
    fn deserialize<D>(deserializer: D) -> Result<Self, D::Error>
    where
        D: Deserializer<'de>,
    {
        let elements = CommentTextElements::deserialize(deserializer)?;
        Ok(Self {
            runs: elements
                .content
                .into_iter()
                .map(|element| match element {
                    CommentTextElement::Run(run) => run,
                    CommentTextElement::DirectText(t) => CommentRun {
                        t: t.value,
                        ..Default::default()
                    },
                })
                .collect(),
        })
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
    DirectText(CommentTextValue),
}

#[derive(Deserialize)]
struct CommentTextValue {
    #[serde(
        rename = "$value",
        default,
        deserialize_with = "crate::xstring::deserialize"
    )]
    value: String,
}

/// A text run within a comment.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CommentRun {
    #[serde(rename = "rPr", skip_serializing_if = "Option::is_none")]
    pub rpr: Option<CommentRunProperties>,

    /// Decoded text; written and read as `ST_Xstring` (see [`crate::xstring`]).
    #[serde(
        rename = "t",
        serialize_with = "crate::xstring::serialize",
        deserialize_with = "crate::xstring::deserialize"
    )]
    pub t: String,
}

/// Run properties for comment text formatting.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CommentRunProperties {
    #[serde(rename = "b", skip_serializing_if = "Option::is_none")]
    pub b: Option<BoldFlag>,

    #[serde(rename = "sz", skip_serializing_if = "Option::is_none")]
    pub sz: Option<FontSize>,
}

/// Bold flag element.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BoldFlag;

/// Font size element.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct FontSize {
    #[serde(rename = "@val")]
    pub val: f64,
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
            source: PartSource::default(),
        }
    }
}

/// Parse a comments part and remember the text for
/// [`Comments::unchanged_source`].
///
/// Fails when serde rejects the part or the active
/// [element budget](crate::element_budget) is exhausted. The caller enters the
/// budget scope.
pub fn parse_comments_xml(xml: &str) -> Result<Comments, quick_xml::DeError> {
    let mut deserializer = quick_xml::de::Deserializer::from_str(xml);
    deserializer.event_buffer_size(crate::element_budget::event_buffer_limit());
    let mut comments = Comments::deserialize(&mut deserializer)?;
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
}
