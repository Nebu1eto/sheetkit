//! Threaded comments XML schema structures.
//!
//! Represents `xl/threadedComments/threadedComment{N}.xml` and
//! `xl/persons/person.xml` in the OOXML package (Excel 2019+).

use serde::ser::{SerializeMap, SerializeStruct};
use serde::{Deserialize, Serialize, Serializer};

use crate::raw::{
    capture_by_rules, localize_fragment, name_prefix, CaptureOptions, CaptureRule, Captured,
    NameMatch, NamespaceScope, XmlFragment, XmlFragmentChild, MAX_FRAGMENT_DEPTH,
};

/// Namespace for threaded comments (Excel 2018+).
pub const THREADED_COMMENTS_NS: &str =
    "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

/// Content type for threaded comments parts.
pub const THREADED_COMMENTS_CONTENT_TYPE: &str = "application/vnd.ms-excel.threadedcomments+xml";

/// Content type for the person list part.
pub const PERSON_LIST_CONTENT_TYPE: &str = "application/vnd.ms-excel.person+xml";

/// Relationship type for threaded comments (worksheet-level).
pub const REL_TYPE_THREADED_COMMENT: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";

/// Relationship type for the person list (workbook-level).
pub const REL_TYPE_PERSON: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/person";

/// Root element for threaded comments XML.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename = "ThreadedComments")]
pub struct ThreadedComments {
    #[serde(rename = "@xmlns", default = "default_threaded_comments_ns")]
    pub xmlns: String,

    #[serde(rename = "threadedComment", default)]
    pub comments: Vec<ThreadedComment>,

    /// Extension list, filled by [`parse_threaded_comments_xml`].
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,
}

/// Individual threaded comment entry.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
#[serde(rename = "threadedComment")]
pub struct ThreadedComment {
    #[serde(rename = "@ref")]
    pub cell_ref: String,

    #[serde(rename = "@dT")]
    pub date_time: String,

    #[serde(rename = "@personId")]
    pub person_id: String,

    #[serde(rename = "@id")]
    pub id: String,

    #[serde(rename = "@parentId", skip_serializing_if = "Option::is_none")]
    pub parent_id: Option<String>,

    #[serde(rename = "@done", skip_serializing_if = "Option::is_none", default)]
    pub done: Option<String>,

    pub text: String,

    /// People mentioned in the text, filled by [`parse_threaded_comments_xml`].
    #[serde(skip_deserializing, default, skip_serializing_if = "Option::is_none")]
    pub mentions: Option<XmlFragment>,

    /// Extension list (hyperlinks, for example), filled by
    /// [`parse_threaded_comments_xml`].
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,
}

/// Root element for the person list XML (`xl/persons/person.xml`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename = "personList")]
pub struct PersonList {
    #[serde(rename = "@xmlns", default = "default_threaded_comments_ns")]
    pub xmlns: String,

    #[serde(rename = "person", default)]
    pub persons: Vec<Person>,

    /// Extension list, filled by [`parse_person_list_xml`].
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,
}

/// Individual person entry in the person list.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
pub struct Person {
    #[serde(rename = "@displayName")]
    pub display_name: String,

    #[serde(rename = "@id")]
    pub id: String,

    #[serde(rename = "@userId")]
    pub user_id: Option<String>,

    #[serde(rename = "@providerId")]
    pub provider_id: Option<String>,

    /// Qualified names and values of all other attributes, with the namespace
    /// declarations they need; filled by [`parse_person_list_xml`].
    #[serde(skip)]
    pub other_attributes: Vec<(String, String)>,

    /// Extension list, filled by [`parse_person_list_xml`].
    #[serde(skip)]
    pub ext_lst: Option<XmlFragment>,
}

impl Serialize for Person {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let known = [
            ("@displayName", Some(&self.display_name)),
            ("@id", Some(&self.id)),
            ("@userId", self.user_id.as_ref()),
            ("@providerId", self.provider_id.as_ref()),
        ]
        .into_iter()
        .filter_map(|(name, value)| Some((name, value?)));
        // Struct field names are static, so other attributes need a map; a map
        // in turn cannot name a root element.
        if self.other_attributes.is_empty() {
            let mut element = serializer.serialize_struct("Person", 5)?;
            for (name, value) in known {
                element.serialize_field(name, value)?;
            }
            if let Some(ext_lst) = &self.ext_lst {
                element.serialize_field("extLst", ext_lst)?;
            }
            return element.end();
        }
        let mut element = serializer.serialize_map(None)?;
        for (name, value) in known {
            element.serialize_entry(name, value)?;
        }
        for (name, value) in &self.other_attributes {
            element.serialize_entry(&format!("@{name}"), value)?;
        }
        if let Some(ext_lst) = &self.ext_lst {
            element.serialize_entry("extLst", ext_lst)?;
        }
        element.end()
    }
}

impl Default for ThreadedComments {
    fn default() -> Self {
        Self {
            xmlns: THREADED_COMMENTS_NS.to_string(),
            comments: Vec::new(),
            ext_lst: None,
        }
    }
}

impl Default for PersonList {
    fn default() -> Self {
        Self {
            xmlns: THREADED_COMMENTS_NS.to_string(),
            persons: Vec::new(),
            ext_lst: None,
        }
    }
}

fn default_threaded_comments_ns() -> String {
    THREADED_COMMENTS_NS.to_string()
}

const MENTIONS: u16 = 0;
const EXT_LST: u16 = 1;
const PART_EXT_LST: u16 = 2;
const PERSON: u16 = 3;

const THREAD_PATH: &[&str] = &["ThreadedComments", "threadedComment"];

/// The content of a threaded comments part that is kept as raw XML.
const THREAD_RULES: [CaptureRule; 3] = [
    CaptureRule {
        id: MENTIONS,
        parents: THREAD_PATH,
        name: NameMatch::Exact("mentions"),
    },
    CaptureRule {
        id: EXT_LST,
        parents: THREAD_PATH,
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: PART_EXT_LST,
        parents: &["ThreadedComments"],
        name: NameMatch::Exact("extLst"),
    },
];

/// The content of a person list that is examined for unmodelled XML.
const PERSON_RULES: [CaptureRule; 2] = [
    CaptureRule {
        id: PERSON,
        parents: &["personList"],
        name: NameMatch::Exact("person"),
    },
    CaptureRule {
        id: PART_EXT_LST,
        parents: &["personList"],
        name: NameMatch::Exact("extLst"),
    },
];

/// Parse a threaded comments part (`xl/threadedComments/threadedComment{N}.xml`).
///
/// Only this function fills the raw XML fields; plain serde leaves them empty.
/// Fails when serde rejects the part, when raw XML nests deeper than
/// [`MAX_FRAGMENT_DEPTH`], or when the active
/// [element budget](crate::element_budget) is exhausted. The caller enters the
/// budget scope.
pub fn parse_threaded_comments_xml(xml: &str) -> Result<ThreadedComments, quick_xml::DeError> {
    let mut threads: ThreadedComments = read_model(xml)?;
    // Most parts hold neither, so they need no second pass.
    if !xml.contains("mentions") && !xml.contains("extLst") {
        return Ok(threads);
    }
    for captured in capture(xml, &THREAD_RULES, &threads.xmlns)? {
        if captured.rule == PART_EXT_LST {
            threads.ext_lst.get_or_insert(captured.fragment);
            continue;
        }
        let Some(comment) = captured
            .ordinals
            .first()
            .and_then(|&index| threads.comments.get_mut(index as usize))
        else {
            continue;
        };
        let field = match captured.rule {
            MENTIONS => &mut comment.mentions,
            _ => &mut comment.ext_lst,
        };
        field.get_or_insert(captured.fragment);
    }
    Ok(threads)
}

/// Parse a person list part (`xl/persons/person.xml`).
///
/// Fills the raw XML fields and fails under the same conditions as
/// [`parse_threaded_comments_xml`].
pub fn parse_person_list_xml(xml: &str) -> Result<PersonList, quick_xml::DeError> {
    let mut list: PersonList = read_model(xml)?;
    let mut persons = list.persons.iter_mut();
    for captured in capture(xml, &PERSON_RULES, &list.xmlns)? {
        if captured.rule == PART_EXT_LST {
            list.ext_lst.get_or_insert(captured.fragment);
        } else if let Some(person) = persons.next() {
            person.keep_unmodelled(captured.fragment, &list.xmlns)?;
        }
    }
    Ok(list)
}

/// Read a part with serde under the event limit of the active budget scope.
fn read_model<'de, T: Deserialize<'de>>(xml: &'de str) -> Result<T, quick_xml::DeError> {
    let mut deserializer = quick_xml::de::Deserializer::from_str(xml);
    deserializer.event_buffer_size(crate::element_budget::event_buffer_limit());
    T::deserialize(&mut deserializer)
}

fn capture(
    xml: &str,
    rules: &[CaptureRule],
    default_ns: &str,
) -> Result<Vec<Captured>, quick_xml::DeError> {
    let options = CaptureOptions {
        max_depth: MAX_FRAGMENT_DEPTH,
        keep_whitespace_text: false,
    };
    capture_by_rules(xml.as_bytes(), rules, &[], options, default_ns)
}

impl Person {
    /// Take what the typed fields do not cover from `element`, the whole
    /// localized `person` element. `default_ns` is the default namespace of the
    /// person list. Fails when the element budget does not cover the namespace
    /// declarations that the extension list repeats.
    fn keep_unmodelled(
        &mut self,
        element: XmlFragment,
        default_ns: &str,
    ) -> Result<(), quick_xml::DeError> {
        let (declarations, attributes): (Vec<_>, Vec<_>) = element
            .attributes
            .into_iter()
            .partition(|(name, _)| name == "xmlns" || name.starts_with("xmlns:"));
        let mut others: Vec<(String, String)> = attributes
            .into_iter()
            .filter(|(name, _)| {
                !matches!(
                    name.as_str(),
                    "displayName" | "id" | "userId" | "providerId"
                )
            })
            .collect();
        let needed: Vec<(String, String)> = declarations
            .iter()
            .filter(|(declaration, _)| {
                let bound = declaration.strip_prefix("xmlns:");
                bound.is_some() && others.iter().any(|(name, _)| name_prefix(name) == bound)
            })
            .cloned()
            .collect();
        others.extend(needed);
        self.other_attributes = others;

        let ext_lst = element.children.into_iter().find_map(|child| match child {
            XmlFragmentChild::Element(element) if element.local_name() == "extLst" => Some(element),
            _ => None,
        });
        if let Some(mut ext_lst) = ext_lst {
            let inherited = [(String::new(), default_ns.to_string())];
            let declared = declarations.into_iter().map(|(name, uri)| {
                let prefix = name.strip_prefix("xmlns:").unwrap_or_default().to_string();
                (prefix, uri)
            });
            let scope = NamespaceScope::from_declarations(inherited.into_iter().chain(declared));
            localize_fragment(&mut ext_lst, &scope, default_ns)?;
            self.ext_lst = Some(ext_lst);
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_threaded_comments_default() {
        let tc = ThreadedComments::default();
        assert_eq!(tc.xmlns, THREADED_COMMENTS_NS);
        assert!(tc.comments.is_empty());
    }

    #[test]
    fn test_person_list_default() {
        let pl = PersonList::default();
        assert_eq!(pl.xmlns, THREADED_COMMENTS_NS);
        assert!(pl.persons.is_empty());
    }

    #[test]
    fn test_threaded_comment_roundtrip() {
        let tc = ThreadedComments {
            xmlns: THREADED_COMMENTS_NS.to_string(),
            comments: vec![
                ThreadedComment {
                    cell_ref: "A1".to_string(),
                    date_time: "2024-01-15T10:30:00.00".to_string(),
                    person_id: "{PERSON-1}".to_string(),
                    id: "{COMMENT-1}".to_string(),
                    text: "Initial comment".to_string(),
                    ..Default::default()
                },
                ThreadedComment {
                    cell_ref: "A1".to_string(),
                    date_time: "2024-01-15T11:00:00.00".to_string(),
                    person_id: "{PERSON-2}".to_string(),
                    id: "{REPLY-1}".to_string(),
                    parent_id: Some("{COMMENT-1}".to_string()),
                    done: Some("1".to_string()),
                    text: "This is a reply".to_string(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        };

        let xml = quick_xml::se::to_string(&tc).unwrap();
        assert!(xml.contains("A1"));
        assert!(xml.contains("Initial comment"));
        assert!(xml.contains("parentId"));
        assert!(xml.contains("done=\"1\""));

        let parsed: ThreadedComments = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.comments.len(), 2);
        assert_eq!(parsed.comments[0].cell_ref, "A1");
        assert_eq!(parsed.comments[0].id, "{COMMENT-1}");
        assert!(parsed.comments[0].parent_id.is_none());
        assert_eq!(
            parsed.comments[1].parent_id,
            Some("{COMMENT-1}".to_string())
        );
        assert_eq!(parsed.comments[1].done, Some("1".to_string()));
    }

    #[test]
    fn test_person_list_roundtrip() {
        let pl = PersonList {
            xmlns: THREADED_COMMENTS_NS.to_string(),
            persons: vec![Person {
                display_name: "John Doe".to_string(),
                id: "{PERSON-GUID}".to_string(),
                user_id: Some("user@example.com".to_string()),
                provider_id: Some("ADAL".to_string()),
                ..Default::default()
            }],
            ..Default::default()
        };

        let xml = quick_xml::se::to_string(&pl).unwrap();
        assert!(xml.contains("John Doe"));
        assert!(xml.contains("userId"));
        assert!(xml.contains("providerId"));

        let parsed: PersonList = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.persons.len(), 1);
        assert_eq!(parsed.persons[0].display_name, "John Doe");
        assert_eq!(
            parsed.persons[0].user_id,
            Some("user@example.com".to_string())
        );
    }

    #[test]
    fn test_threaded_comment_without_optional_fields() {
        let tc = ThreadedComment {
            cell_ref: "B2".to_string(),
            date_time: "2024-06-01T08:00:00.00".to_string(),
            person_id: "{P1}".to_string(),
            id: "{C1}".to_string(),
            text: "Simple comment".to_string(),
            ..Default::default()
        };

        let xml = quick_xml::se::to_string(&tc).unwrap();
        assert!(!xml.contains("parentId"));
        assert!(!xml.contains("done"));

        let parsed: ThreadedComment = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.parent_id.is_none());
        assert!(parsed.done.is_none());
    }

    #[test]
    fn test_person_without_optional_fields() {
        let p = Person {
            display_name: "Anonymous".to_string(),
            id: "{P-ANON}".to_string(),
            ..Default::default()
        };

        let xml = quick_xml::se::to_string(&p).unwrap();
        assert!(!xml.contains("userId"));
        assert!(!xml.contains("providerId"));

        let parsed: Person = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.user_id.is_none());
        assert!(parsed.provider_id.is_none());
    }

    #[test]
    fn test_parse_real_excel_threaded_comment_xml() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
  <threadedComment ref="A1" dT="2024-01-15T10:30:00.00" personId="{GUID1}" id="{GUID2}">
    <text>This is the initial comment</text>
  </threadedComment>
  <threadedComment ref="A1" dT="2024-01-15T11:00:00.00" personId="{GUID3}" id="{GUID4}" parentId="{GUID2}" done="1">
    <text>This is a reply</text>
  </threadedComment>
</ThreadedComments>"#;

        let parsed: ThreadedComments = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(parsed.comments.len(), 2);
        assert_eq!(parsed.comments[0].text, "This is the initial comment");
        assert_eq!(parsed.comments[1].text, "This is a reply");
        assert_eq!(parsed.comments[1].parent_id, Some("{GUID2}".to_string()));
        assert_eq!(parsed.comments[1].done, Some("1".to_string()));
    }

    #[test]
    fn test_parse_real_excel_person_xml() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
  <person displayName="John Doe" id="{GUID}" userId="user@example.com" providerId="ADAL"/>
</personList>"#;

        let parsed: PersonList = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(parsed.persons.len(), 1);
        assert_eq!(parsed.persons[0].display_name, "John Doe");
        assert_eq!(parsed.persons[0].id, "{GUID}");
    }

    #[test]
    fn mentions_and_extension_lists_survive_a_rewrite() {
        let xml = r#"<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="urn:x"><threadedComment ref="A1" dT="2024-01-15T10:30:00.00" personId="{P1}" id="{C1}"><text>plain</text></threadedComment><threadedComment ref="A1" dT="2024-01-15T11:00:00.00" personId="{P1}" id="{C2}" parentId="{C1}" done="1"><text>@Bob see &lt;this&gt;</text><mentions><mention mentionpersonId="{P2}" mentionId="{M1}" startIndex="0" length="4"/><mention mentionpersonId="{P3}" mentionId="{M2}" startIndex="5" length="3"/></mentions><extLst><ext uri="{U1}"><x:hyperlink url="https://example.com/?a=1&amp;b=2"/></ext></extLst></threadedComment><extLst><ext uri="{U2}"/></extLst></ThreadedComments>"#;
        let parsed = parse_threaded_comments_xml(xml).unwrap();
        assert_eq!(parsed.comments[0].mentions, None);
        let mentions = parsed.comments[1].mentions.as_ref().unwrap();
        assert_eq!(mentions.children_named("mention").count(), 2);

        let written = quick_xml::se::to_string(&parsed).unwrap();
        // The namespace declaration moves to the extension list that uses it.
        let expected = xml.replacen(r#" xmlns:x="urn:x""#, "", 1).replacen(
            r#"<extLst><ext uri="{U1}">"#,
            r#"<extLst xmlns:x="urn:x"><ext uri="{U1}">"#,
            1,
        );
        assert_eq!(written, expected);
        assert_eq!(parse_threaded_comments_xml(&written).unwrap(), parsed);
    }

    #[test]
    fn unknown_person_attributes_and_extensions_survive_a_rewrite() {
        let xml = r#"<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="urn:x" xmlns:y="urn:y"><person displayName="Ann" id="{P1}" userId="ann@example.com" providerId="AD"/><person displayName="Bob" id="{P2}" role="a &amp; b" x:rank="7"><extLst><ext uri="{U1}"><y:data/></ext></extLst></person><person displayName="Cid" id="{P3}"><extLst><ext uri="{U2}"/></extLst></person><extLst><ext uri="{U3}"/></extLst></personList>"#;
        let parsed = parse_person_list_xml(xml).unwrap();
        assert!(parsed.persons[0].other_attributes.is_empty());

        let written = quick_xml::se::to_string(&parsed).unwrap();
        // The namespace declarations move to the elements that use them.
        let expected = xml
            .replacen(r#" xmlns:x="urn:x" xmlns:y="urn:y""#, "", 1)
            .replacen(
                r#"x:rank="7"><extLst>"#,
                r#"x:rank="7" xmlns:x="urn:x"><extLst xmlns:y="urn:y">"#,
                1,
            );
        assert_eq!(written, expected);
        assert_eq!(parse_person_list_xml(&written).unwrap(), parsed);
    }

    #[test]
    fn prefixed_parts_are_rewritten_in_the_default_namespace() {
        let threads = r#"<t:ThreadedComments xmlns:t="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><t:threadedComment ref="A1" dT="" personId="{P1}" id="{C1}"><t:text>hi</t:text><t:mentions><t:mention mentionId="{M1}"/></t:mentions></t:threadedComment></t:ThreadedComments>"#;
        let parsed = parse_threaded_comments_xml(threads).unwrap();
        let written = quick_xml::se::to_string(&parsed).unwrap();
        assert!(
            written.contains(&format!(
                r#"<mentions xmlns:t="{THREADED_COMMENTS_NS}"><t:mention mentionId="{{M1}}"/></mentions>"#
            )),
            "{written}"
        );

        let persons = r#"<t:personList xmlns:t="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><t:person displayName="Ann" id="{P1}"/></t:personList>"#;
        let parsed = parse_person_list_xml(persons).unwrap();
        assert_eq!(
            quick_xml::se::to_string(&parsed).unwrap(),
            format!(
                r#"<personList xmlns="{THREADED_COMMENTS_NS}"><person displayName="Ann" id="{{P1}}"/></personList>"#
            )
        );
    }
}
