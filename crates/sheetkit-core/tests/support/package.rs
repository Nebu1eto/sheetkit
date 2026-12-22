//! Reading, writing and checking OPC packages in integration tests.

use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Write};

use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use super::xml_tree::{parse_xml, Element};

/// Name of the content type list, the only item that is not a part.
pub const CONTENT_TYPES: &str = "[Content_Types].xml";
/// Namespace of the attributes that name a relationship, such as `r:id`.
pub const REFERENCE_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/// Namespace of `o:relid`, the VML attribute that names a relationship.
const VML_OFFICE_NS: &str = "urn:schemas-microsoft-com:office:office";

/// One entry of a relationship part.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Relationship {
    pub id: String,
    /// The full relationship type URI.
    pub rel_type: String,
    /// The resolved part path, or the unchanged target of an external one.
    pub target: String,
    pub external: bool,
}

/// A defect found by [`package_problems`]. `what` never contains generated
/// relationship ids, so that the same defect always has the same text.
#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord)]
pub struct Problem {
    pub part: String,
    pub what: String,
}

/// Reads every file of a ZIP package. Panics on a duplicate entry name.
pub fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("readable ZIP archive");
    let mut parts = BTreeMap::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).expect("readable ZIP entry");
        if entry.is_dir() {
            continue;
        }
        let name = entry.name().to_string();
        let mut content = Vec::new();
        entry.read_to_end(&mut content).expect("intact ZIP entry");
        assert!(
            parts.insert(name.clone(), content).is_none(),
            "duplicate ZIP entry {name}"
        );
    }
    parts
}

/// The name of every ZIP entry in archive order, directories included.
pub fn entry_names(bytes: &[u8]) -> Vec<String> {
    let archive = ZipArchive::new(Cursor::new(bytes)).expect("readable ZIP archive");
    (0..archive.len())
        .map(|index| {
            archive
                .name_for_index(index)
                .expect("ZIP entry")
                .to_string()
        })
        .collect()
}

/// The UTF-8 text of one part. Panics when the part is absent.
pub fn part_text(bytes: &[u8], path: &str) -> String {
    let content = parts(bytes)
        .remove(path)
        .unwrap_or_else(|| panic!("package has no part {path}"));
    String::from_utf8(content).unwrap_or_else(|error| panic!("{path} is not UTF-8: {error}"))
}

/// Writes a package with Deflate, `[Content_Types].xml` first.
pub fn rezip(parts: &BTreeMap<String, Vec<u8>>) -> Vec<u8> {
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let types = parts.get_key_value(CONTENT_TYPES);
    let others = parts.iter().filter(|(name, _)| *name != CONTENT_TYPES);
    for (name, content) in types.into_iter().chain(others) {
        writer
            .start_file(name.as_str(), options)
            .expect("new ZIP entry");
        writer.write_all(content).expect("ZIP entry content");
    }
    writer.finish().expect("finished ZIP archive").into_inner()
}

/// The package with the part `path` added or replaced. The content types and
/// relationships stay as they are.
pub fn with_part(bytes: &[u8], path: &str, content: impl Into<Vec<u8>>) -> Vec<u8> {
    let mut parts = parts(bytes);
    parts.insert(path.to_string(), content.into());
    rezip(&parts)
}

/// The package with every named part added or replaced, like [`with_part`].
pub fn with_parts(bytes: &[u8], replacements: &[(&str, String)]) -> Vec<u8> {
    let mut parts = parts(bytes);
    for (path, content) in replacements {
        parts.insert(path.to_string(), content.clone().into_bytes());
    }
    rezip(&parts)
}

/// The package with the text of the part `path` changed by `edit`. Panics when
/// the part is absent.
pub fn edit_part(bytes: &[u8], path: &str, edit: impl FnOnce(&str) -> String) -> Vec<u8> {
    with_part(bytes, path, edit(&part_text(bytes, path)))
}

/// The package with every `from` in the part `path` replaced by `to`. Panics
/// when `from` does not occur.
pub fn replaced(bytes: &[u8], path: &str, from: &str, to: &str) -> Vec<u8> {
    edit_part(bytes, path, |text| {
        assert!(text.contains(from), "{from} not found in {path}: {text}");
        text.replace(from, to)
    })
}

/// Like [`replaced`], but `from` must occur exactly once.
pub fn replaced_once(bytes: &[u8], path: &str, from: &str, to: &str) -> Vec<u8> {
    edit_part(bytes, path, |text| {
        assert_eq!(text.matches(from).count(), 1, "{from} in {path}");
        text.replace(from, to)
    })
}

/// The path of the relationship part of `owner`; "" is the package itself.
pub fn relationship_part(owner: &str) -> String {
    let (directory, name) = split_path(owner);
    format!("{directory}_rels/{name}.rels")
}

/// The part whose relationships `path` holds, or `None` when `path` is not a
/// relationship part. The package itself is "".
pub fn relationship_owner(path: &str) -> Option<String> {
    let (directory, name) = split_path(path);
    let owner_directory = directory.strip_suffix("_rels/")?;
    let owner = name.strip_suffix(".rels")?;
    Some(format!("{owner_directory}{owner}"))
}

/// The relationships of `owner` ("" = the package) with resolved targets.
/// Empty when there is no relationship part; panics when it is malformed.
pub fn relationships(parts: &BTreeMap<String, Vec<u8>>, owner: &str) -> Vec<Relationship> {
    let path = relationship_part(owner);
    let Some(content) = parts.get(&path) else {
        return Vec::new();
    };
    let root = parse_xml(content).unwrap_or_else(|error| panic!("{path}: {error}"));
    let attribute = |element: &Element, name: &str| {
        element
            .attribute("", name)
            .unwrap_or_else(|| panic!("{path}: relationship without {name}"))
            .to_string()
    };
    root.children
        .iter()
        .map(|element| {
            let target = attribute(element, "Target");
            let external = element.attribute("", "TargetMode") == Some("External");
            Relationship {
                id: attribute(element, "Id"),
                rel_type: attribute(element, "Type"),
                target: if external {
                    target
                } else {
                    resolve_target(owner, &target)
                },
                external,
            }
        })
        .collect()
}

/// The content type of `path`: its override, else the default of its extension.
pub fn content_type(parts: &BTreeMap<String, Vec<u8>>, path: &str) -> Option<String> {
    ContentTypes::read(parts).of(path).map(str::to_string)
}

/// The relationship id that `attribute` of an element holds, if it is one.
/// An empty value names nothing, for example in `hlinkClick` with an action.
pub fn relationship_reference<'a>(ns: &str, local: &str, value: &'a str) -> Option<&'a str> {
    let names_relationship = ns == REFERENCE_NS || (ns == VML_OFFICE_NS && local == "relid");
    (names_relationship && !value.is_empty()).then_some(value)
}

/// Lists every inconsistency between parts, relationships and content types:
///
/// - a relationship part without its owner, a duplicate relationship id, or an
///   internal relationship whose target is absent;
/// - a part without a content type, an XML part outside `customXml/` that is
///   only typed as `application/xml`, a duplicate content type entry, or an
///   override for an absent part;
/// - a part that no chain of relationships from the package root reaches;
/// - an attribute such as `r:id` that names a missing relationship. Parts that
///   are not well-formed UTF-8 XML are skipped by this check.
pub fn package_problems(parts: &BTreeMap<String, Vec<u8>>) -> Vec<Problem> {
    let mut problems = BTreeSet::new();
    let mut report = |part: &str, what: String| {
        problems.insert(Problem {
            part: part.to_string(),
            what,
        });
    };

    let owners = parts.keys().filter_map(|path| relationship_owner(path));
    for owner in owners {
        let path = relationship_part(&owner);
        if !owner.is_empty() && !parts.contains_key(&owner) {
            report(&path, "relationships of an absent part".to_string());
        }
        let mut ids = BTreeSet::new();
        for relationship in relationships(parts, &owner) {
            if !ids.insert(relationship.id) {
                report(&path, "duplicate relationship id".to_string());
            }
            if !relationship.external && !parts.contains_key(&relationship.target) {
                report(&path, format!("dangling target {}", relationship.target));
            }
        }
    }

    let types = ContentTypes::read(parts);
    for duplicate in &types.duplicates {
        report(CONTENT_TYPES, format!("duplicate entry {duplicate}"));
    }
    for path in types
        .overrides
        .keys()
        .filter(|path| !parts.contains_key(*path))
    {
        report(CONTENT_TYPES, format!("override for absent part {path}"));
    }

    let reachable = reachable_parts(parts);
    for (path, content) in parts.iter().filter(|(path, _)| *path != CONTENT_TYPES) {
        match types.of(path) {
            None => report(path, "no content type".to_string()),
            Some("application/xml") if !path.starts_with("customXml/") => {
                report(path, "only the generic XML content type".to_string());
            }
            Some(_) => {}
        }
        if relationship_owner(path).is_some() {
            continue;
        }
        if !reachable.contains(path) {
            report(path, "unreachable from the package root".to_string());
        }
        let Ok(root) = parse_xml(content) else {
            continue;
        };
        let known: BTreeSet<String> = relationships(parts, path)
            .into_iter()
            .map(|relationship| relationship.id)
            .collect();
        root.walk(&mut |element| {
            for attribute in &element.attributes {
                let id = relationship_reference(&attribute.ns, &attribute.local, &attribute.value);
                if id.is_some_and(|id| !known.contains(id)) {
                    let (element, name) = (&element.local, &attribute.local);
                    report(path, format!("{element}@{name} names no relationship"));
                }
            }
        });
    }
    problems.into_iter().collect()
}

/// Panics with the full list when [`package_problems`] finds anything.
pub fn assert_package_consistent(bytes: &[u8]) {
    let problems = package_problems(&parts(bytes));
    assert!(problems.is_empty(), "inconsistent package: {problems:#?}");
}

struct ContentTypes {
    /// Extension in lower case, content type.
    defaults: BTreeMap<String, String>,
    /// Part path without the leading slash, content type.
    overrides: BTreeMap<String, String>,
    duplicates: Vec<String>,
}

impl ContentTypes {
    fn read(parts: &BTreeMap<String, Vec<u8>>) -> Self {
        let content = parts.get(CONTENT_TYPES).expect("[Content_Types].xml");
        let root = parse_xml(content).unwrap_or_else(|error| panic!("{CONTENT_TYPES}: {error}"));
        let mut types = Self {
            defaults: BTreeMap::new(),
            overrides: BTreeMap::new(),
            duplicates: Vec::new(),
        };
        for entry in &root.children {
            let attribute = |name: &str| {
                entry
                    .attribute("", name)
                    .unwrap_or_else(|| panic!("{CONTENT_TYPES}: {} without {name}", entry.local))
            };
            let (list, key) = if entry.local == "Default" {
                let extension = attribute("Extension").to_ascii_lowercase();
                (&mut types.defaults, extension)
            } else {
                let path = attribute("PartName").trim_start_matches('/').to_string();
                (&mut types.overrides, path)
            };
            let content_type = attribute("ContentType").to_string();
            if list.insert(key.clone(), content_type).is_some() {
                types.duplicates.push(key);
            }
        }
        types
    }

    fn of(&self, path: &str) -> Option<&str> {
        let default = || {
            let (_, extension) = path.rsplit_once('.')?;
            self.defaults.get(&extension.to_ascii_lowercase())
        };
        self.overrides
            .get(path)
            .or_else(default)
            .map(String::as_str)
    }
}

/// Every part that relationships reach from the package root.
fn reachable_parts(parts: &BTreeMap<String, Vec<u8>>) -> BTreeSet<String> {
    let mut reachable = BTreeSet::new();
    let mut pending = vec![String::new()];
    while let Some(owner) = pending.pop() {
        for relationship in relationships(parts, &owner) {
            if !relationship.external && reachable.insert(relationship.target.clone()) {
                pending.push(relationship.target);
            }
        }
    }
    reachable
}

/// Splits a path after its last slash; the directory keeps the slash.
fn split_path(path: &str) -> (&str, &str) {
    path.split_at(path.rfind('/').map_or(0, |slash| slash + 1))
}

fn resolve_target(owner: &str, target: &str) -> String {
    let (directory, _) = split_path(owner);
    let full = match target.strip_prefix('/') {
        Some(absolute) => absolute.to_string(),
        None => format!("{directory}{target}"),
    };
    let mut segments = Vec::new();
    for segment in full.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            _ => segments.push(segment),
        }
    }
    segments.join("/")
}
