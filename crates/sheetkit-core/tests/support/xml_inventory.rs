//! Lists everything a package holds and finds what a second package lacks.
//!
//! A location is a path of element names, for example
//! `worksheet/sheetData/row[2]/c[B2]/f@ca`. Names are namespace-resolved: the
//! main spreadsheet namespace has no prefix, other known namespaces use the
//! prefix in [`NAMESPACES`], and unknown ones are spelled out in braces, so a
//! part that only uses other prefixes has the same locations. Items that are
//! identified by a key or by their index carry it in brackets, so content that
//! moves to a different cell, font or note counts as lost. Every location has a
//! number of occurrences per value; a lower number in the output is a loss.
//!
//! Besides elements and attributes there are these locations:
//!
//! - `.../text()`: character data;
//! - `.../(child order)`: children that changed their relative order;
//! - `(part)`, `(content type)`, `(bytes)`, `(well-formed)`: the whole part
//!   is absent, typed differently, changed (parts that are not XML), or broken;
//! - `Relationship[type -> target]` in relationship parts.
//!
//! Not listed because losing them changes nothing: XML comments, processing
//! instructions, namespace declarations and relationship ids. Attributes that
//! hold a relationship id are listed with what they point to instead, and
//! attributes that hold prefixes with the namespaces instead.

use std::collections::{BTreeMap, BTreeSet};

use super::package::{
    content_type, relationship_owner, relationship_reference, relationships, CONTENT_TYPES,
    REFERENCE_NS,
};
use super::xml_tree::{parse_xml, Attribute, Element, MC_NS};

const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const THREADED_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
const CUSTOM_PROPERTIES_NS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const XML_NS: &str = "http://www.w3.org/XML/1998/namespace";

/// Prefixes used in locations. The main namespace is written without one.
const NAMESPACES: &[(&str, &str)] = &[
    ("mc", MC_NS),
    ("r", REFERENCE_NS),
    ("xml", XML_NS),
    ("v", VML_NS),
    ("o", "urn:schemas-microsoft-com:office:office"),
    ("x", "urn:schemas-microsoft-com:office:excel"),
    ("tc", THREADED_NS),
    ("cust", CUSTOM_PROPERTIES_NS),
    ("xdr", DRAWING_NS),
    ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
    (
        "c",
        "http://schemas.openxmlformats.org/drawingml/2006/chart",
    ),
    (
        "sle",
        "http://schemas.microsoft.com/office/drawing/2010/slicer",
    ),
    (
        "app",
        "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    ),
    (
        "vt",
        "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
    ),
    (
        "cp",
        "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    ),
    ("dc", "http://purl.org/dc/elements/1.1/"),
    ("dcterms", "http://purl.org/dc/terms/"),
    ("xsi", "http://www.w3.org/2001/XMLSchema-instance"),
    (
        "x14",
        "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    ),
    (
        "x14ac",
        "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    ),
    (
        "x15",
        "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
    ),
    ("xm", "http://schemas.microsoft.com/office/excel/2006/main"),
];

/// How an item of a list is identified.
#[derive(Clone, Copy)]
enum Key {
    /// By the value of an attribute.
    Attribute(&'static str),
    /// By its index among siblings of the same name, because other content
    /// refers to it by index or its order is meaningful.
    Index,
}

/// Elements whose identity is part of the location.
const KEYS: &[(&str, &str, Key)] = &[
    (MAIN_NS, "row", Key::Attribute("r")),
    (MAIN_NS, "c", Key::Attribute("r")),
    (MAIN_NS, "col", Key::Attribute("min")),
    (MAIN_NS, "sheet", Key::Attribute("name")),
    (MAIN_NS, "definedName", Key::Attribute("name")),
    (MAIN_NS, "ext", Key::Attribute("uri")),
    (MAIN_NS, "conditionalFormatting", Key::Attribute("sqref")),
    (MAIN_NS, "cfRule", Key::Attribute("priority")),
    (MAIN_NS, "cfvo", Key::Index),
    (MAIN_NS, "dataValidation", Key::Attribute("sqref")),
    (MAIN_NS, "hyperlink", Key::Attribute("ref")),
    (MAIN_NS, "mergeCell", Key::Attribute("ref")),
    (MAIN_NS, "protectedRange", Key::Attribute("name")),
    (MAIN_NS, "filterColumn", Key::Attribute("colId")),
    (MAIN_NS, "scenario", Key::Attribute("name")),
    (MAIN_NS, "inputCells", Key::Attribute("r")),
    (MAIN_NS, "customSheetView", Key::Attribute("guid")),
    (MAIN_NS, "customWorkbookView", Key::Attribute("guid")),
    (MAIN_NS, "comment", Key::Attribute("ref")),
    (MAIN_NS, "author", Key::Index),
    (MAIN_NS, "tableColumn", Key::Attribute("id")),
    (MAIN_NS, "numFmt", Key::Attribute("numFmtId")),
    (MAIN_NS, "font", Key::Index),
    (MAIN_NS, "fill", Key::Index),
    (MAIN_NS, "border", Key::Index),
    (MAIN_NS, "xf", Key::Index),
    (MAIN_NS, "dxf", Key::Index),
    (MAIN_NS, "cellStyle", Key::Attribute("name")),
    (MAIN_NS, "tableStyle", Key::Attribute("name")),
    (MAIN_NS, "tableStyleElement", Key::Attribute("type")),
    (MAIN_NS, "rgbColor", Key::Index),
    (MAIN_NS, "si", Key::Index),
    (MAIN_NS, "r", Key::Index),
    (MAIN_NS, "rPh", Key::Index),
    (MAIN_NS, "cacheField", Key::Attribute("name")),
    (MAIN_NS, "pivotField", Key::Index),
    (MAIN_NS, "item", Key::Index),
    (MAIN_NS, "format", Key::Index),
    (THREADED_NS, "threadedComment", Key::Attribute("id")),
    (THREADED_NS, "mention", Key::Attribute("mentionId")),
    (THREADED_NS, "person", Key::Attribute("id")),
    (CUSTOM_PROPERTIES_NS, "property", Key::Attribute("name")),
    (VML_NS, "shape", Key::Attribute("id")),
    (VML_NS, "shapetype", Key::Attribute("id")),
    (DRAWING_NS, "twoCellAnchor", Key::Index),
    (DRAWING_NS, "oneCellAnchor", Key::Index),
    (DRAWING_NS, "absoluteAnchor", Key::Index),
];

/// Elements whose children may appear in any order (`xsd:choice` with
/// `maxOccurs="unbounded"` in ECMA-376 Part 1): font and run properties.
const UNORDERED: &[(&str, &str)] = &[(MAIN_NS, "font"), (MAIN_NS, "rPr")];

/// When an [`Allowed`] entry applies.
#[derive(Clone, Copy)]
enum When {
    Always,
    /// A worksheet was edited before the save.
    SheetChanged,
    /// The attribute is absent and had this value, its schema default.
    Default(&'static str),
}

/// A permanent exception. `*` in `part` and `path` matches any text.
struct Allowed {
    part: &'static str,
    path: &'static str,
    when: When,
    /// Why losing this is correct. Kept as data so that no entry lacks it.
    reason: &'static str,
}

/// Losses that stay allowed. Comments, processing instructions, namespace
/// declarations and relationship ids need no entry; see the module text.
const ALLOWED: &[Allowed] = &[
    Allowed {
        part: "xl/worksheets/*",
        path: "worksheet/sheetData/row[*]@spans",
        when: When::Always,
        reason: "layout hint that goes stale when cells change",
    },
    Allowed {
        part: "xl/worksheets/*",
        path: "worksheet/sheetData/row[*]@x14ac:dyDescent",
        when: When::Always,
        reason: "font layout hint that goes stale when cells change",
    },
    Allowed {
        part: "xl/worksheets/*",
        path: "worksheet@mc:Ignorable",
        when: When::Always,
        reason: "a rewritten root only names the namespaces it still uses",
    },
    Allowed {
        part: "xl/worksheets/*",
        path: "worksheet/dimension@ref",
        when: When::Always,
        reason: "describes the used range, which SheetKit recomputes",
    },
    Allowed {
        part: "*",
        path: "*@count",
        when: When::Always,
        reason: "restates the number of children, which can change",
    },
    Allowed {
        part: "xl/sharedStrings.xml",
        path: "sst@uniqueCount",
        when: When::Always,
        reason: "restates the number of children, which can change",
    },
    Allowed {
        part: "xl/worksheets/*",
        path: "worksheet/dataValidations/dataValidation[*]@operator",
        when: When::Default("between"),
        reason: "an absent attribute means its schema default",
    },
    Allowed {
        part: "xl/calcChain.xml",
        path: "*",
        when: When::SheetChanged,
        reason: "optional calculation order that is stale after a sheet change",
    },
    Allowed {
        part: "xl/_rels/workbook.xml.rels",
        path: "Relationship[calcChain -> xl/calcChain.xml]",
        when: When::SheetChanged,
        reason: "goes with the dropped calculation chain",
    },
];

/// Number of occurrences by location and value ("" for elements).
type Counts = BTreeMap<String, BTreeMap<String, usize>>;

/// The content of one XML part.
#[derive(Default)]
struct Inventory {
    counts: Counts,
    /// Location of the parent, then two child names seen in this order.
    order: BTreeSet<(String, String, String)>,
}

/// Lost content by part and location, with a description of the lost values.
pub type Losses = BTreeMap<(String, String), String>;

/// Finds everything in `input` that `output` lacks and [`ALLOWED`] does not
/// excuse. `sheet_changed` says that a worksheet was edited before the save.
pub fn losses(
    input: &BTreeMap<String, Vec<u8>>,
    output: &BTreeMap<String, Vec<u8>>,
    sheet_changed: bool,
) -> Losses {
    let mut losses = Losses::new();
    for part in input.keys().filter(|part| *part != CONTENT_TYPES) {
        let (before, mut after) = match relationship_owner(part) {
            // Compared as a list of targets, so an absent part only matters
            // for the relationships it held.
            Some(owner) => (
                Inventory::of_relationships(input, &owner),
                Inventory::of_relationships(output, &owner),
            ),
            None => (
                Inventory::of_part(input, part),
                match counterpart(input, output, part) {
                    Some(saved) => Inventory::of_part(output, saved),
                    None => Inventory::default(),
                },
            ),
        };
        if relationship_owner(part).is_none() && !output.contains_key(part) {
            after.counts.remove("(part)");
        }
        for (path, detail) in before.missing_from(&after) {
            let allowed = detail.missing.iter().all(|(value, _)| {
                let absent = detail.kept + detail.lost() <= detail.expected;
                ALLOWED
                    .iter()
                    .any(|allowed| allowed.excuses(part, &path, value, absent, sheet_changed))
            });
            if !allowed {
                losses.insert((part.clone(), path), detail.describe());
            }
        }
    }
    losses
}

/// Every location in `parts` that can be lost, by part. Leaves out what
/// [`ALLOWED`] always excuses.
pub fn locations(parts: &BTreeMap<String, Vec<u8>>) -> BTreeSet<(String, String)> {
    let mut locations = BTreeSet::new();
    for part in parts.keys().filter(|part| *part != CONTENT_TYPES) {
        let inventory = match relationship_owner(part) {
            Some(owner) => Inventory::of_relationships(parts, &owner),
            None => Inventory::of_part(parts, part),
        };
        for path in inventory.counts.into_keys() {
            let always = ALLOWED
                .iter()
                .any(|allowed| matches!(allowed.when, When::Always) && allowed.covers(part, &path));
            if !always {
                locations.insert((part.clone(), path));
            }
        }
    }
    locations
}

/// The part of `output` that holds the content of `part`: the same name or,
/// when that is absent, the only target that a part which pointed to `part` has
/// for the same relationship type.
fn counterpart<'a>(
    input: &BTreeMap<String, Vec<u8>>,
    output: &'a BTreeMap<String, Vec<u8>>,
    part: &str,
) -> Option<&'a str> {
    if let Some((name, _)) = output.get_key_value(part) {
        return Some(name);
    }
    let owners = input.keys().filter_map(|path| relationship_owner(path));
    for owner in owners {
        for link in relationships(input, &owner) {
            if link.external || link.target != part {
                continue;
            }
            let same_type: Vec<_> = relationships(output, &owner)
                .into_iter()
                .filter(|saved| saved.rel_type == link.rel_type)
                .collect();
            if let [saved] = same_type.as_slice() {
                return output
                    .get_key_value(&saved.target)
                    .map(|(name, _)| name.as_str());
            }
        }
    }
    None
}

impl Allowed {
    fn covers(&self, part: &str, path: &str) -> bool {
        assert!(!self.reason.is_empty(), "{}: no reason", self.path);
        matches(self.part, part) && matches(self.path, path)
    }

    fn excuses(
        &self,
        part: &str,
        path: &str,
        value: &str,
        absent: bool,
        sheet_changed: bool,
    ) -> bool {
        let applies = match self.when {
            When::Always => true,
            When::SheetChanged => sheet_changed,
            When::Default(default) => absent && value == default,
        };
        applies && self.covers(part, path)
    }
}

/// Whether `text` matches `pattern`, where `*` stands for any text.
fn matches(pattern: &str, text: &str) -> bool {
    match pattern.split_once('*') {
        None => pattern == text,
        Some((literal, rest)) => text.strip_prefix(literal).is_some_and(|tail| {
            tail.char_indices()
                .map(|(index, _)| index)
                .chain([tail.len()])
                .any(|index| matches(rest, &tail[index..]))
        }),
    }
}

/// What the relationship ids of `part` point to, by id.
fn targets(parts: &BTreeMap<String, Vec<u8>>, part: &str) -> BTreeMap<String, String> {
    relationships(parts, part)
        .into_iter()
        .map(|relationship| {
            let kind = short_type(&relationship.rel_type).to_string();
            (
                relationship.id,
                format!("{kind} -> {}", relationship.target),
            )
        })
        .collect()
}

fn is_xml(part: &str) -> bool {
    part.ends_with(".xml") || part.ends_with(".vml")
}

fn short_type(rel_type: &str) -> &str {
    rel_type.rsplit('/').next().unwrap_or(rel_type)
}

/// The difference between two inventories at one location.
struct Detail {
    /// Lost values and how many of each.
    missing: Vec<(String, usize)>,
    /// Occurrences with any value before and after.
    expected: usize,
    kept: usize,
    /// Values after, for the report.
    found: Vec<String>,
}

impl Detail {
    fn lost(&self) -> usize {
        self.missing.iter().map(|(_, count)| count).sum()
    }

    fn describe(&self) -> String {
        let shorten = |value: &String| value.chars().take(120).collect::<String>();
        let missing: Vec<_> = self
            .missing
            .iter()
            .map(|(value, count)| format!("{count} x {:?}", shorten(value)))
            .collect();
        let found: Vec<_> = self.found.iter().take(4).map(shorten).collect();
        format!("lost {}; output has {found:?}", missing.join(", "))
    }
}

impl Inventory {
    fn of_relationships(parts: &BTreeMap<String, Vec<u8>>, owner: &str) -> Self {
        let mut inventory = Self::default();
        for relationship in relationships(parts, owner) {
            let kind = short_type(&relationship.rel_type);
            let path = format!("Relationship[{kind} -> {}]", relationship.target);
            let mode = if relationship.external {
                "External"
            } else {
                ""
            };
            inventory.add(&path, &format!("{} {mode}", relationship.rel_type));
        }
        inventory
    }

    /// Lists the part `part`, which must exist. The content of a part that is
    /// not XML is one value; a broken `.xml` part has only its error.
    fn of_part(parts: &BTreeMap<String, Vec<u8>>, part: &str) -> Self {
        let mut inventory = Self::default();
        inventory.add("(part)", "");
        inventory.add(
            "(content type)",
            &content_type(parts, part).unwrap_or_default(),
        );
        match parse_xml(&parts[part]) {
            Ok(root) => {
                inventory.add("(well-formed)", "yes");
                let targets = targets(parts, part);
                inventory.add_element(&root, &element_name(&root), &targets);
            }
            Err(error) if is_xml(part) => inventory.add("(well-formed)", &error),
            Err(_) => inventory.add("(bytes)", &format!("{:?}", parts[part])),
        }
        inventory
    }

    fn add(&mut self, path: &str, value: &str) {
        let values = self.counts.entry(path.to_string()).or_default();
        *values.entry(value.to_string()).or_default() += 1;
    }

    fn add_element(&mut self, element: &Element, path: &str, targets: &BTreeMap<String, String>) {
        self.add(path, "");
        for attribute in &element.attributes {
            let Attribute { ns, local, value } = attribute;
            let value = match relationship_reference(ns, local, value) {
                Some(id) => targets.get(id).map_or("(unknown id)", String::as_str),
                None => canonical_boolean(value),
            };
            self.add(&format!("{path}@{}", attribute_name(ns, local)), value);
        }
        let preserved = element.attribute(XML_NS, "space") == Some("preserve");
        if !element.text.trim().is_empty() || (preserved && !element.text.is_empty()) {
            self.add(&format!("{path}/text()"), &element.text);
        }

        let mut seen: BTreeMap<String, usize> = BTreeMap::new();
        for (position, child) in element.children.iter().enumerate() {
            let name = element_name(child);
            if !UNORDERED.contains(&(element.ns.as_str(), element.local.as_str())) {
                for earlier in seen.keys().filter(|earlier| **earlier != name) {
                    let pair = (path.to_string(), earlier.clone(), name.clone());
                    self.order.insert(pair);
                }
            }
            let index = seen.entry(name.clone()).or_default();
            let step = match item_key(path, child, position, *index) {
                Some(key) => format!("{name}[{key}]"),
                None => name,
            };
            *index += 1;
            self.add_element(child, &format!("{path}/{step}"), targets);
        }
    }

    /// Every location with fewer occurrences of some value in `after`.
    fn missing_from(&self, after: &Self) -> BTreeMap<String, Detail> {
        let mut result = BTreeMap::new();
        let none = BTreeMap::new();
        for (path, values) in &self.counts {
            let found = after.counts.get(path).unwrap_or(&none);
            let missing: Vec<_> = values
                .iter()
                .filter_map(|(value, count)| {
                    let kept = found.get(value).copied().unwrap_or(0);
                    (kept < *count).then(|| (value.clone(), count - kept))
                })
                .collect();
            if !missing.is_empty() {
                let detail = Detail {
                    missing,
                    expected: values.values().sum(),
                    kept: found.values().sum(),
                    found: found.keys().cloned().collect(),
                };
                result.insert(path.clone(), detail);
            }
        }
        for (path, first, second) in &self.order {
            let swapped = (path.clone(), second.clone(), first.clone());
            // Appending a list item adds pairs but keeps the original ones.
            let pair = (path.clone(), first.clone(), second.clone());
            if after.order.contains(&swapped) && !after.order.contains(&pair) {
                let detail = Detail {
                    missing: vec![(format!("{first} before {second}"), 1)],
                    expected: 1,
                    kept: 1,
                    found: vec![format!("{second} before {first}")],
                };
                result.insert(format!("{path}/(child order)"), detail);
            }
        }
        result
    }
}

/// The text in brackets that identifies `child` in its list, if any.
/// The two spellings of each `xsd:boolean` value count as the same value.
fn canonical_boolean(value: &str) -> &str {
    match value {
        "true" => "1",
        "false" => "0",
        other => other,
    }
}

fn item_key(parent: &str, child: &Element, position: usize, index: usize) -> Option<String> {
    // Items of a pivot cache are referred to by position, whatever their type.
    // The rows and columns of a pivot table are listed in display order.
    let positional = ["/sharedItems", "/rowItems", "/colItems"];
    let in_cache_record = parent.starts_with("pivotCacheRecords/r[");
    if in_cache_record || positional.iter().any(|name| parent.ends_with(name)) {
        return Some(position.to_string());
    }
    let (_, _, key) = KEYS
        .iter()
        .find(|(ns, local, _)| *ns == child.ns && *local == child.local)?;
    match key {
        Key::Attribute(name) => child.attribute("", name).map(str::to_string),
        Key::Index => None,
    }
    .or_else(|| Some(index.to_string()))
}

/// The name of an element; only the main namespace goes unmentioned.
fn element_name(element: &Element) -> String {
    match element.ns.as_str() {
        MAIN_NS => element.local.clone(),
        ns => prefixed(ns, &element.local),
    }
}

/// The name of an attribute; only the absence of a namespace goes unmentioned.
fn attribute_name(ns: &str, local: &str) -> String {
    match ns {
        "" => local.to_string(),
        ns => prefixed(ns, local),
    }
}

/// A name with the prefix from [`NAMESPACES`].
fn prefixed(ns: &str, local: &str) -> String {
    match NAMESPACES.iter().find(|(_, uri)| *uri == ns) {
        Some((prefix, _)) => format!("{prefix}:{local}"),
        None => format!("{{{ns}}}{local}"),
    }
}
