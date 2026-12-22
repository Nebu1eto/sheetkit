//! Copies of the parts that a copied sheet, drawing, chart or table names.

use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use sheetkit_xml::namespace_resolver::NamespaceResolver;

use super::*;
use crate::workbook::io::{check_element_budget, serialize_xml};
use crate::workbook::raw_chart::is_chart_relationship;

/// Namespaces whose attributes name relationships, in Transitional and Strict
/// OOXML.
const REFERENCE_NAMESPACES: [&str; 2] = [
    sheetkit_xml::namespaces::RELATIONSHIPS,
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
];
/// Namespace of `o:relid`, the VML attribute that names a relationship.
const VML_OFFICE_NAMESPACE: &str = "urn:schemas-microsoft-com:office:office";

/// The parts that a copy adds to the workbook. Two relationships to one part
/// lead to one copy.
pub(super) struct PartCopies {
    /// Part names in use before the copy, also in ASCII lower case.
    pub(super) occupied: HashSet<String>,
    /// Numbers in use by the lower-case prefix and suffix of the names. Every
    /// name that a copy takes comes from here.
    numbers: HashMap<(String, String), PartNumbers>,
    /// New path of each copied part, by its source path.
    paths: HashMap<String, String>,
    parts: Vec<PartCopy>,
}

/// A part to add.
struct PartCopy {
    /// The part whose content type this one gets; `None` for relationships,
    /// which are typed by their extension.
    source: Option<String>,
    path: String,
    content: CopiedContent,
}

/// The content of a copied part in the form in which the workbook holds it.
enum CopiedContent {
    Chart(Box<ChartSpace>),
    RawChart(Vec<u8>),
    Image(Vec<u8>),
    Opaque(Vec<u8>),
}

impl PartCopies {
    /// Start without copies. `occupied` holds the part names in use.
    pub(super) fn new(occupied: HashSet<String>) -> Self {
        Self {
            occupied,
            numbers: HashMap::new(),
            paths: HashMap::new(),
            parts: Vec::new(),
        }
    }

    /// Take a free name `{prefix}{number}{suffix}` for the copy of `source`.
    pub(super) fn allocate(&mut self, source: &str, prefix: &str, suffix: &str) -> String {
        let key = (prefix.to_ascii_lowercase(), suffix.to_ascii_lowercase());
        let numbers = self.numbers.entry(key);
        let numbers =
            numbers.or_insert_with(|| PartNumbers::collect(&self.occupied, prefix, suffix));
        let path = format!("{prefix}{}{suffix}", numbers.take());
        self.paths.insert(source.to_string(), path.clone());
        path
    }
}

/// The part name `path` without its number: what comes before and after it.
fn name_around_number(path: &str) -> (&str, &str) {
    let name = path.rfind('/').map_or(0, |slash| slash + 1);
    let dot = path[name..].rfind('.').map_or(path.len(), |dot| name + dot);
    let stem = path[..dot].trim_end_matches(|c: char| c.is_ascii_digit());
    (&path[..stem.len().max(name)], &path[dot..])
}

/// The IDs of the relationships that the XML of a part uses. `None` when it
/// cannot be read. VML may leave elements open.
fn used_relationship_ids(xml: &[u8]) -> Option<HashSet<String>> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    reader.config_mut().check_end_names = false;
    let mut namespaces = NamespaceResolver::new();
    let mut used = HashSet::new();
    loop {
        let event = reader.read_event().ok()?;
        namespaces.observe(&event).ok()?;
        let element = match &event {
            Event::Start(element) | Event::Empty(element) => element,
            Event::Eof => return Some(used),
            _ => continue,
        };
        for attribute in element.attributes().with_checks(false) {
            let attribute = attribute.ok()?;
            let (namespace, local) = namespaces.resolve_attribute(attribute.key);
            let ResolveResult::Bound(namespace) = namespace else {
                continue;
            };
            let is_reference = REFERENCE_NAMESPACES.contains(&namespace.as_ref())
                || (namespace.as_ref() == VML_OFFICE_NAMESPACE && local.as_ref() == "relid");
            if is_reference {
                let id = quick_xml::escape::unescape(&attribute.value).ok()?;
                used.insert(id.into_owned());
            }
        }
    }
}

impl Workbook {
    /// The bytes of a part that no model holds, in whichever store it is.
    pub(super) fn stored_part(&self, path: &str) -> Option<&[u8]> {
        fn find<'p>(parts: &'p [(String, Vec<u8>)], wanted: &str) -> Option<&'p [u8]> {
            let part = parts.iter().find(|(path, _)| path == wanted);
            part.map(|(_, bytes)| bytes.as_slice())
        }
        let drawing = || {
            let drawing = self.drawings.iter().find(|(name, _)| name == path);
            drawing.map(|(_, drawing)| drawing.as_bytes())
        };
        let deferred = || {
            let mut parts = self.deferred_parts.remaining_parts();
            parts.find(|(name, _)| *name == path).map(|(_, part)| part)
        };
        find(&self.unknown_parts, path)
            .or_else(|| self.clean_raw_graph_part(path))
            .or_else(|| find(&self.images, path))
            .or_else(|| find(&self.raw_charts, path))
            .or_else(drawing)
            .or_else(deferred)
    }

    /// Copy the target `source` of a relationship of type `rel_type`, with
    /// everything that its own relationships name. Returns the path of the copy,
    /// or `None` when no store holds the part.
    pub(super) fn copy_part(
        &self,
        copies: &mut PartCopies,
        source: &str,
        rel_type: &str,
    ) -> Result<Option<String>> {
        let mut pending = Vec::new();
        let path = self.copy_one_part(copies, source, rel_type, &mut pending);
        self.copy_pending_relationships(copies, pending)?;
        Ok(path)
    }

    /// Copy the relationships of `source`, whose copy `path` the caller adds,
    /// with the parts that they name. With `content`, the XML of the copy, only
    /// the relationships that it uses. Returns whether there are any.
    pub(super) fn copy_relationships_of(
        &self,
        copies: &mut PartCopies,
        source: &str,
        path: &str,
        content: Option<&[u8]>,
    ) -> Result<bool> {
        let mut pending = Vec::new();
        let used = content.map(used_relationship_ids);
        let is_copied =
            self.copy_relationship_part(copies, source, path, used.flatten(), &mut pending)?;
        self.copy_pending_relationships(copies, pending)?;
        Ok(is_copied)
    }

    /// Copy the relationships of the parts in `pending`, given as source and
    /// copy, and of all parts that this adds.
    fn copy_pending_relationships(
        &self,
        copies: &mut PartCopies,
        mut pending: Vec<(String, String)>,
    ) -> Result<()> {
        while let Some((source, path)) = pending.pop() {
            self.copy_relationship_part(copies, &source, &path, None, &mut pending)?;
        }
        Ok(())
    }

    /// Copy one part unless it is copied already, and list it in `pending` for
    /// its relationships.
    fn copy_one_part(
        &self,
        copies: &mut PartCopies,
        source: &str,
        rel_type: &str,
        pending: &mut Vec<(String, String)>,
    ) -> Option<String> {
        if let Some(path) = copies.paths.get(source) {
            return Some(path.clone());
        }
        let typed_chart = self.charts.iter().find(|(path, _)| path == source);
        let content = match typed_chart {
            Some((_, chart)) => CopiedContent::Chart(Box::new(chart.clone())),
            None => {
                let bytes = self.stored_part(source)?.to_vec();
                match rel_type {
                    rel_types::IMAGE => CopiedContent::Image(bytes),
                    kind if is_chart_relationship(kind) => CopiedContent::RawChart(bytes),
                    _ => CopiedContent::Opaque(bytes),
                }
            }
        };
        let (stem, suffix) = name_around_number(source);
        let prefix = match rel_type {
            rel_types::IMAGE => "xl/media/image",
            rel_types::CHART => "xl/charts/chart",
            _ => stem,
        };
        let path = copies.allocate(source, prefix, suffix);
        copies.parts.push(PartCopy {
            source: Some(source.to_string()),
            path: path.clone(),
            content,
        });
        pending.push((source.to_string(), path.clone()));
        Some(path)
    }

    /// Copy the relationship part of `source` for its copy `path`, and the parts
    /// it names. `wanted` limits this to some IDs. Returns whether `source` has
    /// relationships that were copied.
    ///
    /// A relationship to a part that the package lacks is left out. It is an
    /// error when the source uses it, because the copy would name nothing.
    fn copy_relationship_part(
        &self,
        copies: &mut PartCopies,
        source: &str,
        path: &str,
        wanted: Option<HashSet<String>>,
        pending: &mut Vec<(String, String)>,
    ) -> Result<bool> {
        let rels_path = relationship_part_path(source);
        let Some(bytes) = self.stored_part(&rels_path) else {
            return Ok(false);
        };
        let is_used = |id: &str| {
            let used = self.stored_part(source).map(used_relationship_ids);
            // What an unreadable part uses is unknown.
            wanted.is_some() || used.is_some_and(|used| used.is_none_or(|used| used.contains(id)))
        };
        let mut relationships = match aux::parse_aux_xml::<Relationships>(&rels_path, bytes) {
            Ok(relationships) => relationships,
            Err(error) => {
                check_element_budget()?;
                let used = self.stored_part(source).and_then(used_relationship_ids);
                return match used {
                    Some(used) if used.is_empty() => Ok(false),
                    _ => Err(error),
                };
            }
        };
        if let Some(wanted) = &wanted {
            let listed = &mut relationships.relationships;
            listed.retain(|relationship| wanted.contains(&relationship.id));
        }

        let mut missing = HashSet::new();
        for relationship in &mut relationships.relationships {
            // Linked files and hyperlinks name nothing in the package.
            if is_external(relationship) || relationship.rel_type == rel_types::HYPERLINK {
                continue;
            }
            let target = resolve_relationship_target(source, &relationship.target);
            match self.copy_one_part(copies, &target, &relationship.rel_type, pending) {
                Some(new) => relationship.target = relative_relationship_target(path, &new),
                None if is_used(&relationship.id) => {
                    return Err(Error::InvalidArgument(format!(
                        "cannot copy '{source}', because it uses the missing part '{target}'"
                    )));
                }
                None => {
                    missing.insert(relationship.id.clone());
                }
            }
        }
        let listed = &mut relationships.relationships;
        listed.retain(|relationship| !missing.contains(&relationship.id));
        if listed.is_empty() {
            return Ok(false);
        }
        copies.parts.push(PartCopy {
            source: None,
            path: relationship_part_path(path),
            content: CopiedContent::Opaque(serialize_xml(&relationships)?.into_bytes()),
        });
        Ok(true)
    }

    /// Add the copied parts to the workbook, each with the content type of its
    /// source.
    pub(super) fn commit_part_copies(&mut self, copies: PartCopies) {
        for PartCopy {
            source,
            path,
            content,
        } in copies.parts
        {
            let is_chart = matches!(
                content,
                CopiedContent::Chart(_) | CopiedContent::RawChart(_)
            );
            if let Some(source) = source {
                let declared = self.declared_content_type(&source);
                let fallback = is_chart.then(|| mime_types::CHART.to_string());
                // Without an entry of its own, a part is typed by its extension.
                if let Some(content_type) = declared.or(fallback) {
                    self.content_types.overrides.push(ContentTypeOverride {
                        part_name: format!("/{path}"),
                        content_type,
                    });
                }
            }
            match content {
                CopiedContent::Chart(chart) => {
                    self.mark_graph_part_dirty(&path);
                    self.charts.push((path, *chart));
                }
                CopiedContent::RawChart(xml) => self.raw_charts.push((path, xml)),
                CopiedContent::Image(bytes) => self.images.push((path, bytes)),
                CopiedContent::Opaque(bytes) => self.unknown_parts.push((path, bytes)),
            }
        }
        self.part_numbers.clear();
    }

    /// The content type that the package declares for the part at `path` by its
    /// name.
    pub(super) fn declared_content_type(&self, path: &str) -> Option<String> {
        let mut overrides = self.content_types.overrides.iter();
        let declared = overrides.find(|entry| {
            let name = entry.part_name.trim_start_matches('/');
            name.eq_ignore_ascii_case(path)
        });
        declared.map(|entry| entry.content_type.clone())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_copy_keeps_the_name_around_the_number() {
        for (path, expected) in [
            ("xl/charts/chartEx12.xml", ("xl/charts/chartEx", ".xml")),
            ("xl/embeddings/Book.xlsx", ("xl/embeddings/Book", ".xlsx")),
            ("xl/media/7.png", ("xl/media/", ".png")),
            ("xl/v1.0/data", ("xl/v1.0/data", "")),
        ] {
            assert_eq!(name_around_number(path), expected, "{path}");
        }
    }

    #[test]
    fn relationship_ids_are_found_by_namespace() {
        let used = |xml: &str| {
            let mut ids: Vec<String> = used_relationship_ids(xml.as_bytes())?.into_iter().collect();
            ids.sort();
            Some(ids)
        };
        let reference = REFERENCE_NAMESPACES[0];
        let xml = format!(
            r#"<a xmlns:q="{reference}" q:id="1" id="2" o:relid="3"><b q:embed="4&#48;"/></a>"#
        );
        assert_eq!(used(&xml).unwrap(), ["1", "40"]);
        let vml = format!(r#"<xml xmlns:o="{VML_OFFICE_NAMESPACE}"><v o:relid="5"><br></v></xml>"#);
        assert_eq!(used(&vml).unwrap(), ["5"]);
        assert_eq!(used("<a b=></a>"), None);
    }
}
