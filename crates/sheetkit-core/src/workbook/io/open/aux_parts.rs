//! The auxiliary parts loaded by AuxParts::EagerLoad, except the drawing
//! graph: notes, document properties, pivots, slicers, threads and tables.

use super::core_parts::read_source_part;
use super::package::FixedPartNames;
use super::sheets::SheetParts;
use super::*;
use sheetkit_xml::doc_props;
use sheetkit_xml::threaded_comment::{
    PersonList, ThreadedComments, REL_TYPE_PERSON, REL_TYPE_THREADED_COMMENT,
};

/// Typed auxiliary parts. All fields are empty in Lazy and Stream mode.
pub(super) struct AuxParts {
    /// Comments of each sheet.
    pub(super) comments: Vec<Option<Comments>>,
    /// VML drawing bytes of each sheet.
    pub(super) vml: Vec<Option<Vec<u8>>>,
    /// Threaded comments of each sheet.
    pub(super) threaded_comments: Vec<Option<ThreadedComments>>,
    pub(super) person_list: PersonList,
    pub(super) core_properties: Option<doc_props::CoreProperties>,
    pub(super) app_properties: Option<doc_props::ExtendedProperties>,
    pub(super) custom_properties: Option<doc_props::CustomProperties>,
    /// Document property bytes by canonical part name.
    pub(super) raw_doc_props: HashMap<String, Vec<u8>>,
    pub(super) pivot_tables: Vec<(String, sheetkit_xml::pivot_table::PivotTableDefinition)>,
    pub(super) pivot_cache_defs: Vec<(String, sheetkit_xml::pivot_cache::PivotCacheDefinition)>,
    pub(super) pivot_cache_records: Vec<(String, sheetkit_xml::pivot_cache::PivotCacheRecords)>,
    pub(super) slicer_defs: Vec<(String, sheetkit_xml::slicer::SlicerDefinitions)>,
    pub(super) slicer_caches: Vec<(String, sheetkit_xml::slicer::SlicerCacheDefinition)>,
    /// Tables with their part path and sheet index.
    pub(super) tables: Vec<(String, sheetkit_xml::table::TableXml, usize)>,
    /// Parts to keep deferred, as in Lazy mode: parts that failed to decode or
    /// parse, for which the feature getter then reports the error, and the
    /// notes of opaque sheets. Save writes the original bytes back.
    pub(super) deferred_paths: HashSet<String>,
}

impl AuxParts {
    /// Empty state for a workbook with `sheet_count` sheets.
    pub(super) fn new(sheet_count: usize) -> Self {
        Self {
            comments: vec![None; sheet_count],
            vml: vec![None; sheet_count],
            threaded_comments: vec![None; sheet_count],
            person_list: PersonList::default(),
            core_properties: None,
            app_properties: None,
            custom_properties: None,
            raw_doc_props: HashMap::new(),
            pivot_tables: Vec::new(),
            pivot_cache_defs: Vec::new(),
            pivot_cache_records: Vec::new(),
            slicer_defs: Vec::new(),
            slicer_caches: Vec::new(),
            tables: Vec::new(),
            deferred_paths: HashSet::new(),
        }
    }

    /// Load the comments and the VML drawing of one sheet.
    pub(super) fn load_sheet_notes<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        sheet_idx: usize,
        sheet_path: &str,
        rels: &Relationships,
    ) -> Result<()> {
        if let Some(relationship) = find_relationship(rels, rel_types::COMMENTS) {
            let path = resolve_relationship_target(sheet_path, &relationship.target);
            let parse = sheetkit_xml::comments::parse_comments_xml;
            match read_source_part(archive, &path, parse)? {
                Some(Ok(comments)) => {
                    self.comments[sheet_idx] = Some(comments);
                    context.known_paths.insert(path);
                }
                Some(Err(_)) => {
                    self.deferred_paths.insert(path);
                }
                None => {}
            }
        }
        if let Some(relationship) = find_relationship(rels, rel_types::VML_DRAWING) {
            let path = resolve_relationship_target(sheet_path, &relationship.target);
            if let Some(bytes) = read_optional_bytes_part(archive, &path)? {
                self.vml[sheet_idx] = Some(bytes);
                context.known_paths.insert(path);
            }
        }
        Ok(())
    }

    /// Leave the comments and the VML drawing of an opaque sheet deferred. A
    /// save copies the sheet itself, so the relationship ids in it must keep
    /// their targets, which regenerated parts would not guarantee.
    pub(super) fn defer_sheet_notes(&mut self, sheet_path: &str, rels: &Relationships) {
        for relationship in &rels.relationships {
            if matches!(
                relationship.rel_type.as_str(),
                rel_types::COMMENTS | rel_types::VML_DRAWING
            ) {
                self.deferred_paths.insert(resolve_relationship_target(
                    sheet_path,
                    &relationship.target,
                ));
            }
        }
    }

    /// Parse each document-property part independently while retaining its
    /// original bytes, including malformed or unsupported content.
    pub(super) fn load_document_properties<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        fixed_parts: &FixedPartNames,
    ) -> Result<()> {
        let mut read = |name: &'static str| -> Result<Option<Vec<u8>>> {
            let path = fixed_parts.entry(name);
            let bytes = read_optional_bytes_part(archive, &path)?;
            if let Some(bytes) = &bytes {
                context.known_paths.insert(path);
                self.raw_doc_props.insert(name.to_string(), bytes.clone());
            }
            Ok(bytes)
        };
        if let Some(bytes) = read("docProps/core.xml")? {
            self.core_properties = std::str::from_utf8(&bytes)
                .ok()
                .and_then(|xml| doc_props::deserialize_core_properties(xml).ok());
        }
        if let Some(bytes) = read("docProps/app.xml")? {
            self.app_properties = deserialize_xml_bytes(&bytes).ok();
        }
        if let Some(bytes) = read("docProps/custom.xml")? {
            self.custom_properties = std::str::from_utf8(&bytes)
                .ok()
                .and_then(|xml| doc_props::deserialize_custom_properties(xml).ok());
        }
        Ok(())
    }

    /// Load the pivot tables, cache definitions and cache records that the
    /// content types list.
    pub(super) fn load_pivots<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        content_types: &ContentTypes,
    ) -> Result<()> {
        let deferred = &mut self.deferred_paths;
        for entry in &content_types.overrides {
            let path = entry.part_name.trim_start_matches('/');
            match entry.content_type.as_str() {
                mime_types::PIVOT_CACHE_DEFINITION => {
                    let parse = sheetkit_xml::pivot_cache::parse_pivot_cache_definition_xml;
                    let parts = &mut self.pivot_cache_defs;
                    load_listed_part(archive, context, path, parse, parts, deferred)?;
                }
                mime_types::PIVOT_TABLE => {
                    let parse = sheetkit_xml::pivot_table::parse_pivot_table_xml;
                    let parts = &mut self.pivot_tables;
                    load_listed_part(archive, context, path, parse, parts, deferred)?;
                }
                mime_types::PIVOT_CACHE_RECORDS => {
                    let parse = sheetkit_xml::pivot_cache::parse_pivot_cache_records_xml;
                    let parts = &mut self.pivot_cache_records;
                    load_listed_part(archive, context, path, parse, parts, deferred)?;
                }
                _ => {}
            }
        }
        Ok(())
    }

    /// Load the slicers and slicer caches that the content types list.
    pub(super) fn load_slicers<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        content_types: &ContentTypes,
    ) -> Result<()> {
        let deferred = &mut self.deferred_paths;
        for entry in &content_types.overrides {
            let path = entry.part_name.trim_start_matches('/');
            if entry.content_type == mime_types::SLICER {
                let parse = sheetkit_xml::slicer::parse_slicer_definitions_xml;
                let parts = &mut self.slicer_defs;
                load_listed_part(archive, context, path, parse, parts, deferred)?;
            } else if entry.content_type == mime_types::SLICER_CACHE {
                let Some(bytes) = read_optional_part(archive, path, true, false)? else {
                    continue;
                };
                let cache = std::str::from_utf8(&bytes)
                    .ok()
                    .and_then(sheetkit_xml::slicer::parse_slicer_cache);
                if let Some(cache) = cache {
                    context.known_paths.insert(path.to_string());
                    self.slicer_caches.push((path.to_string(), cache));
                } else {
                    deferred.insert(path.to_string());
                }
            }
        }
        Ok(())
    }

    /// Load the threaded comments of every sheet and the person list.
    ///
    /// Lazy hydration is all-or-nothing for these parts, so one failure
    /// keeps all of them deferred. The parts are claimed together at the end:
    /// one that is claimed but not loaded would be missing from a save.
    pub(super) fn load_threaded_comments<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        sheets: &SheetParts,
        workbook_rels: &Relationships,
    ) -> Result<()> {
        // Every part of the group that was read or named.
        let mut paths: Vec<String> = Vec::new();
        let mut read_paths: Vec<String> = Vec::new();
        let mut parse_failed = false;
        for (sheet_idx, sheet_path) in sheets.paths.iter().enumerate() {
            let relationship = sheets
                .rels
                .get(&sheet_idx)
                .and_then(|rels| find_relationship(rels, REL_TYPE_THREADED_COMMENT));
            let Some(relationship) = relationship else {
                continue;
            };
            let path = resolve_relationship_target(sheet_path, &relationship.target);
            match read_source_part(
                archive,
                &path,
                sheetkit_xml::threaded_comment::parse_threaded_comments_xml,
            )? {
                Some(Ok(threaded)) => {
                    self.threaded_comments[sheet_idx] = Some(threaded);
                    read_paths.push(path.clone());
                }
                Some(Err(_)) => parse_failed = true,
                None => {}
            }
            paths.push(path);
        }

        // The person list named by the workbook, else the default part.
        let related = find_relationship(workbook_rels, REL_TYPE_PERSON)
            .map(|person| resolve_relationship_target("xl/workbook.xml", &person.target));
        let candidates: Vec<String> = related
            .into_iter()
            .chain(std::iter::once("xl/persons/person.xml".to_string()))
            .collect();
        for path in &candidates {
            if parse_failed {
                break;
            }
            match read_source_part(
                archive,
                path,
                sheetkit_xml::threaded_comment::parse_person_list_xml,
            )? {
                Some(Ok(persons)) => {
                    read_paths.push(path.clone());
                    self.person_list = persons;
                    break;
                }
                Some(Err(_)) => parse_failed = true,
                None => {}
            }
        }

        if parse_failed {
            self.deferred_paths.extend(paths);
            self.deferred_paths.extend(candidates);
            self.threaded_comments.fill(None);
            self.person_list = PersonList::default();
        } else {
            context.known_paths.extend(read_paths);
        }
        Ok(())
    }

    /// Load the tables that the sheet relationships name.
    pub(super) fn load_tables<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        sheets: &SheetParts,
    ) -> Result<()> {
        for (sheet_idx, sheet_path) in sheets.paths.iter().enumerate() {
            let Some(rels) = sheets.rels.get(&sheet_idx) else {
                continue;
            };
            for relationship in &rels.relationships {
                if relationship.rel_type != rel_types::TABLE {
                    continue;
                }
                let path = resolve_relationship_target(sheet_path, &relationship.target);
                // parse_table_xml keeps extLst/sortState and the source
                // snapshot used for byte-identical passthrough.
                let Some(bytes) = read_optional_part(archive, &path, true, false)? else {
                    continue;
                };
                let parsed = std::str::from_utf8(&bytes)
                    .ok()
                    .and_then(|xml| sheetkit_xml::table::parse_table_xml(xml).ok());
                if let Some(table) = parsed {
                    context.known_paths.insert(path.clone());
                    self.tables.push((path, table, sheet_idx));
                } else {
                    self.deferred_paths.insert(path);
                }
            }
        }
        Ok(())
    }
}

/// Read the part that a content type override lists at `path` with `parse` and
/// append it to `parts`. An unreadable part is added to `deferred`, an absent
/// one is passed over, and an exhausted element budget is an error.
fn load_listed_part<T: serde::de::DeserializeOwned, A: ArchiveAccess>(
    archive: &mut A,
    context: &mut OpenContext<'_>,
    path: &str,
    parse: impl FnOnce(&str) -> std::result::Result<T, quick_xml::DeError>,
    parts: &mut Vec<(String, T)>,
    deferred: &mut HashSet<String>,
) -> Result<()> {
    match read_source_part(archive, path, parse)? {
        Some(Ok(part)) => {
            context.known_paths.insert(path.to_string());
            parts.push((path.to_string(), part));
        }
        Some(Err(error @ Error::ResourceLimitExceeded(_))) => return Err(error),
        Some(Err(_)) => {
            deferred.insert(path.to_string());
        }
        None => {}
    }
    Ok(())
}
