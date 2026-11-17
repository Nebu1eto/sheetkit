/// Typed deferred auxiliary parts for on-demand parsing.
///
/// When a workbook is opened in Lazy or Stream mode, auxiliary parts
/// (comments, charts, images, doc properties, pivot tables, etc.) are
/// stored as raw bytes instead of being parsed immediately. This module
/// provides a typed index over those raw bytes and on-demand loaders
/// that parse each category the first time it is accessed.
///
/// Dirty tracking records which categories have been modified since
/// loading so that only changed parts are re-serialized on save.
/// Untouched deferred parts are written back as raw bytes for perfect
/// round-trip fidelity.
use std::any::Any;
use std::collections::HashMap;
use std::sync::{Arc, Mutex, PoisonError};

/// Classifies a ZIP path into a deferred part category, or `None`
/// if the path does not belong to any recognized auxiliary category.
pub(crate) fn classify_deferred_path(path: &str) -> Option<AuxCategory> {
    if path.starts_with("xl/comments") && path.ends_with(".xml") {
        return Some(AuxCategory::Comments);
    }
    if path.starts_with("xl/drawings/vmlDrawing") && path.ends_with(".vml") {
        return Some(AuxCategory::Vml);
    }
    if path.starts_with("xl/drawings/") && path.ends_with(".xml") {
        return Some(AuxCategory::Drawings);
    }
    if path.starts_with("xl/charts/") && path.ends_with(".xml") {
        return Some(AuxCategory::Charts);
    }
    if path.starts_with("xl/media/") {
        return Some(AuxCategory::Images);
    }
    if path == "docProps/core.xml" || path == "docProps/app.xml" || path == "docProps/custom.xml" {
        return Some(AuxCategory::DocProperties);
    }
    if path.starts_with("xl/pivotTables/") && path.ends_with(".xml") {
        return Some(AuxCategory::PivotTables);
    }
    if path.starts_with("xl/pivotCache/") && path.ends_with(".xml") {
        return Some(AuxCategory::PivotCaches);
    }
    if path.starts_with("xl/tables/") && path.ends_with(".xml") {
        return Some(AuxCategory::Tables);
    }
    if path.starts_with("xl/slicers/") && path.ends_with(".xml") {
        return Some(AuxCategory::Slicers);
    }
    if path.starts_with("xl/slicerCaches/") && path.ends_with(".xml") {
        return Some(AuxCategory::SlicerCaches);
    }
    if path.starts_with("xl/threadedComments/") && path.ends_with(".xml") {
        return Some(AuxCategory::ThreadedComments);
    }
    if path == "xl/persons/person.xml" {
        return Some(AuxCategory::PersonList);
    }
    if path == "xl/vbaProject.bin" {
        return Some(AuxCategory::Vba);
    }
    if path.starts_with("xl/drawings/_rels/") && path.ends_with(".rels") {
        return Some(AuxCategory::DrawingRels);
    }
    None
}

/// Categories of auxiliary parts that can be deferred.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum AuxCategory {
    Comments,
    Vml,
    Drawings,
    DrawingRels,
    Charts,
    Images,
    DocProperties,
    PivotTables,
    PivotCaches,
    Tables,
    Slicers,
    SlicerCaches,
    ThreadedComments,
    PersonList,
    Vba,
}

/// Typed index of deferred auxiliary parts.
///
/// Each entry stores the ZIP path and raw bytes, grouped by category.
/// Parts that have been hydrated (parsed into their typed fields on the
/// Workbook) are removed from this index. On save, remaining entries
/// are written back as raw bytes.
#[derive(Debug, Default)]
pub(crate) struct DeferredAuxParts {
    entries: HashMap<AuxCategory, Vec<(String, Vec<u8>)>>,
    hydrated: u32,
    dirty: u32,
    parsed: ParsedPartCache,
}

/// Memoized parse results for deferred parts, for `&self` getters that must
/// not re-parse a part on every call.
///
/// Keyed by a parse kind and the part path. Every method that changes the
/// stored entries clears the whole cache, so a cached value is always derived
/// from the bytes currently stored under its path.
#[derive(Default)]
struct ParsedPartCache(Mutex<HashMap<ParsedPartKey, ParsedPartValue>>);

/// Parse kind and part path.
type ParsedPartKey = (&'static str, String);
/// Type-erased parse result, downcast by [`DeferredAuxParts::parsed`].
type ParsedPartValue = Arc<dyn Any + Send + Sync>;

impl ParsedPartCache {
    fn clear(&mut self) {
        self.0
            .get_mut()
            .unwrap_or_else(PoisonError::into_inner)
            .clear();
    }
}

impl std::fmt::Debug for ParsedPartCache {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let len = self.0.lock().unwrap_or_else(PoisonError::into_inner).len();
        formatter
            .debug_struct("ParsedPartCache")
            .field("len", &len)
            .finish()
    }
}

impl DeferredAuxParts {
    /// Create a new empty deferred parts index.
    pub(crate) fn new() -> Self {
        Self::default()
    }

    /// Insert a deferred part, classifying it by ZIP path.
    /// Returns true if the path was classified and stored, false if unknown.
    pub(crate) fn insert(&mut self, path: String, data: Vec<u8>) -> bool {
        if let Some(cat) = classify_deferred_path(&path) {
            self.parsed.clear();
            self.entries.entry(cat).or_default().push((path, data));
            true
        } else {
            false
        }
    }

    /// Returns true when no deferred parts are stored.
    pub(crate) fn is_empty(&self) -> bool {
        self.entries.values().all(|v| v.is_empty())
    }

    /// Check whether any parts exist in the given category.
    pub(crate) fn has_category(&self, cat: AuxCategory) -> bool {
        self.entries.get(&cat).is_some_and(|v| !v.is_empty())
    }

    /// Take all parts for a category, removing them from the index.
    /// Used during hydration to move raw bytes into typed fields.
    pub(crate) fn take(&mut self, cat: AuxCategory) -> Vec<(String, Vec<u8>)> {
        self.parsed.clear();
        self.hydrated |= category_bit(cat);
        self.entries.remove(&cat).unwrap_or_default()
    }

    /// Remove a specific path from a category. Returns the raw bytes if found.
    pub(crate) fn remove_path(&mut self, cat: AuxCategory, path: &str) -> Option<Vec<u8>> {
        self.parsed.clear();
        if let Some(entries) = self.entries.get_mut(&cat) {
            if let Some(pos) = entries.iter().position(|(p, _)| p == path) {
                let (_, data) = entries.remove(pos);
                return Some(data);
            }
        }
        None
    }

    /// Borrow all deferred entries for a category without consuming them.
    pub(crate) fn entries(&self, cat: AuxCategory) -> Option<&[(String, Vec<u8>)]> {
        self.entries.get(&cat).map(Vec::as_slice)
    }

    /// Borrow a deferred part by category and path.
    pub(crate) fn get_path(&self, cat: AuxCategory, path: &str) -> Option<&[u8]> {
        self.entries.get(&cat).and_then(|entries| {
            entries
                .iter()
                .find(|(p, _)| p == path)
                .map(|(_, bytes)| bytes.as_slice())
        })
    }

    /// Parse a deferred part once and reuse the result until the deferred
    /// entries change.
    ///
    /// `kind` names the parse so that one part can hold several views.
    /// Returns `None` when the part is not stored; otherwise the cached value,
    /// running `parse` on the stored bytes the first time.
    pub(crate) fn parsed<T: Any + Send + Sync>(
        &self,
        cat: AuxCategory,
        path: &str,
        kind: &'static str,
        parse: impl FnOnce(&[u8]) -> T,
    ) -> Option<Arc<T>> {
        let bytes = self.get_path(cat, path)?;
        let key = (kind, path.to_string());
        let cached = self
            .parsed
            .0
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .get(&key)
            .cloned();
        if let Some(value) = cached.and_then(|value| value.downcast::<T>().ok()) {
            return Some(value);
        }
        let value = Arc::new(parse(bytes));
        let shared: ParsedPartValue = value.clone();
        self.parsed
            .0
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .insert(key, shared);
        Some(value)
    }

    /// Mark a category as dirty (modified after hydration).
    pub(crate) fn mark_dirty(&mut self, cat: AuxCategory) {
        self.dirty |= category_bit(cat);
    }

    /// Check if a category has been hydrated.
    #[allow(dead_code)]
    pub(crate) fn is_hydrated(&self, cat: AuxCategory) -> bool {
        self.hydrated & category_bit(cat) != 0
    }

    /// Check if a category is dirty (modified after hydration).
    #[allow(dead_code)]
    pub(crate) fn is_dirty(&self, cat: AuxCategory) -> bool {
        self.dirty & category_bit(cat) != 0
    }

    /// Iterate over all remaining (non-hydrated) parts across all categories.
    /// Yields (zip_path, raw_bytes) pairs.
    pub(crate) fn remaining_parts(&self) -> impl Iterator<Item = (&str, &[u8])> {
        self.entries
            .values()
            .flat_map(|v| v.iter().map(|(p, d)| (p.as_str(), d.as_slice())))
    }

    /// Check whether any deferred parts exist at all (across all categories).
    /// Used by the save path to decide whether deferred-aware logic is needed.
    pub(crate) fn has_any(&self) -> bool {
        !self.is_empty()
    }
}

/// Map a category to a unique bit position for the bitfield flags.
fn category_bit(cat: AuxCategory) -> u32 {
    match cat {
        AuxCategory::Comments => 1 << 0,
        AuxCategory::Vml => 1 << 1,
        AuxCategory::Drawings => 1 << 2,
        AuxCategory::DrawingRels => 1 << 3,
        AuxCategory::Charts => 1 << 4,
        AuxCategory::Images => 1 << 5,
        AuxCategory::DocProperties => 1 << 6,
        AuxCategory::PivotTables => 1 << 7,
        AuxCategory::PivotCaches => 1 << 8,
        AuxCategory::Tables => 1 << 9,
        AuxCategory::Slicers => 1 << 10,
        AuxCategory::SlicerCaches => 1 << 11,
        AuxCategory::ThreadedComments => 1 << 12,
        AuxCategory::PersonList => 1 << 13,
        AuxCategory::Vba => 1 << 14,
    }
}

use super::Workbook;
use crate::error::{Error, Result};
use sheetkit_xml::relationships::rel_types;

/// Decode an auxiliary XML part as strict UTF-8, the encoding the main parts
/// are read with. Returns the text, or `Error::XmlDeserialize` naming
/// `path` when the bytes are not valid UTF-8 (UTF-16 parts included).
pub(crate) fn decode_aux_xml<'a>(path: &str, bytes: &'a [u8]) -> Result<&'a str> {
    std::str::from_utf8(bytes).map_err(|error| aux_part_error(path, error))
}

/// Build the typed error for an auxiliary part at `path` that could not be
/// decoded or parsed.
pub(crate) fn aux_part_error(path: &str, error: impl std::fmt::Display) -> Error {
    Error::XmlDeserialize(format!("{path}: {error}"))
}

/// Strictly decode and deserialize an auxiliary XML part at `path` with the
/// bounded deserializer. Returns the typed value, the resource-limit error
/// when the active element budget is exhausted, or otherwise the error from
/// [`aux_part_error`].
pub(crate) fn parse_aux_xml<T: serde::de::DeserializeOwned>(path: &str, bytes: &[u8]) -> Result<T> {
    super::io::xml_from_str(decode_aux_xml(path, bytes)?).map_err(|error| {
        match sheetkit_xml::element_budget::violation() {
            Some(violation) => super::budget::typed_element_limit_error(violation),
            None => aux_part_error(path, error),
        }
    })
}

/// Inverse of `relationship_part_path`: given a rels path like
/// `xl/drawings/_rels/drawing1.xml.rels`, return the owner part path
/// `xl/drawings/drawing1.xml`.
fn rels_path_to_owner(rels_path: &str) -> String {
    // Strip the .rels suffix.
    let without_rels_ext = rels_path.strip_suffix(".rels").unwrap_or(rels_path);
    // The path should be like `<dir>/_rels/<file>`. Remove `/_rels/` segment.
    if let Some(pos) = without_rels_ext.rfind("/_rels/") {
        let dir = &without_rels_ext[..pos];
        let file = &without_rels_ext[pos + 7..]; // skip "/_rels/"
        format!("{dir}/{file}")
    } else if let Some(file) = without_rels_ext.strip_prefix("_rels/") {
        file.to_string()
    } else {
        without_rels_ext.to_string()
    }
}

impl Workbook {
    /// Hydrate deferred document properties (core, app, custom) into typed fields.
    ///
    /// Parses raw bytes for `docProps/core.xml`, `docProps/app.xml`, and
    /// `docProps/custom.xml` from the deferred parts index. Called automatically
    /// before any doc prop mutation to preserve existing values.
    pub(crate) fn hydrate_doc_props(&mut self) {
        let _scope = self.aux_parse_scope();
        if !self.deferred_parts.has_category(AuxCategory::DocProperties) {
            return;
        }

        for (path, bytes) in self.deferred_parts.take(AuxCategory::DocProperties) {
            match path.as_str() {
                "docProps/core.xml" => {
                    if self.core_properties.is_none() {
                        self.core_properties = decode_aux_xml(&path, &bytes).ok().and_then(|xml| {
                            sheetkit_xml::doc_props::deserialize_core_properties(xml).ok()
                        });
                    }
                }
                "docProps/app.xml" => {
                    if self.app_properties.is_none() {
                        self.app_properties = parse_aux_xml::<
                            sheetkit_xml::doc_props::ExtendedProperties,
                        >(&path, &bytes)
                        .ok();
                    }
                }
                "docProps/custom.xml" if self.custom_properties.is_none() => {
                    self.custom_properties = decode_aux_xml(&path, &bytes).ok().and_then(|xml| {
                        sheetkit_xml::doc_props::deserialize_custom_properties(xml).ok()
                    });
                }
                _ => {}
            }
            self.remember_raw_doc_prop(path, bytes);
        }
    }

    /// Hydrate deferred table parts into `self.tables`.
    ///
    /// Parses deferred table XML parts and associates them with sheets via
    /// worksheet relationships. Called before table queries or mutations.
    /// When any table part cannot be decoded or parsed, returns its typed
    /// error and leaves every deferred table part in place, so save writes
    /// the original bytes back.
    pub(crate) fn hydrate_tables(&mut self) -> Result<()> {
        let _scope = self.aux_parse_scope();
        if !self.deferred_parts.has_category(AuxCategory::Tables) {
            return Ok(());
        }

        let entries = self
            .deferred_parts
            .entries(AuxCategory::Tables)
            .unwrap_or(&[]);
        let mut parsed = Vec::with_capacity(entries.len());
        for (path, bytes) in entries {
            let table_xml = sheetkit_xml::table::parse_table_xml(decode_aux_xml(path, bytes)?)
                .map_err(|error| aux_part_error(path, error))?;
            parsed.push((path.clone(), table_xml));
        }
        let owners = self.sheets_referencing_parts(rel_types::TABLE, entries);
        self.deferred_parts.take(AuxCategory::Tables);
        for ((path, table_xml), sheets) in parsed.into_iter().zip(owners) {
            if let Some(&sheet_idx) = sheets.first() {
                self.tables.push((path, table_xml, sheet_idx));
            }
        }

        self.deferred_parts.mark_dirty(AuxCategory::Tables);
        Ok(())
    }

    /// Hydrate deferred pivot table and cache parts into typed fields.
    ///
    /// Pivot cache records stay raw: no operation reads them, and their
    /// typed form is many times larger than their XML. Save writes them
    /// back unchanged.
    pub(crate) fn hydrate_pivot_tables(&mut self) {
        let _scope = self.aux_parse_scope();
        let has_cache_definitions = self
            .deferred_parts
            .entries(AuxCategory::PivotCaches)
            .is_some_and(|entries| {
                entries
                    .iter()
                    .any(|(path, _)| !path.contains("pivotCacheRecords"))
            });
        if !self.deferred_parts.has_category(AuxCategory::PivotTables) && !has_cache_definitions {
            return;
        }

        let pt_entries = self.deferred_parts.take(AuxCategory::PivotTables);
        for (path, bytes) in pt_entries {
            match parse_aux_xml::<sheetkit_xml::pivot_table::PivotTableDefinition>(&path, &bytes) {
                Ok(pt) => self.pivot_tables.push((path, pt)),
                Err(_) => {
                    self.deferred_parts.insert(path, bytes);
                }
            }
        }

        let cache_entries = self.deferred_parts.take(AuxCategory::PivotCaches);
        for (path, bytes) in cache_entries {
            if path.contains("pivotCacheRecords") {
                self.deferred_parts.insert(path, bytes);
                continue;
            }
            match parse_aux_xml::<sheetkit_xml::pivot_cache::PivotCacheDefinition>(&path, &bytes) {
                Ok(pcd) => self.pivot_cache_defs.push((path, pcd)),
                Err(_) => {
                    self.deferred_parts.insert(path, bytes);
                }
            }
        }

        self.deferred_parts.mark_dirty(AuxCategory::PivotTables);
        self.deferred_parts.mark_dirty(AuxCategory::PivotCaches);
    }

    /// Hydrate deferred slicer and slicer cache parts.
    pub(crate) fn hydrate_slicers(&mut self) {
        let _scope = self.aux_parse_scope();
        if !self.deferred_parts.has_category(AuxCategory::Slicers)
            && !self.deferred_parts.has_category(AuxCategory::SlicerCaches)
        {
            return;
        }

        let slicer_entries = self.deferred_parts.take(AuxCategory::Slicers);
        for (path, bytes) in slicer_entries {
            if let Ok(sd) = parse_aux_xml::<sheetkit_xml::slicer::SlicerDefinitions>(&path, &bytes)
            {
                self.slicer_defs.push((path, sd));
            } else {
                self.deferred_parts.insert(path, bytes);
            }
        }

        let cache_entries = self.deferred_parts.take(AuxCategory::SlicerCaches);
        for (path, bytes) in cache_entries {
            let parsed = decode_aux_xml(&path, &bytes)
                .ok()
                .and_then(sheetkit_xml::slicer::parse_slicer_cache);
            if let Some(scd) = parsed {
                self.slicer_caches.push((path, scd));
            } else {
                self.deferred_parts.insert(path, bytes);
            }
        }
    }

    /// Hydrate deferred threaded comments and person list.
    ///
    /// When any threaded-comment or person part cannot be decoded or parsed,
    /// returns its typed error and leaves all of these parts deferred, so
    /// save writes the original bytes back.
    pub(crate) fn hydrate_threaded_comments(&mut self) -> Result<()> {
        let _scope = self.aux_parse_scope();
        if !self
            .deferred_parts
            .has_category(AuxCategory::ThreadedComments)
            && !self.deferred_parts.has_category(AuxCategory::PersonList)
        {
            return Ok(());
        }

        let tc_entries = self
            .deferred_parts
            .entries(AuxCategory::ThreadedComments)
            .unwrap_or(&[]);
        let mut threaded = Vec::with_capacity(tc_entries.len());
        for (path, bytes) in tc_entries {
            threaded.push(parse_aux_xml::<
                sheetkit_xml::threaded_comment::ThreadedComments,
            >(path, bytes)?);
        }
        let owners = self.sheets_referencing_parts(
            sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT,
            tc_entries,
        );
        let mut person_list = None;
        for (path, bytes) in self
            .deferred_parts
            .entries(AuxCategory::PersonList)
            .unwrap_or(&[])
        {
            person_list = Some(parse_aux_xml::<sheetkit_xml::threaded_comment::PersonList>(
                path, bytes,
            )?);
        }
        self.deferred_parts.take(AuxCategory::ThreadedComments);
        self.deferred_parts.take(AuxCategory::PersonList);

        for (tc, sheets) in threaded.into_iter().zip(owners) {
            if let Some(&idx) = sheets.first() {
                if idx < self.sheet_threaded_comments.len() {
                    self.sheet_threaded_comments[idx] = Some(tc);
                }
            }
        }
        if let Some(pl) = person_list {
            self.person_list = pl;
        }

        self.deferred_parts
            .mark_dirty(AuxCategory::ThreadedComments);
        self.deferred_parts.mark_dirty(AuxCategory::PersonList);
        Ok(())
    }

    /// Hydrate deferred VBA project binary.
    #[allow(dead_code)]
    pub(crate) fn hydrate_vba(&mut self) {
        if !self.deferred_parts.has_category(AuxCategory::Vba) {
            return;
        }

        if let Some(bytes) = self
            .deferred_parts
            .remove_path(AuxCategory::Vba, "xl/vbaProject.bin")
        {
            if self.vba_blob.is_none() {
                self.vba_blob = Some(bytes);
            }
        }

        self.deferred_parts.mark_dirty(AuxCategory::Vba);
    }

    /// Hydrate deferred drawings, charts, images, and their relationships.
    ///
    /// This is the most complex hydration because drawings reference charts and
    /// images through relationship files. The method parses all drawing XML,
    /// drawing relationship files, chart XML, and image binary data.
    pub(crate) fn hydrate_drawings(&mut self) {
        let _scope = self.aux_parse_scope();
        use sheetkit_xml::chart::ChartSpace;
        use sheetkit_xml::drawing::WsDr;
        use sheetkit_xml::relationships::Relationships;

        let needs_drawings = self.deferred_parts.has_category(AuxCategory::Drawings);
        let needs_charts = self.deferred_parts.has_category(AuxCategory::Charts);
        let needs_images = self.deferred_parts.has_category(AuxCategory::Images);
        let needs_drawing_rels = self.deferred_parts.has_category(AuxCategory::DrawingRels);

        if !needs_drawings && !needs_charts && !needs_images && !needs_drawing_rels {
            return;
        }

        if needs_drawings {
            let drawing_entries = self.deferred_parts.take(AuxCategory::Drawings);
            let sheets_by_entry =
                self.sheets_referencing_parts(rel_types::DRAWING, &drawing_entries);
            for ((path, bytes), sheets) in drawing_entries.into_iter().zip(sheets_by_entry) {
                let parsed = parse_aux_xml::<WsDr>(&path, &bytes);
                self.remember_raw_graph_part(path.clone(), bytes);
                if let Ok(drawing) = parsed {
                    let idx = self.drawings.len();
                    self.drawings.push((path, drawing));

                    // Link to sheets via worksheet_drawings.
                    for sheet_idx in sheets {
                        self.worksheet_drawings.insert(sheet_idx, idx);
                    }
                }
            }
        }

        if needs_drawing_rels {
            let rels_entries = self.deferred_parts.take(AuxCategory::DrawingRels);
            // First drawing per path, matching a front-to-back search.
            let mut drawing_positions: HashMap<String, usize> =
                HashMap::with_capacity(self.drawings.len());
            for (position, (path, _)) in self.drawings.iter().enumerate() {
                drawing_positions.entry(path.clone()).or_insert(position);
            }
            for (path, bytes) in rels_entries {
                let parsed = parse_aux_xml::<Relationships>(&path, &bytes);
                self.remember_raw_graph_part(path.clone(), bytes);
                if let Ok(rels) = parsed {
                    // Find the drawing index this .rels file belongs to.
                    let drawing_path = rels_path_to_owner(&path);
                    if let Some(idx) = drawing_positions.get(&drawing_path) {
                        self.drawing_rels.insert(*idx, rels);
                    }
                }
            }
        }

        if needs_charts {
            let chart_entries = self.deferred_parts.take(AuxCategory::Charts);
            for (path, bytes) in chart_entries {
                match parse_aux_xml::<ChartSpace>(&path, &bytes) {
                    Ok(chart) => {
                        self.remember_raw_graph_part(path.clone(), bytes);
                        self.charts.push((path, chart));
                    }
                    Err(_) => {
                        self.raw_charts.push((path, bytes));
                    }
                }
            }
        }

        if needs_images {
            let image_entries = self.deferred_parts.take(AuxCategory::Images);
            for (path, bytes) in image_entries {
                self.images.push((path, bytes));
            }
        }
    }

    /// For each part in `parts`, list the sheets whose worksheet relationships
    /// of `rel_type` resolve to that part's path, in `worksheet_rels`
    /// iteration order.
    ///
    /// One pass over all worksheet relationships: each matching relationship
    /// is resolved once and each sheet's part path is computed at most once,
    /// so the cost is O(parts + relationships) instead of one full scan per
    /// part. The first listed sheet is the one a per-part front-to-back
    /// search over `worksheet_rels` would find.
    pub(crate) fn sheets_referencing_parts(
        &self,
        rel_type: &str,
        parts: &[(String, Vec<u8>)],
    ) -> Vec<Vec<usize>> {
        let mut positions: HashMap<&str, Vec<usize>> = HashMap::with_capacity(parts.len());
        for (position, (path, _)) in parts.iter().enumerate() {
            positions.entry(path.as_str()).or_default().push(position);
        }
        let mut sheets = vec![Vec::new(); parts.len()];
        for (sheet_idx, rels) in &self.worksheet_rels {
            let mut sheet_path: Option<String> = None;
            for rel in rels.relationships.iter().filter(|r| r.rel_type == rel_type) {
                let sheet_path = sheet_path.get_or_insert_with(|| self.sheet_part_path(*sheet_idx));
                let resolved =
                    crate::workbook_paths::resolve_relationship_target(sheet_path, &rel.target);
                let Some(matches) = positions.get(resolved.as_str()) else {
                    continue;
                };
                for &position in matches {
                    let Some(owners) = sheets.get_mut(position) else {
                        continue;
                    };
                    if owners.last() != Some(sheet_idx) {
                        owners.push(*sheet_idx);
                    }
                }
            }
        }
        sheets
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn classify_comment_path() {
        assert_eq!(
            classify_deferred_path("xl/comments1.xml"),
            Some(AuxCategory::Comments)
        );
        assert_eq!(
            classify_deferred_path("xl/comments12.xml"),
            Some(AuxCategory::Comments)
        );
    }

    #[test]
    fn classify_vml_path() {
        assert_eq!(
            classify_deferred_path("xl/drawings/vmlDrawing1.vml"),
            Some(AuxCategory::Vml)
        );
    }

    #[test]
    fn classify_drawing_path() {
        assert_eq!(
            classify_deferred_path("xl/drawings/drawing1.xml"),
            Some(AuxCategory::Drawings)
        );
    }

    #[test]
    fn classify_drawing_rels_path() {
        assert_eq!(
            classify_deferred_path("xl/drawings/_rels/drawing1.xml.rels"),
            Some(AuxCategory::DrawingRels)
        );
    }

    #[test]
    fn classify_chart_path() {
        assert_eq!(
            classify_deferred_path("xl/charts/chart1.xml"),
            Some(AuxCategory::Charts)
        );
    }

    #[test]
    fn classify_image_path() {
        assert_eq!(
            classify_deferred_path("xl/media/image1.png"),
            Some(AuxCategory::Images)
        );
    }

    #[test]
    fn classify_doc_props_paths() {
        assert_eq!(
            classify_deferred_path("docProps/core.xml"),
            Some(AuxCategory::DocProperties)
        );
        assert_eq!(
            classify_deferred_path("docProps/app.xml"),
            Some(AuxCategory::DocProperties)
        );
        assert_eq!(
            classify_deferred_path("docProps/custom.xml"),
            Some(AuxCategory::DocProperties)
        );
    }

    #[test]
    fn classify_pivot_table_path() {
        assert_eq!(
            classify_deferred_path("xl/pivotTables/pivotTable1.xml"),
            Some(AuxCategory::PivotTables)
        );
    }

    #[test]
    fn classify_pivot_cache_path() {
        assert_eq!(
            classify_deferred_path("xl/pivotCache/pivotCacheDefinition1.xml"),
            Some(AuxCategory::PivotCaches)
        );
        assert_eq!(
            classify_deferred_path("xl/pivotCache/pivotCacheRecords1.xml"),
            Some(AuxCategory::PivotCaches)
        );
    }

    #[test]
    fn classify_table_path() {
        assert_eq!(
            classify_deferred_path("xl/tables/table1.xml"),
            Some(AuxCategory::Tables)
        );
    }

    #[test]
    fn classify_slicer_paths() {
        assert_eq!(
            classify_deferred_path("xl/slicers/slicer1.xml"),
            Some(AuxCategory::Slicers)
        );
        assert_eq!(
            classify_deferred_path("xl/slicerCaches/slicerCache1.xml"),
            Some(AuxCategory::SlicerCaches)
        );
    }

    #[test]
    fn classify_threaded_comment_path() {
        assert_eq!(
            classify_deferred_path("xl/threadedComments/threadedComment1.xml"),
            Some(AuxCategory::ThreadedComments)
        );
    }

    #[test]
    fn classify_person_list_path() {
        assert_eq!(
            classify_deferred_path("xl/persons/person.xml"),
            Some(AuxCategory::PersonList)
        );
    }

    #[test]
    fn classify_vba_path() {
        assert_eq!(
            classify_deferred_path("xl/vbaProject.bin"),
            Some(AuxCategory::Vba)
        );
    }

    #[test]
    fn classify_unknown_path() {
        assert_eq!(classify_deferred_path("xl/foo/bar.xml"), None);
        assert_eq!(
            classify_deferred_path("xl/printerSettings/printerSettings1.bin"),
            None
        );
    }

    #[test]
    fn insert_and_take() {
        let mut deferred = DeferredAuxParts::new();
        deferred.insert("xl/comments1.xml".to_string(), b"<Comments/>".to_vec());
        deferred.insert(
            "xl/charts/chart1.xml".to_string(),
            b"<c:chartSpace/>".to_vec(),
        );

        assert!(deferred.has_category(AuxCategory::Comments));
        assert!(deferred.has_category(AuxCategory::Charts));
        assert!(!deferred.has_category(AuxCategory::Tables));

        let comments = deferred.take(AuxCategory::Comments);
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].0, "xl/comments1.xml");
        assert!(deferred.is_hydrated(AuxCategory::Comments));
        assert!(!deferred.has_category(AuxCategory::Comments));
    }

    #[test]
    fn parsed_parts_are_memoized_until_entries_change() {
        use std::cell::Cell;

        let mut deferred = DeferredAuxParts::new();
        deferred.insert("xl/drawings/drawing1.xml".to_string(), b"one".to_vec());
        let parses = Cell::new(0);
        let parse = |bytes: &[u8]| {
            parses.set(parses.get() + 1);
            bytes.len()
        };
        let path = "xl/drawings/drawing1.xml";
        assert_eq!(
            deferred
                .parsed(AuxCategory::Drawings, path, "len", parse)
                .as_deref(),
            Some(&3)
        );
        assert_eq!(
            deferred
                .parsed(AuxCategory::Drawings, path, "len", parse)
                .as_deref(),
            Some(&3)
        );
        assert_eq!(parses.get(), 1);

        deferred.insert("xl/drawings/drawing2.xml".to_string(), b"two!".to_vec());
        deferred.parsed(AuxCategory::Drawings, path, "len", parse);
        assert_eq!(parses.get(), 2);

        deferred.remove_path(AuxCategory::Drawings, "xl/drawings/drawing2.xml");
        deferred.parsed(AuxCategory::Drawings, path, "len", parse);
        assert_eq!(parses.get(), 3);

        deferred.take(AuxCategory::Drawings);
        assert!(deferred
            .parsed(AuxCategory::Drawings, path, "len", parse)
            .is_none());
        assert_eq!(parses.get(), 3);
    }

    #[test]
    fn remove_path() {
        let mut deferred = DeferredAuxParts::new();
        deferred.insert("xl/comments1.xml".to_string(), b"data1".to_vec());
        deferred.insert("xl/comments2.xml".to_string(), b"data2".to_vec());

        let data = deferred.remove_path(AuxCategory::Comments, "xl/comments1.xml");
        assert_eq!(data.as_deref(), Some(b"data1".as_slice()));
        assert!(deferred.has_category(AuxCategory::Comments));

        let data2 = deferred.remove_path(AuxCategory::Comments, "xl/comments2.xml");
        assert_eq!(data2.as_deref(), Some(b"data2".as_slice()));
        assert!(!deferred.has_category(AuxCategory::Comments));
    }

    #[test]
    fn dirty_tracking() {
        let mut deferred = DeferredAuxParts::new();
        assert!(!deferred.is_dirty(AuxCategory::DocProperties));

        deferred.mark_dirty(AuxCategory::DocProperties);
        assert!(deferred.is_dirty(AuxCategory::DocProperties));
        assert!(!deferred.is_dirty(AuxCategory::Charts));
    }

    #[test]
    fn remaining_parts_iteration() {
        let mut deferred = DeferredAuxParts::new();
        deferred.insert("xl/comments1.xml".to_string(), b"a".to_vec());
        deferred.insert("xl/charts/chart1.xml".to_string(), b"b".to_vec());

        deferred.take(AuxCategory::Comments);

        let remaining: Vec<(&str, &[u8])> = deferred.remaining_parts().collect();
        assert_eq!(remaining.len(), 1);
        assert_eq!(remaining[0].0, "xl/charts/chart1.xml");
    }

    #[test]
    fn is_empty_checks() {
        let mut deferred = DeferredAuxParts::new();
        assert!(deferred.is_empty());

        deferred.insert("xl/comments1.xml".to_string(), b"data".to_vec());
        assert!(!deferred.is_empty());

        deferred.take(AuxCategory::Comments);
        assert!(deferred.is_empty());
    }

    #[test]
    fn rels_path_to_owner_basic() {
        assert_eq!(
            super::rels_path_to_owner("xl/drawings/_rels/drawing1.xml.rels"),
            "xl/drawings/drawing1.xml"
        );
        assert_eq!(
            super::rels_path_to_owner("xl/worksheets/_rels/sheet1.xml.rels"),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(super::rels_path_to_owner("_rels/.rels"), "");
    }

    use crate::workbook::open_options::{OpenOptions, ReadMode};
    use crate::workbook::Workbook;

    #[test]
    fn lazy_open_doc_props_roundtrip() {
        let mut wb = Workbook::new();
        wb.set_doc_props(crate::doc_props::DocProperties {
            title: Some("Test Title".to_string()),
            creator: Some("Test Author".to_string()),
            ..Default::default()
        });
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
        let saved = wb2.save_to_buffer().unwrap();

        let wb3 = Workbook::open_from_buffer(&saved).unwrap();
        let props = wb3.get_doc_props();
        assert_eq!(props.title.as_deref(), Some("Test Title"));
        assert_eq!(props.creator.as_deref(), Some("Test Author"));
    }

    #[test]
    fn lazy_open_set_doc_props_hydrates_first() {
        let mut wb = Workbook::new();
        wb.set_doc_props(crate::doc_props::DocProperties {
            title: Some("Original".to_string()),
            ..Default::default()
        });
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

        // Setting new doc props should hydrate first, then overwrite.
        wb2.set_doc_props(crate::doc_props::DocProperties {
            title: Some("Updated".to_string()),
            ..Default::default()
        });
        let saved = wb2.save_to_buffer().unwrap();

        let wb3 = Workbook::open_from_buffer(&saved).unwrap();
        let props = wb3.get_doc_props();
        assert_eq!(props.title.as_deref(), Some("Updated"));
    }

    #[test]
    fn lazy_open_table_roundtrip() {
        let mut wb = Workbook::new();
        wb.set_cell_value(
            "Sheet1",
            "A1",
            crate::cell::CellValue::String("Name".to_string()),
        )
        .unwrap();
        wb.set_cell_value(
            "Sheet1",
            "B1",
            crate::cell::CellValue::String("Value".to_string()),
        )
        .unwrap();
        wb.set_cell_value(
            "Sheet1",
            "A2",
            crate::cell::CellValue::String("Alice".to_string()),
        )
        .unwrap();
        wb.set_cell_value("Sheet1", "B2", crate::cell::CellValue::Number(10.0))
            .unwrap();
        wb.add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "TestTable".to_string(),
                display_name: "TestTable".to_string(),
                range: "A1:B2".to_string(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "Name".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..Default::default()
            },
        )
        .unwrap();
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
        let saved = wb2.save_to_buffer().unwrap();

        let wb3 = Workbook::open_from_buffer(&saved).unwrap();
        let tables = wb3.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].name, "TestTable");
    }

    #[test]
    fn lazy_open_add_table_after_deferred() {
        let mut wb = Workbook::new();
        wb.set_cell_value(
            "Sheet1",
            "A1",
            crate::cell::CellValue::String("Name".to_string()),
        )
        .unwrap();
        wb.set_cell_value(
            "Sheet1",
            "B1",
            crate::cell::CellValue::String("Value".to_string()),
        )
        .unwrap();
        wb.set_cell_value(
            "Sheet1",
            "A2",
            crate::cell::CellValue::String("Alice".to_string()),
        )
        .unwrap();
        wb.set_cell_value("Sheet1", "B2", crate::cell::CellValue::Number(10.0))
            .unwrap();
        wb.add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "ExistingTable".to_string(),
                display_name: "ExistingTable".to_string(),
                range: "A1:B2".to_string(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "Name".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..Default::default()
            },
        )
        .unwrap();

        wb.set_cell_value(
            "Sheet1",
            "D1",
            crate::cell::CellValue::String("Col1".to_string()),
        )
        .unwrap();
        wb.set_cell_value(
            "Sheet1",
            "D2",
            crate::cell::CellValue::String("Row1".to_string()),
        )
        .unwrap();
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

        // Adding a new table should hydrate existing tables first.
        wb2.add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "NewTable".to_string(),
                display_name: "NewTable".to_string(),
                range: "D1:D2".to_string(),
                columns: vec![crate::table::TableColumn {
                    name: "Col1".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                ..Default::default()
            },
        )
        .unwrap();

        let saved = wb2.save_to_buffer().unwrap();
        let wb3 = Workbook::open_from_buffer(&saved).unwrap();
        let tables = wb3.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 2);
        let names: Vec<&str> = tables.iter().map(|t| t.name.as_str()).collect();
        assert!(names.contains(&"ExistingTable"));
        assert!(names.contains(&"NewTable"));
    }

    #[test]
    fn typed_deferred_parts_classifies_correctly() {
        let mut wb = Workbook::new();
        wb.set_cell_value(
            "Sheet1",
            "A1",
            crate::cell::CellValue::String("data".to_string()),
        )
        .unwrap();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Tester".to_string(),
                text: "comment".to_string(),
            },
        )
        .unwrap();
        wb.set_doc_props(crate::doc_props::DocProperties {
            title: Some("Test".to_string()),
            ..Default::default()
        });
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

        // The typed deferred parts should have entries.
        assert!(wb2.deferred_parts.has_any());
        // Comments should be in the Comments category.
        assert!(wb2.deferred_parts.has_category(AuxCategory::Comments));
        // Doc props should be in the DocProperties category.
        assert!(wb2.deferred_parts.has_category(AuxCategory::DocProperties));
    }

    #[test]
    fn deferred_parts_not_duplicated_on_save() {
        let mut wb = Workbook::new();
        wb.set_cell_value(
            "Sheet1",
            "A1",
            crate::cell::CellValue::String("data".to_string()),
        )
        .unwrap();
        wb.set_doc_props(crate::doc_props::DocProperties {
            title: Some("Round-trip".to_string()),
            ..Default::default()
        });
        let buf = wb.save_to_buffer().unwrap();

        // Open in lazy mode and save without touching anything.
        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
        let saved = wb2.save_to_buffer().unwrap();

        // Re-open in eager mode and check the doc props are preserved.
        let wb3 = Workbook::open_from_buffer(&saved).unwrap();
        let props = wb3.get_doc_props();
        assert_eq!(props.title.as_deref(), Some("Round-trip"));
    }

    #[test]
    fn hydrate_doc_props_on_set_custom_property() {
        let mut wb = Workbook::new();
        wb.set_custom_property(
            "OriginalProp",
            crate::doc_props::CustomPropertyValue::String("original".to_string()),
        );
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

        // Setting a new custom property should hydrate existing ones.
        wb2.set_custom_property(
            "NewProp",
            crate::doc_props::CustomPropertyValue::String("new".to_string()),
        );
        let saved = wb2.save_to_buffer().unwrap();

        let wb3 = Workbook::open_from_buffer(&saved).unwrap();
        let orig = wb3.get_custom_property("OriginalProp");
        assert!(orig.is_some(), "Original custom property must survive");
        let new_val = wb3.get_custom_property("NewProp");
        assert!(new_val.is_some(), "New custom property must be present");
    }

    #[test]
    fn unparseable_pivot_parts_stay_deferred_after_hydration() {
        let mut wb = Workbook::new();
        // UTF-16LE with a byte order mark: well-formed XML, not UTF-8.
        let mut utf16 = vec![0xFF, 0xFE];
        for unit in "<pivotTableDefinition/>".encode_utf16() {
            utf16.extend_from_slice(&unit.to_le_bytes());
        }
        let entity = b"<pivotCacheDefinition>&foo;</pivotCacheDefinition>".to_vec();
        for (path, bytes) in [
            ("xl/pivotTables/pivotTable1.xml", utf16.clone()),
            ("xl/pivotCache/pivotCacheDefinition1.xml", entity.clone()),
            ("xl/pivotCache/pivotCacheRecords1.xml", vec![0xFF, 0xFE]),
        ] {
            assert!(wb.deferred_parts.insert(path.to_string(), bytes));
        }

        wb.hydrate_pivot_tables();

        assert!(wb.pivot_tables.is_empty());
        assert!(wb.pivot_cache_defs.is_empty());
        assert!(wb.pivot_cache_records.is_empty());
        assert_eq!(
            wb.deferred_parts
                .get_path(AuxCategory::PivotTables, "xl/pivotTables/pivotTable1.xml"),
            Some(utf16.as_slice())
        );
        assert_eq!(
            wb.deferred_parts.get_path(
                AuxCategory::PivotCaches,
                "xl/pivotCache/pivotCacheDefinition1.xml"
            ),
            Some(entity.as_slice())
        );
        assert!(wb
            .deferred_parts
            .get_path(
                AuxCategory::PivotCaches,
                "xl/pivotCache/pivotCacheRecords1.xml"
            )
            .is_some());
    }

    #[test]
    fn decode_aux_xml_rejects_lossy_input_and_names_the_part() {
        assert_eq!(decode_aux_xml("xl/a.xml", b"<a/>").unwrap(), "<a/>");
        match decode_aux_xml("xl/a.xml", &[b'<', 0xFF, b'>']) {
            Err(Error::XmlDeserialize(message)) => assert!(message.starts_with("xl/a.xml: ")),
            other => panic!("expected a typed decode error, got {other:?}"),
        }
    }
}
