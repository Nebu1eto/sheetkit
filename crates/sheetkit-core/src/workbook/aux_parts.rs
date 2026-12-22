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
use std::collections::{HashMap, HashSet};
use std::sync::{Arc, Mutex, PoisonError};

/// Classifies a ZIP path into a deferred part category by the usual part
/// names, or `None` if the path does not belong to any recognized auxiliary
/// category. The package may declare another category for a part; see
/// [`Workbook::file_deferred_parts`].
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
    /// Roles that the package declares and part names do not tell.
    declared: DeclaredRoles,
    dirty: u32,
    parsed: ParsedPartCache,
    /// Part paths of the sheets whose drawing was searched for form controls.
    controls_read: HashSet<String>,
    /// What [`Self::legacy_drawing_id`] has read, by sheet path.
    legacy_drawing_ids: Mutex<HashMap<String, Option<String>>>,
}

/// What a package declares about its auxiliary parts, by part path.
#[derive(Debug, Default)]
struct DeclaredRoles(HashMap<String, PartRole>);

impl DeclaredRoles {
    /// Record the part at `path` as `role` unless a role is known already.
    /// Parts with a fixed name and relationship parts keep the category that
    /// their name tells.
    fn declare(&mut self, path: String, role: PartRole) {
        let has_fixed_name = matches!(
            classify_deferred_path(&path),
            Some(AuxCategory::DocProperties | AuxCategory::Vba)
        );
        if !has_fixed_name && !path.ends_with(".rels") {
            self.0.entry(path).or_insert(role);
        }
    }

    /// Declare the internal targets of the relationships of `owner` whose type
    /// `role_of` knows. A sheet has at most one notes part, one thread part
    /// and one drawing, and a workbook one person list, so only the first
    /// relationship of these types counts. A sheet can have two VML parts: one
    /// for notes and controls, one for header and footer images.
    fn declare_targets(
        &mut self,
        owner: &str,
        relationships: &Relationships,
        role_of: impl Fn(&str) -> Option<PartRole>,
    ) {
        let mut seen_single = HashSet::new();
        for relationship in &relationships.relationships {
            let rel_type = relationship.rel_type.as_str();
            let is_single = matches!(
                rel_type,
                rel_types::COMMENTS
                    | rel_types::DRAWING
                    | REL_TYPE_THREADED_COMMENT
                    | REL_TYPE_PERSON
            );
            if is_external(relationship) || (is_single && !seen_single.insert(rel_type)) {
                continue;
            }
            if let Some(role) = role_of(rel_type) {
                let target = resolve_relationship_target(owner, &relationship.target);
                self.declare(target, role);
            }
        }
    }

    /// The declared role of `path`, otherwise the one its name tells.
    fn role_of(&self, path: &str) -> PartRole {
        let declared = self.0.get(path).copied();
        declared.unwrap_or_else(|| PartRole::of_name(path))
    }

    /// Forget the roles that agree with the part names.
    fn keep_exceptions(&mut self) {
        self.0.retain(|path, role| PartRole::of_name(path) != *role);
    }
}

/// The kind of part that a relationship type, a content type or a part name
/// stands for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum PartRole {
    /// A part of this category, except pivot cache records.
    Aux(AuxCategory),
    /// The records of a pivot cache, in [`AuxCategory::PivotCaches`].
    PivotCacheRecords,
    /// A part that SheetKit copies without interpretation.
    Opaque,
}

impl PartRole {
    fn category(self) -> Option<AuxCategory> {
        match self {
            Self::Aux(category) => Some(category),
            Self::PivotCacheRecords => Some(AuxCategory::PivotCaches),
            Self::Opaque => None,
        }
    }

    fn of_name(path: &str) -> Self {
        match classify_deferred_path(path) {
            Some(AuxCategory::PivotCaches) if path.contains("pivotCacheRecords") => {
                Self::PivotCacheRecords
            }
            Some(category) => Self::Aux(category),
            None => Self::Opaque,
        }
    }

    /// The role of a part with `content_type`. Only the parts that a complete
    /// open also finds by content type have one, and the companions of a
    /// chart; notes, threads, persons and tables belong to a sheet or the
    /// workbook through a relationship.
    fn of_content_type(content_type: &str) -> Option<Self> {
        let category = match content_type {
            mime_types::DRAWING => AuxCategory::Drawings,
            mime_types::CHART | EXTENDED_CHART_CONTENT_TYPE => AuxCategory::Charts,
            mime_types::PIVOT_TABLE => AuxCategory::PivotTables,
            mime_types::PIVOT_CACHE_DEFINITION => AuxCategory::PivotCaches,
            mime_types::PIVOT_CACHE_RECORDS => return Some(Self::PivotCacheRecords),
            mime_types::SLICER => AuxCategory::Slicers,
            mime_types::SLICER_CACHE => AuxCategory::SlicerCaches,
            "application/vnd.ms-office.chartstyle+xml"
            | "application/vnd.ms-office.chartcolorstyle+xml"
            | "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"
            | "application/vnd.openxmlformats-officedocument.themeOverride+xml" => {
                return Some(Self::Opaque)
            }
            _ => return None,
        };
        Some(Self::Aux(category))
    }

    /// The role of the target of a workbook relationship.
    fn of_workbook_target(rel_type: &str) -> Option<Self> {
        let category = match rel_type {
            rel_types::PIVOT_CACHE_DEF => AuxCategory::PivotCaches,
            rel_types::SLICER_CACHE => AuxCategory::SlicerCaches,
            REL_TYPE_PERSON => AuxCategory::PersonList,
            _ => return None,
        };
        Some(Self::Aux(category))
    }

    /// The role of the target of a sheet relationship.
    fn of_sheet_target(rel_type: &str) -> Option<Self> {
        let category = match rel_type {
            rel_types::COMMENTS => AuxCategory::Comments,
            rel_types::VML_DRAWING => AuxCategory::Vml,
            rel_types::DRAWING => AuxCategory::Drawings,
            rel_types::PIVOT_TABLE => AuxCategory::PivotTables,
            rel_types::TABLE => AuxCategory::Tables,
            rel_types::SLICER => AuxCategory::Slicers,
            REL_TYPE_THREADED_COMMENT => AuxCategory::ThreadedComments,
            _ => return None,
        };
        Some(Self::Aux(category))
    }

    /// The role of the target of a drawing relationship.
    fn of_drawing_target(rel_type: &str) -> Option<Self> {
        match rel_type {
            kind if is_chart_relationship(kind) => Some(Self::Aux(AuxCategory::Charts)),
            rel_types::IMAGE => Some(Self::Aux(AuxCategory::Images)),
            _ => None,
        }
    }

    /// The role of the target of a pivot cache relationship.
    fn of_pivot_cache_target(rel_type: &str) -> Option<Self> {
        (rel_type == rel_types::PIVOT_CACHE_RECORDS).then_some(Self::PivotCacheRecords)
    }

    /// The role of the target of a chart relationship. The styles, colors,
    /// drawn shapes, theme override and embedded data belong to their chart
    /// and are copied with it. Excel keeps the styles and colors next to the
    /// charts, where their names would make them charts of their own.
    fn of_chart_target(rel_type: &str) -> Option<Self> {
        const COMPANIONS: [&str; 6] = [
            "http://schemas.microsoft.com/office/2011/relationships/chartStyle",
            "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject",
        ];
        COMPANIONS.contains(&rel_type).then_some(Self::Opaque)
    }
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

    /// Insert a deferred part under the category that the package declares for
    /// it, or else the one its ZIP path tells.
    /// Returns true if the path was classified and stored, false if unknown.
    pub(crate) fn insert(&mut self, path: String, data: Vec<u8>) -> bool {
        if let Some(cat) = self.declared.role_of(&path).category() {
            self.parsed.clear();
            self.entries.entry(cat).or_default().push((path, data));
            true
        } else {
            false
        }
    }

    /// Use `declared` from now on: move the stored parts that it puts in
    /// another category, and return those that are not auxiliary parts.
    fn declare(&mut self, mut declared: DeclaredRoles) -> Vec<(String, Vec<u8>)> {
        self.parsed.clear();
        declared.keep_exceptions();
        self.declared = declared;
        let mut misfiled = Vec::new();
        for (category, parts) in &mut self.entries {
            let declared = &self.declared;
            misfiled.extend(parts.extract_if(.., |(path, _)| {
                declared.role_of(path).category() != Some(*category)
            }));
        }
        let mut opaque = Vec::new();
        for (path, data) in misfiled {
            if self.declared.role_of(&path).category().is_some() {
                self.insert(path, data);
            } else {
                opaque.push((path, data));
            }
        }
        opaque
    }

    /// Whether the pivot cache part at `path` holds records rather than the
    /// cache definition.
    pub(crate) fn is_pivot_cache_records(&self, path: &str) -> bool {
        self.declared.role_of(path) == PartRole::PivotCacheRecords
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

    /// Remove the parts at `paths` from every category.
    pub(crate) fn remove_all(&mut self, paths: &HashSet<String>) {
        self.parsed.clear();
        for parts in self.entries.values_mut() {
            parts.retain(|(path, _)| !paths.contains(path));
        }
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

    /// Whether the drawing of the sheet at `sheet_path` was searched for form
    /// controls.
    pub(crate) fn are_controls_read(&self, sheet_path: &str) -> bool {
        self.controls_read.contains(sheet_path)
    }

    /// Note that the drawing of the sheet at `sheet_path` was searched for form
    /// controls.
    pub(crate) fn mark_controls_read(&mut self, sheet_path: String) {
        self.controls_read.insert(sheet_path);
    }

    /// The relationship ID in the `legacyDrawing` element of the package part at
    /// `sheet_path`, which never changes. `read` reads it the first time.
    pub(crate) fn legacy_drawing_id(
        &self,
        sheet_path: String,
        read: impl FnOnce() -> Option<String>,
    ) -> Option<String> {
        let ids = self.legacy_drawing_ids.lock();
        let mut ids = ids.unwrap_or_else(PoisonError::into_inner);
        ids.entry(sheet_path).or_insert_with(read).clone()
    }

    /// Mark a category as dirty (modified after hydration).
    pub(crate) fn mark_dirty(&mut self, cat: AuxCategory) {
        self.dirty |= category_bit(cat);
    }

    /// Check if a category is dirty (modified after hydration).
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

use super::drawing_doc::DrawingDoc;
use super::raw_chart::{is_chart_relationship, EXTENDED_CHART_CONTENT_TYPE};
use super::Workbook;
use crate::error::{Error, Result};
use crate::workbook_paths::resolve_relationship_target;
use sheetkit_xml::content_types::mime_types;
use sheetkit_xml::relationships::{rel_types, Relationship, Relationships};
use sheetkit_xml::threaded_comment::{REL_TYPE_PERSON, REL_TYPE_THREADED_COMMENT};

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
    parse_aux_part(path, bytes, |xml| super::io::xml_from_str(xml))
}

/// [`parse_aux_xml`] with the reader of a part that keeps more than its typed
/// model, such as the text for an unchanged save.
pub(crate) fn parse_aux_part<T>(
    path: &str,
    bytes: &[u8],
    parse: impl FnOnce(&str) -> std::result::Result<T, quick_xml::DeError>,
) -> Result<T> {
    parse(decode_aux_xml(path, bytes)?).map_err(|error| {
        match sheetkit_xml::element_budget::violation() {
            Some(violation) => super::budget::typed_element_limit_error(violation),
            None => aux_part_error(path, error),
        }
    })
}

/// Inverse of `relationship_part_path`: given a rels path like
/// `xl/drawings/_rels/drawing1.xml.rels`, return the owner part path
/// `xl/drawings/drawing1.xml`.
pub(crate) fn rels_path_to_owner(rels_path: &str) -> String {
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

/// Whether the target of `relationship` lies outside the package.
pub(crate) fn is_external(relationship: &Relationship) -> bool {
    relationship
        .target_mode
        .as_deref()
        .is_some_and(|mode| mode.eq_ignore_ascii_case("External"))
}

/// The part that an internal relationship of `owner` names; `None` for an
/// external one.
pub(crate) fn internal_target(owner: &str, relationship: &Relationship) -> Option<String> {
    (!is_external(relationship)).then(|| resolve_relationship_target(owner, &relationship.target))
}

impl Workbook {
    /// File the auxiliary parts that an open left unread under the categories
    /// the package declares: by relationship, then by content type override,
    /// then by part name. Getters and edits then find a part under any name,
    /// as a complete open does.
    ///
    /// `unread_paths` limits this to the parts that a complete open could not
    /// read; `None` stands for an open that skipped all auxiliary parts.
    pub(crate) fn file_deferred_parts(&mut self, unread_paths: Option<&HashSet<String>>) {
        let declared = self.declared_roles();
        let deferred: Vec<(String, Vec<u8>)> = self
            .unknown_parts
            .extract_if(.., |(path, _)| {
                unread_paths.is_none_or(|paths| paths.contains(path))
                    && declared.role_of(path).category().is_some()
            })
            .collect();
        let opaque = self.deferred_parts.declare(declared);
        self.unknown_parts.extend(opaque);
        for (path, bytes) in deferred {
            self.deferred_parts.insert(path, bytes);
        }
    }

    /// The roles of all parts that a relationship of the workbook, a sheet, a
    /// drawing, a pivot cache or a chart, or else a content type override,
    /// names.
    fn declared_roles(&self) -> DeclaredRoles {
        let mut typed = DeclaredRoles::default();
        for entry in &self.content_types.overrides {
            if let Some(role) = PartRole::of_content_type(&entry.content_type) {
                typed.declare(entry.part_name.trim_start_matches('/').to_string(), role);
            }
        }

        let mut declared = DeclaredRoles::default();
        declared.declare_targets(
            "xl/workbook.xml",
            &self.workbook_rels,
            PartRole::of_workbook_target,
        );
        for index in 0..self.worksheets.len() {
            if let Some(rels) = self.worksheet_rels.get(&index) {
                let sheet_path = self.sheet_part_path(index);
                declared.declare_targets(&sheet_path, rels, PartRole::of_sheet_target);
            }
        }

        // The remaining relationships are still raw. Their scope keeps this
        // pass out of the budget of the open.
        let _scope = sheetkit_xml::element_budget::ElementBudgetScope::enter_with(
            self.limits.open.parsed_element_bytes,
            self.limits.event_buffer,
        );
        let unknown = self
            .unknown_parts
            .iter()
            .map(|(path, bytes)| (path.as_str(), bytes.as_slice()));
        let mut chart_rels = Vec::new();
        for (path, bytes) in unknown.chain(self.deferred_parts.remaining_parts()) {
            if !path.ends_with(".rels") {
                continue;
            }
            let owner = rels_path_to_owner(path);
            let role = declared.0.get(&owner).copied();
            let role_of = match role.unwrap_or_else(|| typed.role_of(&owner)).category() {
                Some(AuxCategory::Drawings) => {
                    let role = PartRole::Aux(AuxCategory::DrawingRels);
                    declared.0.insert(path.to_string(), role);
                    PartRole::of_drawing_target
                }
                Some(AuxCategory::PivotCaches) => PartRole::of_pivot_cache_target,
                // Which parts are charts is known after the drawings.
                _ => {
                    chart_rels.push((owner, path, bytes));
                    continue;
                }
            };
            if let Ok(rels) = parse_aux_xml::<Relationships>(path, bytes) {
                declared.declare_targets(&owner, &rels, role_of);
            }
        }
        for (owner, path, bytes) in chart_rels {
            let role = declared.0.get(&owner).copied();
            let role = role.unwrap_or_else(|| typed.role_of(&owner));
            if role != PartRole::Aux(AuxCategory::Charts) {
                continue;
            }
            if let Ok(rels) = parse_aux_xml::<Relationships>(path, bytes) {
                declared.declare_targets(&owner, &rels, PartRole::of_chart_target);
            }
        }

        for (path, role) in typed.0 {
            declared.0.entry(path).or_insert(role);
        }
        declared
    }

    /// Path and bytes of the unread person list: the part that the workbook
    /// relationship names, else the one with the usual name.
    pub(crate) fn deferred_person_list(&self) -> Option<(&str, &[u8])> {
        let related = self
            .workbook_rels
            .relationships
            .iter()
            .find(|relationship| relationship.rel_type == REL_TYPE_PERSON)
            .map(|person| resolve_relationship_target("xl/workbook.xml", &person.target));
        let entries = self.deferred_parts.entries(AuxCategory::PersonList)?;
        let find = |wanted: &str| entries.iter().find(|(path, _)| path == wanted);
        related
            .and_then(|path| find(&path))
            .or_else(|| find("xl/persons/person.xml"))
            .map(|(path, bytes)| (path.as_str(), bytes.as_slice()))
    }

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
                    .any(|(path, _)| !self.deferred_parts.is_pivot_cache_records(path))
            });
        if !self.deferred_parts.has_category(AuxCategory::PivotTables) && !has_cache_definitions {
            return;
        }

        let pt_entries = self.deferred_parts.take(AuxCategory::PivotTables);
        for (path, bytes) in pt_entries {
            let parse = sheetkit_xml::pivot_table::parse_pivot_table_xml;
            match parse_aux_part(&path, &bytes, parse) {
                Ok(pt) => self.pivot_tables.push((path, pt)),
                Err(_) => {
                    self.deferred_parts.insert(path, bytes);
                }
            }
        }

        let cache_entries = self.deferred_parts.take(AuxCategory::PivotCaches);
        for (path, bytes) in cache_entries {
            if self.deferred_parts.is_pivot_cache_records(&path) {
                self.deferred_parts.insert(path, bytes);
                continue;
            }
            let parse = sheetkit_xml::pivot_cache::parse_pivot_cache_definition_xml;
            match parse_aux_part(&path, &bytes, parse) {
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
            let parse = sheetkit_xml::slicer::parse_slicer_definitions_xml;
            if let Ok(sd) = parse_aux_part(&path, &bytes, parse) {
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
            threaded.push(parse_aux_part(
                path,
                bytes,
                sheetkit_xml::threaded_comment::parse_threaded_comments_xml,
            )?);
        }
        let owners = self.sheets_referencing_parts(REL_TYPE_THREADED_COMMENT, tc_entries);
        let person_list = self
            .deferred_person_list()
            .map(|(path, bytes)| {
                parse_aux_part(
                    path,
                    bytes,
                    sheetkit_xml::threaded_comment::parse_person_list_xml,
                )
            })
            .transpose()?;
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

    /// Hydrate deferred drawings, charts, images, and their relationships.
    ///
    /// Drawings are indexed and their relationships parsed. Charts stay raw,
    /// because the typed model lacks most of what a chart can hold. Drawings
    /// and relationships that cannot be read are kept as they are.
    pub(crate) fn hydrate_drawings(&mut self) {
        let _scope = self.aux_parse_scope();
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
                let Ok(drawing) = DrawingDoc::parse(&path, &bytes) else {
                    self.remember_raw_graph_part(path, bytes);
                    continue;
                };
                let idx = self.drawings.len();
                self.drawings.push((path, drawing));

                // Link to sheets via worksheet_drawings.
                for sheet_idx in sheets {
                    self.worksheet_drawings.insert(sheet_idx, idx);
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
            self.raw_charts.extend(chart_entries);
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
