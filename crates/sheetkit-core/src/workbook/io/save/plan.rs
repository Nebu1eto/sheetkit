//! The save plan: every package part, decided once before anything is written.
//!
//! Each part family adds its parts to one [`SavePlan`]. The plan owns the path
//! of every part, so whether a path is in use has a single answer, and it owns
//! the content types and relationships that describe the parts. Planning only
//! borrows the workbook, so it can be repeated.

use std::borrow::Cow;

use super::*;
use package_meta::register_owned_override;

/// Position of a part in the package. The declaration order is the order in
/// which a save writes the parts; parts with equal positions are sorted by path.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum PartOrder {
    ContentTypes,
    PackageRels,
    DocProps,
    Workbook,
    WorkbookRels,
    /// The worksheet at this index.
    Worksheet(usize, WorksheetEntry),
    Styles,
    SharedStrings,
    Theme,
    /// Comments, VML drawings, form controls, threaded comments and persons.
    Comments,
    Tables,
    /// Pivot tables, pivot caches, slicers and slicer caches.
    Pivots,
    /// Drawings, their relationships, charts and images.
    Drawings,
    Vba,
    /// Parts copied from the source package without interpretation.
    Preserved,
}

/// The two parts of one worksheet, in writing order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum WorksheetEntry {
    Part,
    Relationships,
}

/// Where the bytes of a part come from. Large parts are serialized only when
/// the part is written.
pub(super) enum PartBody<'a> {
    /// A model serialized by quick-xml.
    Xml(XmlModel<'a>),
    /// An XML document SheetKit built as text; it passes the character filter.
    GeneratedXml(String),
    /// XML bytes written as they are, under the XML part limit.
    XmlBytes(Cow<'a, [u8]>),
    /// Bytes written as they are; the XML part limit applies to XML extensions.
    PackageBytes(&'a [u8]),
    SharedStrings(&'a SharedStringTable),
    PivotCacheRecords {
        records: &'a sheetkit_xml::pivot_cache::PivotCacheRecords,
        /// The cache definition that owns the records, when it is known.
        definition: Option<&'a sheetkit_xml::pivot_cache::PivotCacheDefinition>,
    },
    StreamedWorksheet(&'a crate::stream::StreamedSheetData),
    /// The compressed entry of the same name in the source package.
    SourceEntry,
    Worksheet(Box<worksheets::WorksheetModel>),
}

/// A model that quick-xml serializes as a whole part.
pub(super) enum XmlModel<'a> {
    ContentTypes(ContentTypes),
    Relationships(Cow<'a, Relationships>),
    Workbook(&'a WorkbookXml),
    Styles(&'a StyleSheet),
    Comments(&'a Comments),
    ThreadedComments(&'a sheetkit_xml::threaded_comment::ThreadedComments),
    Persons(&'a sheetkit_xml::threaded_comment::PersonList),
    Table(&'a sheetkit_xml::table::TableXml),
    PivotTable(&'a sheetkit_xml::pivot_table::PivotTableDefinition),
    PivotCacheDefinition(&'a sheetkit_xml::pivot_cache::PivotCacheDefinition),
    Slicers(&'a sheetkit_xml::slicer::SlicerDefinitions),
    Chart(&'a ChartSpace),
    AppProperties(&'a sheetkit_xml::doc_props::ExtendedProperties),
}

impl Serialize for XmlModel<'_> {
    fn serialize<S: serde::Serializer>(
        &self,
        serializer: S,
    ) -> std::result::Result<S::Ok, S::Error> {
        match self {
            Self::ContentTypes(model) => model.serialize(serializer),
            Self::Relationships(model) => model.serialize(serializer),
            Self::Workbook(model) => model.serialize(serializer),
            Self::Styles(model) => model.serialize(serializer),
            Self::Comments(model) => model.serialize(serializer),
            Self::ThreadedComments(model) => model.serialize(serializer),
            Self::Persons(model) => model.serialize(serializer),
            Self::Table(model) => model.serialize(serializer),
            Self::PivotTable(model) => model.serialize(serializer),
            Self::PivotCacheDefinition(model) => model.serialize(serializer),
            Self::Slicers(model) => model.serialize(serializer),
            Self::Chart(model) => model.serialize(serializer),
            Self::AppProperties(model) => model.serialize(serializer),
        }
    }
}

/// One package part to write.
pub(super) struct PlannedPart<'a> {
    pub path: String,
    pub order: PartOrder,
    pub body: PartBody<'a>,
}

/// A path that belongs to the holder. Only [`SavePlan::claim`] creates one,
/// so no two parts of a plan can share a path.
pub(super) struct ClaimedPath(String);

impl ClaimedPath {
    pub(super) fn as_str(&self) -> &str {
        &self.0
    }
}

struct Claim {
    path: String,
    /// Whether the part is copied from the source package.
    preserved: bool,
}

/// What the other part families decided about a worksheet's XML.
#[derive(Default)]
pub(super) struct SheetLinks {
    /// Relationship ID for `legacyDrawing`. `Some(None)` removes the element,
    /// `None` keeps the one of the model.
    pub legacy_drawing: Option<Option<String>>,
    /// Relationship IDs for `tableParts`; `None` keeps the element of the model.
    pub table_parts: Option<Vec<String>>,
    /// Changes to the controls; `None` keeps the element of the model.
    pub controls: Option<ControlLinks>,
}

/// How the controls of a worksheet differ from those of its model.
pub(super) struct ControlLinks {
    /// Relationship IDs of the controls that stay. Their elements are written
    /// as they are; those of other controls are left out.
    pub kept: HashSet<String>,
    /// `(shapeId, r:id, name)` of every new form control.
    pub added: Vec<(usize, String, String)>,
}

/// Package parts, content types and relationships of one save.
pub(super) struct SavePlan<'a> {
    pub content_types: ContentTypes,
    pub package_rels: Relationships,
    pub workbook_rels: Relationships,
    pub worksheet_rels: HashMap<usize, Relationships>,
    /// Parallel to `Workbook::worksheets`.
    pub sheet_links: Vec<SheetLinks>,
    parts: Vec<PlannedPart<'a>>,
    /// Claimed paths by their ASCII-folded form: part names compare
    /// case-insensitively.
    claims: HashMap<String, Claim>,
    /// ASCII-folded paths of source parts that this save leaves out.
    omitted: HashSet<String>,
}

/// Names that belong to one kind of part even when a save writes no such part.
const RESERVED_PATHS: [&str; 3] = [
    "xl/theme/theme1.xml",
    "xl/vbaProject.bin",
    "xl/persons/person.xml",
];

impl<'a> SavePlan<'a> {
    fn new(workbook: &Workbook) -> Self {
        Self {
            content_types: workbook.content_types.clone(),
            package_rels: workbook.package_rels.clone(),
            workbook_rels: workbook.workbook_rels.clone(),
            worksheet_rels: workbook.worksheet_rels.clone(),
            sheet_links: std::iter::repeat_with(SheetLinks::default)
                .take(workbook.worksheets.len())
                .collect(),
            parts: Vec::new(),
            claims: HashMap::new(),
            omitted: HashSet::new(),
        }
    }

    /// Reserve `path` for one part. Fails when another part already owns it,
    /// also under a different letter case.
    pub(super) fn claim(&mut self, path: impl Into<String>) -> Result<ClaimedPath> {
        self.claim_as(path.into(), false)
    }

    fn claim_as(&mut self, path: String, preserved: bool) -> Result<ClaimedPath> {
        use std::collections::hash_map::Entry;

        match self.claims.entry(path.to_ascii_lowercase()) {
            // The package or the caller brought the conflicting part along.
            Entry::Occupied(owner) if preserved || owner.get().preserved => {
                Err(Error::InvalidArgument(format!(
                    "cannot save because owned part path '{path}' conflicts with preserved raw data"
                )))
            }
            Entry::Occupied(_) => Err(Error::Internal(format!(
                "cannot save because two parts claim the package path '{path}'"
            ))),
            Entry::Vacant(entry) => {
                entry.insert(Claim {
                    path: path.clone(),
                    preserved,
                });
                Ok(ClaimedPath(path))
            }
        }
    }

    /// Add the part of a claimed path. `content_type` is registered as its
    /// only override; `None` keeps what the workbook already declares.
    pub(super) fn add(
        &mut self,
        path: ClaimedPath,
        order: PartOrder,
        content_type: Option<&str>,
        body: PartBody<'a>,
    ) {
        let ClaimedPath(path) = path;
        if let Some(content_type) = content_type {
            register_owned_override(&mut self.content_types, &format!("/{path}"), content_type);
        }
        self.parts.push(PlannedPart { path, order, body });
    }

    /// [`Self::claim`] followed by [`Self::add`].
    pub(super) fn add_new(
        &mut self,
        path: impl Into<String>,
        order: PartOrder,
        content_type: Option<&str>,
        body: PartBody<'a>,
    ) -> Result<()> {
        let path = self.claim(path)?;
        self.add(path, order, content_type, body);
        Ok(())
    }

    /// Copy a part of the source package that no family interprets, unless it
    /// was omitted. A path that a family claimed as well is an error: skipping
    /// the copy would lose the source part silently.
    pub(super) fn preserve(&mut self, path: &str, bytes: &'a [u8]) -> Result<()> {
        if self.is_omitted(path) {
            return Ok(());
        }
        let is_doc_prop = path
            .get(..9)
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("docProps/"));
        let order = if is_doc_prop {
            PartOrder::DocProps
        } else {
            PartOrder::Preserved
        };
        let path = self.claim_as(path.to_string(), true)?;
        self.add(path, order, None, PartBody::PackageBytes(bytes));
        Ok(())
    }

    /// Whether this save writes a part at `path`, in any letter case.
    pub(super) fn claims(&self, path: &str) -> bool {
        self.claims.contains_key(&path.to_ascii_lowercase())
    }

    /// Whether this save certainly writes no part at `path`. A name with
    /// characters that URIs escape may be stored in another form than the one
    /// used here, so nothing is claimed about it.
    pub(super) fn lacks(&self, path: &str) -> bool {
        let has_one_form = path
            .bytes()
            .all(|byte| byte.is_ascii_graphic() && byte != b'%');
        has_one_form && !self.claims(path)
    }

    /// Whether this save writes a part under exactly this name.
    pub(super) fn writes_exactly(&self, path: &str) -> bool {
        self.claims
            .get(&path.to_ascii_lowercase())
            .is_some_and(|claim| claim.path == path)
    }

    /// Leave the source part at `path` out. Must run before the source parts
    /// are planned; relationships to the part are dropped with it.
    pub(super) fn omit(&mut self, path: &str) {
        self.omitted.insert(path.to_ascii_lowercase());
    }

    pub(super) fn is_omitted(&self, path: &str) -> bool {
        self.omitted.contains(&path.to_ascii_lowercase())
    }

    /// Whether a comments or VML part may take `path`, which comes from a
    /// relationship target of the file: a valid part name of moderate length
    /// inside `xl/` that belongs to no other part.
    pub(super) fn is_reusable(&self, path: &str) -> bool {
        path.len() <= crate::workbook_paths::MAX_REUSED_PART_NAME_BYTES
            && !path.ends_with('/')
            && !path.to_ascii_lowercase().ends_with(".rels")
            && path
                .get(..3)
                .is_some_and(|prefix| prefix.eq_ignore_ascii_case("xl/"))
            && crate::workbook_paths::is_valid_package_entry_name(path)
            && !self.is_omitted(path)
            && !self.claims(path)
            && !RESERVED_PATHS
                .iter()
                .any(|reserved| path.eq_ignore_ascii_case(reserved))
    }

    /// Claim the first free path `{prefix}{number}{suffix}`, counting from 1. A
    /// path that only has a relationship part is not free: the new part would
    /// inherit the relationships.
    pub(super) fn claim_numbered(&mut self, prefix: &str, suffix: &str) -> Result<ClaimedPath> {
        let mut number = 1usize;
        loop {
            let candidate = format!("{prefix}{number}{suffix}");
            if !self.claims(&candidate) && !self.claims(&relationship_part_path(&candidate)) {
                return self.claim(candidate);
            }
            number += 1;
        }
    }

    /// Relationships of the worksheet at `index`, created when absent.
    pub(super) fn sheet_rels_mut(&mut self, index: usize) -> &mut Relationships {
        self.worksheet_rels
            .entry(index)
            .or_insert_with(default_relationships)
    }

    /// The parts in writing order.
    pub(super) fn into_parts(mut self) -> Vec<PlannedPart<'a>> {
        self.parts.sort_by(|left, right| {
            left.order
                .cmp(&right.order)
                .then_with(|| left.path.cmp(&right.path))
        });
        self.parts
    }
}

/// Append a relationship under the next free ID and return that ID.
pub(super) fn push_relationship(
    relationships: &mut Relationships,
    rel_type: &str,
    target: String,
) -> String {
    let id = crate::sheet::next_rid(&relationships.relationships);
    relationships.relationships.push(Relationship {
        id: id.clone(),
        rel_type: rel_type.to_string(),
        target,
        target_mode: None,
    });
    id
}

/// The part that an internal relationship of `source` names; `None` for an
/// external one.
pub(super) fn internal_target(source: &str, relationship: &Relationship) -> Option<String> {
    let external = relationship
        .target_mode
        .as_deref()
        .is_some_and(|mode| mode.eq_ignore_ascii_case("External"));
    (!external).then(|| resolve_relationship_target(source, &relationship.target))
}

impl Workbook {
    /// Decide every part of a save in `format`, in writing order.
    ///
    /// Families that own fixed or stored paths claim them first. The source
    /// parts follow, and comments and VML come last, because their paths are
    /// file-controlled and may only take what is left.
    pub(super) fn plan_save(&self, format: WorkbookFormat) -> Result<Vec<PlannedPart<'_>>> {
        let mut plan = SavePlan::new(self);
        let slicers = self.table_slicer_index();
        let sheet_paths = self.claim_worksheets(&mut plan)?;
        self.plan_core_parts(&mut plan, format, &slicers)?;
        self.plan_doc_props(&mut plan)?;
        self.plan_drawings(&mut plan)?;
        self.plan_pivots(&mut plan)?;
        self.plan_tables(&mut plan)?;
        self.plan_threaded_comments(&mut plan)?;
        let notes = self.survey_sheet_notes()?;
        for (path, bytes) in &self.unknown_parts {
            plan.preserve(path, bytes)?;
        }
        for (path, bytes) in self.deferred_parts.remaining_parts() {
            plan.preserve(path, bytes)?;
        }
        self.plan_comments_vml(&mut plan, notes)?;
        self.plan_worksheets(&mut plan, sheet_paths, &slicers)?;
        self.plan_package_meta(&mut plan)?;
        Ok(plan.into_parts())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn two_claims_on_one_path_name_the_path() {
        let workbook = Workbook::new();
        let mut plan = SavePlan::new(&workbook);
        plan.claim("xl/comments1.xml").unwrap();
        let conflict = plan.claim("xl/Comments1.xml").map(|_| ());
        assert!(
            matches!(&conflict, Err(Error::Internal(message)) if message.contains("xl/Comments1.xml")),
            "{conflict:?}"
        );
        let conflict = plan.preserve("xl/comments1.xml", b"");
        assert!(
            matches!(&conflict, Err(Error::InvalidArgument(message)) if message.contains("xl/comments1.xml")),
            "{conflict:?}"
        );
        let next = plan.claim_numbered("xl/comments", ".xml").unwrap();
        assert_eq!(next.as_str(), "xl/comments2.xml");
    }

    #[test]
    fn escaped_names_are_never_reported_as_missing() {
        let workbook = Workbook::new();
        let plan = SavePlan::new(&workbook);
        assert!(plan.lacks("xl/comments1.xml"));
        for undecidable in [
            "xl/comments%201.xml",
            "xl/comments 1.xml",
            "xl/n\u{f6}te.xml",
        ] {
            assert!(!plan.lacks(undecidable), "{undecidable}");
        }
    }
}
