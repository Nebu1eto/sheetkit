use super::aux::{internal_target, is_external, rels_path_to_owner};
use super::drawing_doc::{DrawingDoc, DrawingIndex};
use super::raw_chart::is_chart_relationship;
use super::ref_holders::SheetNameEdit;
use super::*;
use active_sheet::select_streamed_tab;
use part_copies::PartCopies;
use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};
use sheetkit_xml::workbook::DefinedName;

mod active_sheet;
mod part_copies;
mod rows_cols;
mod structural;
#[cfg(test)]
mod tests;

/// Which parts the relationships of a package name.
struct RelationshipUses {
    /// Number of relationships that name each part.
    counts: HashMap<String, usize>,
    /// Targets in each relationship part that is kept as bytes, by its path.
    raw_targets: HashMap<String, Vec<String>>,
}

impl RelationshipUses {
    /// Take back the uses by the relationship part `rels_path`. Returns its
    /// targets.
    fn release(&mut self, rels_path: &str) -> Vec<String> {
        let targets = self.raw_targets.remove(rels_path).unwrap_or_default();
        for target in &targets {
            if let Some(count) = self.counts.get_mut(target) {
                *count -= 1;
            }
        }
        targets
    }
}

/// Numbers of the parts whose names share a prefix and a suffix. Part names are
/// case-insensitive.
#[derive(Debug, Default)]
pub(super) struct PartNumbers {
    /// Numbers in use when the names were collected, in ascending order.
    taken: Vec<usize>,
    /// The number handed out last; every smaller one is in use.
    last: usize,
}

impl PartNumbers {
    /// Collect the numbers in use from `occupied`, which also holds every path
    /// in ASCII lower case, as [`Workbook::occupied_part_paths`] returns it.
    fn collect(occupied: &HashSet<String>, prefix: &str, suffix: &str) -> Self {
        let (prefix, suffix) = (prefix.to_ascii_lowercase(), suffix.to_ascii_lowercase());
        let paths = occupied.iter();
        let mut taken: Vec<usize> = paths
            .filter_map(|path| part_number(path, &prefix, &suffix))
            .collect();
        taken.sort_unstable();
        Self { taken, last: 0 }
    }

    /// Take the lowest free number.
    fn take(&mut self) -> usize {
        loop {
            self.last += 1;
            if self.taken.binary_search(&self.last).is_err() {
                return self.last;
            }
        }
    }
}

/// Check that every chart and embedded picture of a drawing names a relationship
/// of the right type.
fn validate_drawing_relationship_ids(
    drawing: &DrawingDoc,
    relationships: &Relationships,
) -> Result<()> {
    let available = relationship_id_types(relationships);
    for anchor in drawing.anchors() {
        let chart = anchor.chart_rid.as_deref().map(|id| (id, rel_types::CHART));
        let image = anchor.embed_rid.as_deref().map(|id| (id, rel_types::IMAGE));
        for (r_id, rel_type) in chart.into_iter().chain(image) {
            if !available.contains(&(r_id, rel_type)) {
                return Err(Error::InvalidArgument(format!(
                    "drawing relationship '{r_id}' is missing or has the wrong type"
                )));
            }
        }
    }
    Ok(())
}

/// Collect the `(id, type)` pairs of `relationships` for constant-time lookup.
fn relationship_id_types(relationships: &Relationships) -> HashSet<(&str, &str)> {
    relationships
        .relationships
        .iter()
        .map(|relationship| (relationship.id.as_str(), relationship.rel_type.as_str()))
        .collect()
}

fn validate_worksheet_relationship_ids(
    worksheet: &WorksheetXml,
    relationships: &Relationships,
) -> Result<()> {
    let available = relationship_id_types(relationships);
    let relationship_matches = |r_id: &str, rel_type: &str| available.contains(&(r_id, rel_type));
    if let Some(drawing) = &worksheet.drawing {
        if !relationship_matches(&drawing.r_id, rel_types::DRAWING) {
            return Err(Error::InvalidArgument(format!(
                "worksheet drawing relationship '{}' is missing or has the wrong type",
                drawing.r_id
            )));
        }
    }
    if let Some(legacy_drawing) = &worksheet.legacy_drawing {
        if !relationship_matches(&legacy_drawing.r_id, rel_types::VML_DRAWING) {
            return Err(Error::InvalidArgument(format!(
                "worksheet legacy drawing relationship '{}' is missing or has the wrong type",
                legacy_drawing.r_id
            )));
        }
    }
    if let Some(page_setup) = &worksheet.page_setup {
        if let Some(r_id) = &page_setup.r_id {
            if !relationship_matches(r_id, rel_types::PRINTER_SETTINGS) {
                return Err(Error::InvalidArgument(format!(
                    "worksheet page setup relationship '{r_id}' is missing or has the wrong type"
                )));
            }
        }
    }
    if let Some(hyperlinks) = &worksheet.hyperlinks {
        for hyperlink in &hyperlinks.hyperlinks {
            if let Some(r_id) = &hyperlink.r_id {
                if !relationship_matches(r_id, rel_types::HYPERLINK) {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet hyperlink relationship '{r_id}' is missing or has the wrong type"
                    )));
                }
            }
        }
    }
    if let Some(table_parts) = &worksheet.table_parts {
        for table_part in &table_parts.table_parts {
            if !relationship_matches(&table_part.r_id, rel_types::TABLE) {
                return Err(Error::InvalidArgument(format!(
                    "worksheet table relationship '{}' is missing or has the wrong type",
                    table_part.r_id
                )));
            }
        }
    }
    Ok(())
}

/// Remove from the copy of a worksheet what names a relationship that
/// `relationships`, those of the copy, do not have. A save writes the note
/// drawing and tables of the copy with relationships of their own, except a note
/// drawing that the copy has a relationship to already.
fn drop_unresolved_references(worksheet: &mut WorksheetXml, relationships: &Relationships) {
    let known: HashSet<&str> = relationships
        .relationships
        .iter()
        // Only controls use these, and a save checks each control on its own.
        .filter(|relationship| relationship.rel_type != rel_types::CONTROL_PROPERTIES)
        .map(|relationship| relationship.id.as_str())
        .collect();
    let is_controls = |slot| slot == sheetkit_xml::worksheet_capture::WorksheetSlot::Controls;
    let is_resolved = |fragment: &XmlFragment| {
        let mut prefixes = Vec::new();
        collect_relationship_prefixes(fragment, &mut prefixes);
        references_resolve(fragment, &prefixes, &known)
    };
    let legacy_drawing = &mut worksheet.legacy_drawing;
    legacy_drawing.take_if(|drawing| !known.contains(drawing.r_id.as_str()));
    worksheet.table_parts = None;
    worksheet
        .opaque
        .retain(|child| is_controls(child.slot) || is_resolved(&child.fragment));
    worksheet.ext_lst.retain(is_resolved);
}

/// Raise the shape number of every control in `worksheet` by `distance`. Returns
/// whether all numbers could be read.
fn move_shape_ids(worksheet: &mut WorksheetXml, distance: u32) -> bool {
    let mut is_complete = true;
    let typed = worksheet.controls.iter_mut();
    for control in typed.flat_map(|controls| &mut controls.controls) {
        match control.shape_id.checked_add(distance) {
            Some(moved) => control.shape_id = moved,
            None => is_complete = false,
        }
    }
    for child in &mut worksheet.opaque {
        child.fragment.for_each_mut(&mut |element| {
            if element.local_name() != "control" {
                return;
            }
            let number = element
                .attr("shapeId")
                .and_then(|id| id.trim().parse::<u32>().ok());
            match number.and_then(|number| number.checked_add(distance)) {
                Some(moved) => element.set_attr("shapeId", moved.to_string()),
                None => is_complete = false,
            }
        });
    }
    is_complete
}

/// Collect the prefixes that `fragment` binds to the relationships namespace.
/// A captured fragment declares every prefix it uses.
fn collect_relationship_prefixes<'a>(fragment: &'a XmlFragment, prefixes: &mut Vec<&'a str>) {
    prefixes.extend(
        fragment
            .attributes
            .iter()
            .filter(|(_, value)| value == sheetkit_xml::namespaces::RELATIONSHIPS)
            .filter_map(|(name, _)| name.strip_prefix("xmlns:")),
    );
    for child in &fragment.children {
        if let XmlFragmentChild::Element(element) = child {
            collect_relationship_prefixes(element, prefixes);
        }
    }
}

/// Whether every attribute with one of `prefixes` names a `known` relationship.
fn references_resolve(fragment: &XmlFragment, prefixes: &[&str], known: &HashSet<&str>) -> bool {
    let attributes_resolve = fragment.attributes.iter().all(|(name, value)| {
        let is_reference = name
            .split_once(':')
            .is_some_and(|(prefix, _)| prefixes.contains(&prefix));
        !is_reference || known.contains(value.as_str())
    });
    attributes_resolve
        && fragment.children.iter().all(|child| match child {
            XmlFragmentChild::Element(element) => references_resolve(element, prefixes, known),
            XmlFragmentChild::Text(_) => true,
        })
}

/// Copy the threads of a sheet under new IDs, which `occupied_ids` gets too.
/// Returns the copy and the new IDs by the old ones in ASCII upper case.
fn clone_threaded_comments_with_new_ids(
    source: &sheetkit_xml::threaded_comment::ThreadedComments,
    occupied_ids: &mut HashSet<String>,
) -> (
    sheetkit_xml::threaded_comment::ThreadedComments,
    HashMap<String, String>,
) {
    let mut cloned = source.clone();
    let mut remapped = HashMap::new();
    for comment in &mut cloned.comments {
        let new_id = loop {
            let candidate = format!("{{{}}}", uuid::Uuid::new_v4().to_string().to_uppercase());
            if occupied_ids.insert(candidate.clone()) {
                break candidate;
            }
        };
        remapped.insert(comment.id.to_ascii_uppercase(), new_id.clone());
        comment.id = new_id;
    }
    for comment in &mut cloned.comments {
        if let Some(parent_id) = &mut comment.parent_id {
            if let Some(new_parent_id) = remapped.get(&parent_id.to_ascii_uppercase()) {
                *parent_id = new_parent_id.clone();
            }
        }
    }
    (cloned, remapped)
}

/// What [`Workbook::copy_sheet`] adds to the workbook, apart from the notes and
/// threads.
struct SheetCopy {
    worksheet: WorksheetXml,
    streamed: Option<crate::stream::StreamedSheetData>,
    /// The drawing of the notes and the controls.
    vml: Option<Vec<u8>>,
    /// The relationships that keep their IDs. Their targets are those of the
    /// source until the copy has a path.
    relationships: Relationships,
    /// The new part of each relationship to one, by relationship ID.
    part_paths: HashMap<String, String>,
    drawing: Option<DrawingCopy>,
    tables: Vec<(String, sheetkit_xml::table::TableXml)>,
    /// The parts that the sheet, its drawings and its tables name.
    parts: PartCopies,
    /// The names of the source sheet, still under its index.
    local_names: Vec<DefinedName>,
}

/// A cloned drawing under a new path, with relationships to copied parts.
struct DrawingCopy {
    path: String,
    drawing: DrawingDoc,
    relationships: Relationships,
}

impl Workbook {
    /// Extend the per-sheet vectors for the empty worksheet that was just
    /// appended to `worksheets`, the workbook part and its relationships.
    fn append_empty_sheet_state(&mut self) {
        self.append_sheet_path();
        if self.sheet_comments.len() < self.worksheets.len() {
            self.sheet_comments.push(None);
        }
        if self.sheet_sparklines.len() < self.worksheets.len() {
            self.sheet_sparklines.push(vec![]);
            self.sheet_sparklines_hydrated.push(true);
        }
        if self.sheet_vml.len() < self.worksheets.len() {
            self.sheet_vml.push(None);
        }
        if self.raw_sheet_xml.len() < self.worksheets.len() {
            self.raw_sheet_xml.push(None);
        }
        if self.sheet_dirty.len() < self.worksheets.len() {
            self.sheet_dirty.push(true);
        }
        if self.sheet_included.len() < self.worksheets.len() {
            self.sheet_included.push(true);
        }
        if self.sheet_materialized.len() < self.worksheets.len() {
            self.sheet_materialized.push(true);
        }
        if self.sheet_package_backed.len() < self.worksheets.len() {
            self.sheet_package_backed.push(false);
        }
        if self.sheet_threaded_comments.len() < self.worksheets.len() {
            self.sheet_threaded_comments.push(None);
        }
        if self.sheet_form_controls.len() < self.worksheets.len() {
            self.sheet_form_controls.push(vec![]);
        }
        if self.sheet_controls_dirty.len() < self.worksheets.len() {
            self.sheet_controls_dirty.push(false);
        }
    }

    /// Record the part path of the worksheet that was just appended to the
    /// workbook part and its relationships.
    fn append_sheet_path(&mut self) {
        let path = self
            .workbook_xml
            .sheets
            .sheets
            .last()
            .and_then(|sheet| {
                self.workbook_rels
                    .relationships
                    .iter()
                    .rev()
                    .find(|relationship| relationship.id == sheet.r_id)
            })
            .map_or_else(
                || self.sheet_part_path(self.sheet_paths.len()),
                |relationship| {
                    crate::workbook_paths::resolve_relationship_target(
                        "xl/workbook.xml",
                        &relationship.target,
                    )
                },
            );
        self.sheet_paths.push(path);
        self.sheet_kinds.push(SheetKind::Worksheet);
    }

    /// Return the names of all sheets in workbook order. Chart, dialog and
    /// macro sheets are listed too, although their content cannot be read or
    /// edited.
    pub fn sheet_names(&self) -> Vec<&str> {
        self.worksheets
            .iter()
            .map(|(name, _)| name.as_str())
            .collect()
    }

    /// Create a new empty sheet with the given name. Returns the 0-based sheet index.
    pub fn new_sheet(&mut self, name: &str) -> Result<usize> {
        let occupied_paths = self.occupied_part_paths();
        let idx = crate::sheet::add_sheet_with_occupied_paths(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            name,
            WorksheetXml::default(),
            occupied_paths,
        )?;
        self.append_empty_sheet_state();
        self.rebuild_sheet_index();
        Ok(idx)
    }

    /// Delete a worksheet by name.
    ///
    /// References to the sheet become `#REF!` in formulas, defined names,
    /// validations, conditional formats, links, sparklines, tables, charts and
    /// form controls. A reference to a range of sheets that starts or ends with
    /// the deleted one shrinks. The names whose scope is the sheet go with it.
    ///
    /// If the sheet was the active one, the next visible sheet becomes active,
    /// or else the nearest visible one before it.
    ///
    /// An error changes nothing. Returns [`Error::InvalidArgument`] for a chart,
    /// dialog or macro sheet and for the last visible sheet. Streamed rows and
    /// `sheet_rows` are handled as in [`Workbook::set_sheet_name`].
    pub fn delete_sheet(&mut self, name: &str) -> Result<()> {
        let idx = self.sheet_index(name)?;
        self.assert_parallel_vecs_in_sync();
        if self.worksheets.len() <= 1 {
            return Err(Error::InvalidSheetName(
                "cannot delete the last sheet in a workbook".into(),
            ));
        }
        let is_visible = active_sheet::is_visible;
        let sheets = &self.workbook_xml.sheets.sheets;
        let mut others = sheets.iter().enumerate().filter(|(other, _)| *other != idx);
        if is_visible(&sheets[idx]) && !others.any(|(_, entry)| is_visible(entry)) {
            return Err(Error::InvalidArgument(
                "cannot delete the last visible sheet".into(),
            ));
        }
        if self.worksheet_rels.get(&idx).is_some_and(|rels| {
            rels.relationships.iter().any(|relationship| {
                relationship.rel_type == rel_types::PIVOT_TABLE
                    || relationship.rel_type == rel_types::SLICER
                    || relationship.rel_type == rel_types::SLICER_CACHE
                    || relationship.rel_type.ends_with("/timeline")
            })
        }) {
            return Err(Error::InvalidArgument(
                "cannot delete a sheet with pivot, slicer or timeline relationships safely".into(),
            ));
        }
        self.ensure_drawing_relationships_hydratable(idx)?;
        let mut edit = SheetNameEdit::Delete {
            name: name.to_string(),
            sheets: self.sheet_names().into_iter().map(String::from).collect(),
        };
        self.check_sheet_names(&mut edit, Some(idx))?;
        self.hydrate_lifecycle_parts_for_delete(idx)?;
        let deleted_drawing_idx = self.ensure_owned_drawing_parsed(idx)?;
        let deleted_sheet_path = self.sheet_part_path(idx);
        let deleted_direct_targets: Vec<String> = self
            .worksheet_rels
            .get(&idx)
            .into_iter()
            .flat_map(|rels| &rels.relationships)
            .filter(|relationship| relationship.target_mode.as_deref() != Some("External"))
            .map(|relationship| {
                crate::workbook_paths::resolve_relationship_target(
                    &deleted_sheet_path,
                    &relationship.target,
                )
            })
            .collect();
        self.apply_sheet_names(&mut edit, Some(idx))?;
        let deleted_sheet_id = self.workbook_xml.sheets.sheets[idx].sheet_id;

        crate::sheet::delete_sheet(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            name,
        )?;

        if let Some(defined_names) = &mut self.workbook_xml.defined_names {
            defined_names
                .defined_names
                .retain(|defined_name| defined_name.local_sheet_id != Some(idx as u32));
            for defined_name in &mut defined_names.defined_names {
                if let Some(local_sheet_id) = &mut defined_name.local_sheet_id {
                    if *local_sheet_id > idx as u32 {
                        *local_sheet_id -= 1;
                    }
                }
            }
            if defined_names.defined_names.is_empty() {
                self.workbook_xml.defined_names = None;
            }
        }

        // Remove all per-sheet parallel data at once. After delete_sheet
        // above, worksheets has already been shortened by 1 so these
        // vectors must follow.
        self.sheet_comments.remove(idx);
        self.sheet_sparklines.remove(idx);
        self.sheet_sparklines_hydrated.remove(idx);
        self.sheet_vml.remove(idx);
        self.raw_sheet_xml.remove(idx);
        self.sheet_dirty.remove(idx);
        self.sheet_included.remove(idx);
        self.sheet_materialized.remove(idx);
        self.sheet_package_backed.remove(idx);
        self.sheet_threaded_comments.remove(idx);
        self.sheet_form_controls.remove(idx);
        self.sheet_controls_dirty.remove(idx);

        // Remove tables belonging to the deleted sheet and re-index remaining.
        self.tables.retain(|(_, _, si)| *si != idx);
        for (_, _, si) in &mut self.tables {
            if *si > idx {
                *si -= 1;
            }
        }

        // Remove and reindex streamed sheet data.
        self.streamed_sheets.remove(&idx);
        self.streamed_sheets = self
            .streamed_sheets
            .drain()
            .map(|(i, data)| if i > idx { (i - 1, data) } else { (i, data) })
            .collect();

        self.reindex_sheet_maps_after_delete(idx);
        if let Some(drawing_idx) = deleted_drawing_idx {
            self.remove_unreferenced_drawing(drawing_idx);
        }
        self.remove_unreferenced_parts(deleted_direct_targets);
        self.rebuild_sheet_index();
        self.replace_deleted_active_sheet(idx);
        self.leave_deleted_sheet_in_custom_views(deleted_sheet_id);
        Ok(())
    }

    fn hydrate_lifecycle_parts_for_delete(&mut self, deleted_sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let parse_entries = |category, validate: &dyn Fn(&str) -> bool| -> Result<()> {
            if let Some(entries) = self.deferred_parts.entries(category) {
                for (path, bytes) in entries {
                    let xml = std::str::from_utf8(bytes)
                        .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                    if !validate(xml) {
                        super::io::check_element_budget()?;
                        return Err(Error::XmlDeserialize(format!(
                            "cannot hydrate lifecycle part '{path}'"
                        )));
                    }
                }
            }
            Ok(())
        };
        parse_entries(AuxCategory::Comments, &|xml| {
            sheetkit_xml::comments::parse_comments_xml(xml).is_ok()
        })?;
        parse_entries(AuxCategory::Tables, &|xml| {
            sheetkit_xml::table::parse_table_xml(xml).is_ok()
        })?;
        parse_entries(AuxCategory::ThreadedComments, &|xml| {
            sheetkit_xml::threaded_comment::parse_threaded_comments_xml(xml).is_ok()
        })?;
        parse_entries(AuxCategory::PersonList, &|xml| {
            sheetkit_xml::threaded_comment::parse_person_list_xml(xml).is_ok()
        })?;
        let owned_drawing = self.owned_drawing_path(deleted_sheet_idx);
        if let Some(drawing_path) = owned_drawing.as_deref() {
            let drawing_rels_path = relationship_part_path(drawing_path);
            for (path, bytes) in self
                .deferred_parts
                .entries(AuxCategory::Drawings)
                .into_iter()
                .flatten()
                .filter(|(path, _)| path == drawing_path)
            {
                DrawingIndex::scan(path, bytes)?;
            }
            for (path, bytes) in self
                .deferred_parts
                .entries(AuxCategory::DrawingRels)
                .into_iter()
                .flatten()
                .filter(|(path, _)| path == &drawing_rels_path)
            {
                let xml = std::str::from_utf8(bytes)
                    .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                super::io::xml_from_str::<Relationships>(xml).map_err(|error| {
                    super::io::budget_error_or(Error::XmlDeserialize(format!(
                        "cannot hydrate lifecycle part '{path}': {error}"
                    )))
                })?;
            }
        }

        // The parts of an opaque sheet stay deferred: a save copies the sheet
        // itself, so the relationship ids in it must keep their targets.
        let comment_entries = self.deferred_parts.take(AuxCategory::Comments);
        for (path, bytes) in comment_entries {
            let owner = self.find_sheet_for_owned_rel_path(rel_types::COMMENTS, &path);
            if owner.is_some_and(|idx| self.sheet_kind(idx) != SheetKind::Worksheet) {
                self.deferred_parts.insert(path, bytes);
                continue;
            }
            let comments = super::io::parse_comments_part(&path, &bytes)?;
            if let Some(sheet_idx) = owner {
                self.sheet_comments[sheet_idx] = Some(comments);
            }
        }
        let vml_entries = self.deferred_parts.take(AuxCategory::Vml);
        for (path, bytes) in vml_entries {
            if let Some(sheet_idx) =
                self.find_sheet_for_owned_rel_path(rel_types::VML_DRAWING, &path)
            {
                if sheet_idx != deleted_sheet_idx
                    && self.sheet_kind(sheet_idx) == SheetKind::Worksheet
                    && self.note_vml_path(sheet_idx).as_deref() == Some(path.as_str())
                {
                    self.sheet_vml[sheet_idx] = Some(bytes);
                } else {
                    // The drawing of a header image, which no operation edits, or
                    // one of the deleted sheet, which goes with its images below.
                    self.deferred_parts.insert(path, bytes);
                }
            }
        }
        if !self.deferred_parts.is_empty() {
            self.deferred_parts.mark_dirty(AuxCategory::Comments);
            self.deferred_parts.mark_dirty(AuxCategory::Vml);
        }
        self.hydrate_tables()?;
        self.hydrate_threaded_comments()?;
        self.hydrate_drawings();
        // Drawing parts that fail to parse stay raw; an exhausted budget
        // still fails the operation.
        super::io::check_element_budget()?;
        Ok(())
    }

    /// Find the sheet that owns `part_path` through a `rel_type` relationship.
    ///
    /// The lowest matching sheet index wins so the owner does not depend on
    /// map iteration order.
    fn find_sheet_for_owned_rel_path(&self, rel_type: &str, part_path: &str) -> Option<usize> {
        self.worksheet_rels
            .iter()
            .filter_map(|(sheet_idx, rels)| {
                rels.relationships
                    .iter()
                    .any(|relationship| {
                        relationship.rel_type == rel_type
                            && crate::workbook_paths::resolve_relationship_target(
                                &self.sheet_part_path(*sheet_idx),
                                &relationship.target,
                            ) == part_path
                    })
                    .then_some(*sheet_idx)
            })
            .min()
    }

    /// Materialize only the deferred closure owned by a sheet being copied.
    ///
    /// This deliberately does not use the broad lazy loaders: a workbook can
    /// contain unrelated malformed or opaque deferred parts which must remain
    /// byte-for-byte pass-through when copying a different sheet.
    fn hydrate_owned_parts_for_copy(&mut self, sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let sheet_path = self.sheet_part_path(sheet_idx);
        let rels = self
            .worksheet_rels
            .get(&sheet_idx)
            .cloned()
            .unwrap_or_else(crate::workbook_paths::default_relationships);
        let target = |kind: &str| {
            rels.relationships
                .iter()
                .filter(move |rel| rel.rel_type == kind)
                .map(|rel| resolve_relationship_target(&sheet_path, &rel.target))
                .collect::<Vec<_>>()
        };

        // Validate every fallible parse before changing any workbook state.
        let comments = target(rel_types::COMMENTS);
        let tables = target(rel_types::TABLE);
        let threaded = target(sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT);
        let drawings = target(rel_types::DRAWING);
        for (paths, category, parse) in [
            (&comments, AuxCategory::Comments, 0u8),
            (&tables, AuxCategory::Tables, 1),
            (&threaded, AuxCategory::ThreadedComments, 2),
            (&drawings, AuxCategory::Drawings, 3),
        ] {
            for path in paths {
                let Some(bytes) = self.deferred_parts.get_path(category, path) else {
                    continue;
                };
                let xml = std::str::from_utf8(bytes)
                    .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                let valid = match parse {
                    0 => sheetkit_xml::comments::parse_comments_xml(xml).is_ok(),
                    1 => sheetkit_xml::table::parse_table_xml(xml).is_ok(),
                    2 => sheetkit_xml::threaded_comment::parse_threaded_comments_xml(xml).is_ok(),
                    _ => DrawingIndex::scan(path, bytes).is_ok(),
                };
                if !valid {
                    super::io::check_element_budget()?;
                    return Err(Error::XmlDeserialize(format!(
                        "cannot hydrate copied sheet part '{path}'"
                    )));
                }
            }
        }
        let mut drawing_rels = Vec::new();
        for drawing in &drawings {
            let path = relationship_part_path(drawing);
            if let Some(bytes) = self
                .deferred_parts
                .get_path(AuxCategory::DrawingRels, &path)
            {
                let xml = std::str::from_utf8(bytes)
                    .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                let parsed = super::io::xml_from_str::<Relationships>(xml)
                    .map_err(|error| Error::XmlDeserialize(format!("{path}: {error}")))?;
                drawing_rels.push((drawing.clone(), path, parsed));
            }
        }

        for path in comments {
            if let Some(bytes) = self
                .deferred_parts
                .remove_path(AuxCategory::Comments, &path)
            {
                self.sheet_comments[sheet_idx] =
                    Some(super::io::parse_comments_part(&path, &bytes)?);
            }
        }
        for path in tables {
            if let Some(bytes) = self.deferred_parts.remove_path(AuxCategory::Tables, &path) {
                let xml = std::str::from_utf8(&bytes)
                    .map_err(|error| Error::XmlParse(error.to_string()))?;
                self.tables.push((
                    path,
                    sheetkit_xml::table::parse_table_xml(xml)
                        .map_err(|error| Error::XmlDeserialize(error.to_string()))?,
                    sheet_idx,
                ));
            }
        }
        for path in threaded {
            if let Some(bytes) = self
                .deferred_parts
                .remove_path(AuxCategory::ThreadedComments, &path)
            {
                let xml = std::str::from_utf8(&bytes)
                    .map_err(|error| Error::XmlParse(error.to_string()))?;
                self.sheet_threaded_comments[sheet_idx] = Some(
                    sheetkit_xml::threaded_comment::parse_threaded_comments_xml(xml)
                        .map_err(|error| Error::XmlDeserialize(error.to_string()))?,
                );
            }
        }
        // Eager loading reads the drawing but not the controls in it.
        self.load_note_vml(sheet_idx);
        if let (Some(vml), true) = (
            &self.sheet_vml[sheet_idx],
            self.sheet_form_controls[sheet_idx].is_empty(),
        ) {
            self.sheet_form_controls[sheet_idx] =
                crate::control::parse_form_control_configs(&String::from_utf8_lossy(vml));
        }
        for drawing_path in drawings {
            if let Some(bytes) = self
                .deferred_parts
                .remove_path(AuxCategory::Drawings, &drawing_path)
            {
                let drawing = DrawingDoc::parse(&drawing_path, &bytes)?;
                let idx = self.drawings.len();
                self.drawings.push((drawing_path.clone(), drawing));
                self.worksheet_drawings.insert(sheet_idx, idx);
            }
        }
        for (drawing_path, rels_path, rels) in drawing_rels {
            if let Some(bytes) = self
                .deferred_parts
                .remove_path(AuxCategory::DrawingRels, &rels_path)
            {
                self.remember_raw_graph_part(rels_path, bytes);
                if let Some(idx) = self
                    .drawings
                    .iter()
                    .position(|(path, _)| path == &drawing_path)
                {
                    self.drawing_rels.insert(idx, rels.clone());
                    for relationship in &rels.relationships {
                        let path = resolve_relationship_target(&drawing_path, &relationship.target);
                        if relationship.rel_type == rel_types::IMAGE {
                            if let Some(bytes) =
                                self.deferred_parts.remove_path(AuxCategory::Images, &path)
                            {
                                self.images.push((path, bytes));
                            }
                        } else if is_chart_relationship(&relationship.rel_type) {
                            if let Some(bytes) =
                                self.deferred_parts.remove_path(AuxCategory::Charts, &path)
                            {
                                self.raw_charts.push((path, bytes));
                            }
                        }
                    }
                }
            }
        }
        super::io::check_element_budget()?;
        Ok(())
    }

    /// Remove a drawing that no sheet shows any more, together with every part
    /// that only the drawing used.
    pub(super) fn remove_unreferenced_drawing(&mut self, drawing_idx: usize) {
        let is_used = self
            .worksheet_drawings
            .values()
            .any(|existing_idx| *existing_idx == drawing_idx);
        if is_used || drawing_idx >= self.drawings.len() {
            return;
        }
        let (drawing_path, _) = self.drawings.remove(drawing_idx);
        let relationships = self.drawing_rels.remove(&drawing_idx);
        self.remove_graph_part(&relationship_part_path(&drawing_path));
        self.remove_content_type_override(&drawing_path);
        self.drawing_rels = self
            .drawing_rels
            .drain()
            .map(|(idx, rels)| {
                if idx > drawing_idx {
                    (idx - 1, rels)
                } else {
                    (idx, rels)
                }
            })
            .collect();
        for existing_idx in self.worksheet_drawings.values_mut() {
            if *existing_idx > drawing_idx {
                *existing_idx -= 1;
            }
        }
        self.part_numbers.clear();
        let targets = relationships
            .iter()
            .flat_map(|rels| &rels.relationships)
            .filter_map(|relationship| internal_target(&drawing_path, relationship))
            .collect();
        self.remove_unreferenced_parts(targets);
    }

    /// Remove the parts among `candidates` that no model holds and no
    /// relationship of the package names any more, each with its own
    /// relationships, and then every part that only those named: the style,
    /// colors and embedded data of a chart, for example, or the image in the
    /// drawing of a header. For a part that a model holds, this removes its
    /// relationships.
    ///
    /// Keeps all of them when a relationship part cannot be read, because it
    /// may name one of them.
    pub(super) fn remove_unreferenced_parts(&mut self, candidates: Vec<String>) {
        if candidates.is_empty() {
            return;
        }
        if let Some(uses) = self.relationship_uses() {
            self.remove_unused_parts(candidates, HashSet::new(), uses);
        }
    }

    /// Remove the relationships of the part at `path`, which a model held and an
    /// edit removed, and every part that only they named. A part that gets the
    /// path later would inherit them.
    pub(super) fn remove_relationships_of(&mut self, path: &str) {
        let rels_path = relationship_part_path(path);
        if self.stored_part(&rels_path).is_none() {
            return;
        }
        if let Some(mut uses) = self.relationship_uses() {
            let targets = uses.release(&rels_path);
            self.remove_unused_parts(targets, HashSet::from([rels_path]), uses);
        }
    }

    /// Remove the parts in `removed`, and those in `pending` without a use in
    /// `uses` with everything that only they name.
    fn remove_unused_parts(
        &mut self,
        mut pending: Vec<String>,
        mut removed: HashSet<String>,
        mut uses: RelationshipUses,
    ) {
        while let Some(path) = pending.pop() {
            if uses.counts.get(&path).is_some_and(|count| *count > 0) {
                continue;
            }
            let rels_path = relationship_part_path(&path);
            pending.extend(uses.release(&rels_path));
            removed.insert(rels_path);
            removed.insert(path);
        }
        if removed.is_empty() {
            return;
        }
        self.images.retain(|(path, _)| !removed.contains(path));
        self.charts.retain(|(path, _)| !removed.contains(path));
        self.raw_charts.retain(|(path, _)| !removed.contains(path));
        self.raw_graph_parts
            .retain(|path, _| !removed.contains(path));
        self.dirty_graph_parts
            .retain(|path| !removed.contains(path));
        self.unknown_parts
            .retain(|(path, _)| !removed.contains(path));
        self.deferred_parts.remove_all(&removed);
        self.content_types
            .overrides
            .retain(|entry| !removed.contains(entry.part_name.trim_start_matches('/')));
        self.part_numbers.clear();
    }

    /// Count the uses of every part; `None` when a relationship part cannot be
    /// read.
    fn relationship_uses(&self) -> Option<RelationshipUses> {
        let _scope = self.aux_parse_scope();
        let targets = |owner: &str, rels: &Relationships| -> Vec<String> {
            rels.relationships
                .iter()
                .filter_map(|relationship| internal_target(owner, relationship))
                .collect()
        };
        let mut uses: HashMap<String, usize> = HashMap::new();
        let mut count = |paths: Vec<String>| {
            for path in paths {
                *uses.entry(path).or_default() += 1;
            }
        };
        count(targets("", &self.package_rels));
        count(targets("xl/workbook.xml", &self.workbook_rels));
        for (sheet_idx, rels) in &self.worksheet_rels {
            count(targets(&self.sheet_part_path(*sheet_idx), rels));
        }
        let mut typed_parts = HashSet::new();
        for (drawing_idx, rels) in &self.drawing_rels {
            if let Some((path, _)) = self.drawings.get(*drawing_idx) {
                typed_parts.insert(relationship_part_path(path));
                count(targets(path, rels));
            }
        }

        let unknown = self.unknown_parts.iter();
        let raw_parts = unknown
            .map(|(path, bytes)| (path.as_str(), bytes.as_slice()))
            .chain(self.deferred_parts.remaining_parts())
            .chain(
                self.raw_graph_parts
                    .iter()
                    .map(|(path, bytes)| (path.as_str(), bytes.as_slice())),
            )
            .filter(|(path, _)| path.ends_with(".rels") && !typed_parts.contains(*path));
        let mut raw_targets = HashMap::new();
        for (path, bytes) in raw_parts {
            let rels = io::deserialize_xml_bytes::<Relationships>(bytes).ok()?;
            let named = targets(&rels_path_to_owner(path), &rels);
            count(named.clone());
            raw_targets.insert(path.to_string(), named);
        }
        Some(RelationshipUses {
            counts: uses,
            raw_targets,
        })
    }

    /// Remove the content type that names the part at `path`.
    pub(super) fn remove_content_type_override(&mut self, path: &str) {
        self.content_types.overrides.retain(|entry| {
            !entry
                .part_name
                .trim_start_matches('/')
                .eq_ignore_ascii_case(path)
        });
    }

    /// Debug assertion that all per-sheet parallel vectors have the same
    /// length as `worksheets`. Catching desync early prevents silent data
    /// corruption from mismatched indices.
    fn assert_parallel_vecs_in_sync(&self) {
        let n = self.worksheets.len();
        debug_assert_eq!(self.sheet_paths.len(), n, "sheet_paths desync");
        debug_assert_eq!(self.sheet_kinds.len(), n, "sheet_kinds desync");
        debug_assert_eq!(self.sheet_comments.len(), n, "sheet_comments desync");
        debug_assert_eq!(self.sheet_sparklines.len(), n, "sheet_sparklines desync");
        debug_assert_eq!(
            self.sheet_sparklines_hydrated.len(),
            n,
            "sheet_sparklines_hydrated desync"
        );
        debug_assert_eq!(self.sheet_vml.len(), n, "sheet_vml desync");
        debug_assert_eq!(self.raw_sheet_xml.len(), n, "raw_sheet_xml desync");
        debug_assert_eq!(self.sheet_dirty.len(), n, "sheet_dirty desync");
        debug_assert_eq!(self.sheet_included.len(), n, "sheet_included desync");
        debug_assert_eq!(
            self.sheet_materialized.len(),
            n,
            "sheet_materialized desync"
        );
        debug_assert_eq!(
            self.sheet_package_backed.len(),
            n,
            "sheet_package_backed desync"
        );
        debug_assert_eq!(
            self.sheet_threaded_comments.len(),
            n,
            "sheet_threaded_comments desync"
        );
        debug_assert_eq!(
            self.sheet_form_controls.len(),
            n,
            "sheet_form_controls desync"
        );
        debug_assert_eq!(
            self.sheet_controls_dirty.len(),
            n,
            "sheet_controls_dirty desync"
        );
    }

    /// Rename a sheet.
    ///
    /// Everything that names the sheet gets the new name: formulas, defined
    /// names, validations, conditional formats, links, sparklines, tables,
    /// charts, form controls and the sources of pivot tables. Text in string
    /// literals and references to other workbooks stay as they are.
    ///
    /// An error changes nothing. Returns [`Error::StreamedSheetMutation`] when
    /// streamed rows name the sheet, because such rows cannot be changed. In a
    /// workbook opened with `sheet_rows`, each sheet that names the renamed one
    /// is loaded with all of its rows, which later reads then see.
    pub fn set_sheet_name(&mut self, old_name: &str, new_name: &str) -> Result<()> {
        let idx = crate::sheet::check_rename(&self.worksheets, old_name, new_name)?;
        if old_name == new_name {
            return Ok(());
        }
        let mut edit = SheetNameEdit::Rename {
            old: self.worksheets[idx].0.clone(),
            new: new_name.to_string(),
        };
        self.check_sheet_names(&mut edit, None)?;
        self.apply_sheet_names(&mut edit, None)?;
        self.rename_pivot_sources(&mut edit);
        self.rename_pivot_charts(idx, new_name);
        crate::sheet::rename_sheet(
            &mut self.workbook_xml,
            &mut self.worksheets,
            old_name,
            new_name,
        )?;
        self.rebuild_sheet_index();
        Ok(())
    }

    /// Copy a worksheet, returning the 0-based index of the new copy.
    ///
    /// The copy gets the names whose scope is the source sheet, such as its print
    /// area, with their references to the source changed to the copy, and its tab
    /// is not selected.
    ///
    /// Everything that the drawing, notes and tables of the sheet show is copied
    /// too: charts with their styles, drawn shapes and embedded data, pictures and
    /// queries. Linked files stay linked.
    ///
    /// An error changes nothing. Returns [`Error::InvalidArgument`] for a chart,
    /// dialog or macro sheet, for a sheet with content that cannot be copied, such
    /// as a pivot table, a slicer or a header picture, and when a part that a
    /// drawing, chart or note of the sheet uses is missing in the file.
    pub fn copy_sheet(&mut self, source: &str, target: &str) -> Result<usize> {
        let _scope = self.aux_parse_scope();
        let src_idx = self.sheet_index(source)?;
        crate::sheet::validate_sheet_name(target)?;
        let mut names = self.worksheets.iter().map(|(name, _)| name);
        if names.any(|name| crate::sheet::sheet_names_equal(name, target)) {
            return Err(Error::SheetAlreadyExists {
                name: target.to_string(),
            });
        }
        // Resolve only this sheet's owned deferred closure. This keeps lazy
        // siblings untouched while making the normal copy validation below
        // operate on complete source state.
        self.hydrate_owned_parts_for_copy(src_idx)?;
        self.hydrate_sparklines_for_sheet(src_idx);
        self.ensure_hydrated(src_idx)?;

        self.validate_sheet_copy(src_idx)?;
        let occupied_paths = self.occupied_part_paths();
        let copy = self.clone_sheet_parts(src_idx, target, occupied_paths)?;
        self.commit_sheet_copy(src_idx, target, copy)
    }

    /// Check that every relationship of the sheet at `src_idx` can be copied and
    /// names a loaded part of the right type.
    fn validate_sheet_copy(&self, src_idx: usize) -> Result<()> {
        let no_relationships = default_relationships();
        let relationships = self.worksheet_rels.get(&src_idx);
        let relationships = relationships.unwrap_or(&no_relationships);
        validate_worksheet_relationship_ids(self.worksheet_ref_by_index(src_idx)?, relationships)?;

        for relationship in &relationships.relationships {
            let supported = [
                rel_types::HYPERLINK,
                rel_types::DRAWING,
                rel_types::COMMENTS,
                rel_types::VML_DRAWING,
                rel_types::CONTROL_PROPERTIES,
                rel_types::TABLE,
                rel_types::PRINTER_SETTINGS,
                sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT,
            ];
            if !supported.contains(&relationship.rel_type.as_str()) {
                return Err(Error::InvalidArgument(format!(
                    "cannot copy unsupported worksheet relationship type '{}'",
                    relationship.rel_type
                )));
            }
            if relationship.rel_type == rel_types::HYPERLINK
                && relationship.target_mode.as_deref() != Some("External")
            {
                return Err(Error::InvalidArgument(
                    "worksheet hyperlink relationships must be external".into(),
                ));
            }
        }

        let sheet_path = self.sheet_part_path(src_idx);
        let targets = |rel_type: &str| -> Vec<String> {
            let relationships = relationships.relationships.iter();
            relationships
                .filter(|relationship| relationship.rel_type == rel_type)
                .map(|relationship| resolve_relationship_target(&sheet_path, &relationship.target))
                .collect()
        };
        // Removing the last note or thread or a table of a sheet leaves the
        // relationship to its part until a save. The package has the part, but no
        // store of the workbook does.
        let is_removed = |path: &str| {
            let source = self.package_source.as_ref();
            self.stored_part(path).is_none() && source.is_some_and(|source| source.has_part(path))
        };
        let current_targets = |rel_type: &str, has_model: bool| -> Vec<String> {
            let mut paths = targets(rel_type);
            paths.retain(|path| has_model || !is_removed(path));
            paths
        };
        let is_only_part = |paths: &[String], content_type: &str, is_loaded: bool| match paths {
            [] => true,
            [path] => is_loaded && self.has_content_type(path, content_type),
            _ => false,
        };
        let is_unknown_part =
            |path: &String| self.unknown_parts.iter().any(|(name, _)| name == path);

        let has_notes = self.sheet_comments[src_idx].is_some();
        let has_threads = self.sheet_threaded_comments[src_idx].is_some();
        let controls = &self.sheet_form_controls[src_idx];
        let has_vml = has_notes || self.sheet_vml[src_idx].is_some() || !controls.is_empty();
        let vml = current_targets(rel_types::VML_DRAWING, has_vml);
        let vml_is_resolved = match vml.as_slice() {
            [] => true,
            [path] => {
                has_vml
                    && (self.stored_part(path).is_some()
                        || self.declared_content_type(path).is_some()
                        || self.has_content_type(path, mime_types::VML_DRAWING))
            }
            _ => false,
        };
        let control_parts = targets(rel_types::CONTROL_PROPERTIES);
        let controls_are_resolved = control_parts.iter().all(|path| {
            is_unknown_part(path) && self.has_content_type(path, mime_types::CONTROL_PROPERTIES)
        });
        let source_tables: Vec<&String> = self
            .tables
            .iter()
            .filter(|(_, _, sheet_idx)| *sheet_idx == src_idx)
            .map(|(path, _, _)| path)
            .collect();
        let tables_are_resolved = targets(rel_types::TABLE).iter().all(|path| {
            if source_tables.contains(&path) {
                self.has_content_type(path, mime_types::TABLE)
            } else {
                is_removed(path)
            }
        });
        let drawing = self
            .worksheet_drawings
            .get(&src_idx)
            .and_then(|drawing_idx| self.drawings.get(*drawing_idx));
        let drawing_is_loaded =
            targets(rel_types::DRAWING).first() == drawing.map(|(path, _)| path);

        for (is_resolved, relationship) in [
            (
                is_only_part(
                    &current_targets(rel_types::COMMENTS, has_notes),
                    mime_types::COMMENTS,
                    has_notes,
                ),
                "comments relationship is",
            ),
            (vml_is_resolved, "VML relationship is"),
            (controls_are_resolved, "form-control relationships are"),
            (tables_are_resolved, "table relationship is"),
            (
                is_only_part(
                    &current_targets(
                        sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT,
                        has_threads,
                    ),
                    sheetkit_xml::threaded_comment::THREADED_COMMENTS_CONTENT_TYPE,
                    has_threads,
                ),
                "threaded-comment relationship is",
            ),
            (
                is_only_part(
                    &targets(rel_types::DRAWING),
                    mime_types::DRAWING,
                    drawing_is_loaded,
                ),
                "drawing relationship is",
            ),
            (
                targets(rel_types::PRINTER_SETTINGS)
                    .iter()
                    .all(is_unknown_part),
                "printer settings relationship is",
            ),
        ] {
            if !is_resolved {
                return Err(Error::InvalidArgument(format!(
                    "worksheet {relationship} unresolved"
                )));
            }
        }
        Ok(())
    }

    /// Whether the package declares `content_type` for the part at `path`, by its
    /// name or, as Excel does for VML, by its extension.
    fn has_content_type(&self, path: &str, content_type: &str) -> bool {
        let overrides = self.content_types.overrides.iter();
        let mut declared = overrides
            .filter(|entry| {
                let name = entry.part_name.trim_start_matches('/');
                name.eq_ignore_ascii_case(path)
            })
            .peekable();
        if declared.peek().is_some() {
            return declared.any(|entry| entry.content_type == content_type);
        }
        let extension = path.rsplit_once('.').map_or("", |(_, extension)| extension);
        self.content_types.defaults.iter().any(|entry| {
            entry.extension.eq_ignore_ascii_case(extension) && entry.content_type == content_type
        })
    }

    /// Clone what belongs to the sheet at `src_idx` under free part names for a
    /// copy named `target`. Notes and threads are cloned by
    /// [`Self::commit_sheet_copy`], which cannot fail on them.
    fn clone_sheet_parts(
        &self,
        src_idx: usize,
        target: &str,
        occupied_paths: HashSet<String>,
    ) -> Result<SheetCopy> {
        let mut parts = PartCopies::new(occupied_paths);
        let mut streamed = self
            .streamed_sheets
            .get(&src_idx)
            .map(crate::stream::StreamedSheetData::try_clone)
            .transpose()?;
        if let Some(streamed) = &mut streamed {
            for window in 0..self.window_tabs().len() {
                select_streamed_tab(&mut streamed.sheet_views_xml, window, false);
            }
        }

        let sheet_path = self.sheet_part_path(src_idx);
        let mut relationships = self
            .worksheet_rels
            .get(&src_idx)
            .cloned()
            .unwrap_or_else(default_relationships);
        let mut worksheet = self.worksheet_ref_by_index(src_idx)?.clone();
        let vml = self.copied_vml(src_idx, &mut worksheet)?;
        let mut part_paths = HashMap::new();
        if let Some((id, path)) = self.copy_note_vml(src_idx, vml.as_deref(), &mut parts)? {
            part_paths.insert(id, path);
        }
        relationships.relationships.retain(|relationship| {
            part_paths.contains_key(&relationship.id)
                || [
                    rel_types::HYPERLINK,
                    rel_types::DRAWING,
                    rel_types::PRINTER_SETTINGS,
                    rel_types::CONTROL_PROPERTIES,
                ]
                .contains(&relationship.rel_type.as_str())
        });
        let drawing = self.clone_sheet_drawing(src_idx, &mut parts)?;
        for relationship in &relationships.relationships {
            let path = match relationship.rel_type.as_str() {
                rel_types::DRAWING => drawing.as_ref().map(|drawing| drawing.path.clone()),
                kind @ (rel_types::PRINTER_SETTINGS | rel_types::CONTROL_PROPERTIES) => {
                    let source = resolve_relationship_target(&sheet_path, &relationship.target);
                    self.copy_part(&mut parts, &source, kind)?
                }
                _ => None,
            };
            part_paths.extend(path.map(|path| (relationship.id.clone(), path)));
        }

        drop_unresolved_references(&mut worksheet, &relationships);
        let views = worksheet.sheet_views.iter_mut();
        for view in views.flat_map(|views| &mut views.sheet_views) {
            view.tab_selected = None;
        }

        let edit = SheetNameEdit::Copy {
            old: self.worksheets[src_idx].0.clone(),
            new: target.to_string(),
        };
        let names = self.workbook_xml.defined_names.iter();
        let local_names = names
            .flat_map(|names| &names.defined_names)
            .filter(|name| name.local_sheet_id == Some(src_idx as u32))
            .map(|name| DefinedName {
                value: edit
                    .apply(&name.value)
                    .unwrap_or_else(|| name.value.clone()),
                ..name.clone()
            })
            .collect();

        Ok(SheetCopy {
            worksheet,
            streamed,
            vml,
            relationships,
            part_paths,
            drawing,
            tables: self.clone_sheet_tables(src_idx, &mut parts)?,
            parts,
            local_names,
        })
    }

    /// Copy the relationships that `vml`, the drawing for a copy of the sheet at
    /// `src_idx`, uses, such as the one to the picture in the background of a note.
    /// Returns the ID of the relationship to the drawing and the new path of the
    /// drawing.
    ///
    /// Without such relationships this returns `None`, and a save gives the drawing of
    /// the copy a name.
    fn copy_note_vml(
        &self,
        src_idx: usize,
        vml: Option<&[u8]>,
        parts: &mut PartCopies,
    ) -> Result<Option<(String, String)>> {
        let Some(vml) = vml else {
            return Ok(None);
        };
        let Some(source) = self.note_vml_path(src_idx) else {
            return Ok(None);
        };
        let sheet_path = self.sheet_part_path(src_idx);
        let relationships = self.worksheet_rels.get(&src_idx).into_iter();
        let id = relationships
            .flat_map(|relationships| &relationships.relationships)
            .find(|relationship| {
                relationship.rel_type == rel_types::VML_DRAWING
                    && resolve_relationship_target(&sheet_path, &relationship.target) == source
            })
            .map(|relationship| relationship.id.clone());
        let path = parts.allocate(&source, "xl/drawings/vmlDrawing", ".vml");
        let is_copied = self.copy_relationships_of(parts, &source, &path, Some(vml))?;
        Ok(id.filter(|_| is_copied).map(|id| (id, path)))
    }

    /// The drawing of the notes and controls for a copy of the sheet at `src_idx`,
    /// whose worksheet is `copy`.
    ///
    /// The shapes keep everything but their numbers. A sheet with controls gets
    /// numbers that no drawing of the workbook uses, in `copy` too. Returns
    /// [`Error::InvalidArgument`] when this is impossible, because the drawing
    /// cannot be read or the numbers run out.
    fn copied_vml(&self, src_idx: usize, copy: &mut WorksheetXml) -> Result<Option<Vec<u8>>> {
        use crate::vml::{first_shape_block, with_moved_shape_ids, SHAPES_PER_BLOCK};

        let Some(vml) = self.sheet_vml[src_idx].as_deref() else {
            return Ok(None);
        };
        let relationships = self.worksheet_rels.get(&src_idx).into_iter();
        let has_controls = relationships
            .flat_map(|relationships| &relationships.relationships)
            .any(|relationship| relationship.rel_type == rel_types::CONTROL_PROPERTIES)
            || !crate::control::form_control_shape_ids(vml).is_empty();
        if !has_controls {
            return Ok(Some(vml.to_vec()));
        }

        let unread = self
            .unknown_parts
            .iter()
            .map(|(path, part)| (path.as_str(), part.as_slice()));
        let unread = unread
            .chain(self.deferred_parts.remaining_parts())
            .filter(|(path, _)| {
                let extension = path.rsplit_once('.').map_or("", |(_, extension)| extension);
                extension.eq_ignore_ascii_case("vml")
            })
            .map(|(_, part)| part);
        let next = unread
            .map(crate::control::next_vml_shape_id)
            .chain(self.sheet_vml.next_shape_id())
            .max();
        let text = String::from_utf8_lossy(vml);
        let moved = next.and_then(|next| {
            let block = u32::try_from(next).ok()?.div_ceil(SHAPES_PER_BLOCK);
            let blocks = block - first_shape_block(&text).unwrap_or(block).min(block);
            let moved = with_moved_shape_ids(&text, blocks)?;
            let last = crate::control::next_vml_shape_id(moved.as_bytes());
            let distance = blocks * SHAPES_PER_BLOCK;
            (last <= crate::control::MAX_CONTROL_SHAPE_ID && move_shape_ids(copy, distance))
                .then_some(moved)
        });
        let moved = moved.ok_or_else(|| {
            Error::InvalidArgument("worksheet form controls cannot get new shape IDs".into())
        })?;
        Ok(Some(moved.into_bytes()))
    }

    /// Clone the drawing of the sheet at `src_idx` and copy what it shows to
    /// `parts`. `None` for a sheet without a drawing.
    fn clone_sheet_drawing(
        &self,
        src_idx: usize,
        parts: &mut PartCopies,
    ) -> Result<Option<DrawingCopy>> {
        let Some(drawing_idx) = self.worksheet_drawings.get(&src_idx) else {
            return Ok(None);
        };
        let (source_path, source_drawing) = self
            .drawings
            .get(*drawing_idx)
            .ok_or_else(|| Error::InvalidArgument("worksheet drawing part is missing".into()))?;
        let path = parts.allocate(source_path, "xl/drawings/drawing", ".xml");
        // A drawing that only holds shapes has no relationships.
        let mut relationships = self
            .drawing_rels
            .get(drawing_idx)
            .cloned()
            .unwrap_or_else(default_relationships);
        validate_drawing_relationship_ids(source_drawing, &relationships)?;
        for relationship in &mut relationships.relationships {
            // Linked files and hyperlinks name nothing in the package.
            if is_external(relationship) || relationship.rel_type == rel_types::HYPERLINK {
                continue;
            }
            let source = resolve_relationship_target(source_path, &relationship.target);
            let copied = self.copy_part(parts, &source, &relationship.rel_type)?;
            let copied = copied.ok_or_else(|| {
                Error::InvalidArgument(format!("drawing target '{source}' is missing"))
            })?;
            relationship.target = relative_relationship_target(&path, &copied);
        }
        Ok(Some(DrawingCopy {
            path,
            drawing: source_drawing.clone(),
            relationships,
        }))
    }

    /// Clone the tables of the sheet at `src_idx` under free IDs and names, and
    /// copy what they name to `parts`.
    fn clone_sheet_tables(
        &self,
        src_idx: usize,
        parts: &mut PartCopies,
    ) -> Result<Vec<(String, sheetkit_xml::table::TableXml)>> {
        let mut table_ids = self.tables.iter().map(|(_, table, _)| table.id);
        let mut last_id = table_ids.by_ref().max().unwrap_or(0);
        let mut cloned = Vec::new();
        let mut taken_names = self.taken_table_names();
        let tables = self.tables.iter();
        for (source_path, source, _) in tables.filter(|(_, _, sheet_idx)| *sheet_idx == src_idx) {
            let path = parts.allocate(source_path, "xl/tables/table", ".xml");
            // The query that fills the table.
            self.copy_relationships_of(parts, source_path, &path, None)?;
            let mut table = source.clone();
            last_id = last_id
                .checked_add(1)
                .ok_or_else(|| Error::InvalidArgument("table ID allocation overflow".into()))?;
            table.id = last_id;
            let base_name = format!("{}_Copy", table.name);
            let mut name = base_name.clone();
            let mut suffix = 2usize;
            while taken_names.contains(&crate::defined_names::name_conflict_key(&name)) {
                name = format!("{base_name}{suffix}");
                suffix += 1;
            }
            crate::table::validate_table_name("table name", &name)?;
            taken_names.insert(crate::defined_names::name_conflict_key(&name));
            table.name = name.clone();
            table.display_name = name;
            cloned.push((path, table));
        }
        Ok(cloned)
    }

    /// Add `copy`, made from the sheet at `src_idx`, as the sheet `target`. Only
    /// the new entry in the sheet list can fail, and it comes first.
    fn commit_sheet_copy(
        &mut self,
        src_idx: usize,
        target: &str,
        mut copy: SheetCopy,
    ) -> Result<usize> {
        let idx = crate::sheet::add_sheet_with_occupied_paths(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            target,
            copy.worksheet,
            std::mem::take(&mut copy.parts.occupied),
        )?;
        self.append_sheet_path();
        self.sheet_sparklines
            .push(self.sheet_sparklines[src_idx].clone());
        self.sheet_sparklines_hydrated.push(true);
        self.sheet_vml.push(copy.vml);
        self.raw_sheet_xml.push(None);
        self.sheet_dirty.push(true);
        self.sheet_included.push(true);
        self.sheet_materialized.push(true);
        self.sheet_package_backed.push(false);
        let mut occupied_thread_ids: HashSet<String> = self
            .sheet_threaded_comments
            .iter()
            .flatten()
            .flat_map(|threaded| threaded.comments.iter().map(|comment| comment.id.clone()))
            .collect();
        let mut notes = self.sheet_comments[src_idx].clone();
        let threads = self.sheet_threaded_comments[src_idx]
            .as_ref()
            .map(|threads| {
                let (threads, new_ids) =
                    clone_threaded_comments_with_new_ids(threads, &mut occupied_thread_ids);
                if let Some(notes) = &mut notes {
                    crate::threaded_comment::rename_threads_in_notes(notes, &new_ids);
                }
                threads
            });
        self.sheet_comments.push(notes);
        self.sheet_threaded_comments.push(threads);
        self.sheet_form_controls
            .push(self.sheet_form_controls[src_idx].clone());
        self.sheet_controls_dirty.push(true);
        if let Some(streamed) = copy.streamed {
            self.streamed_sheets.insert(idx, streamed);
        }

        let mut relationships = copy.relationships;
        let sheet_path = self.sheet_part_path(idx);
        for relationship in &mut relationships.relationships {
            if let Some(path) = copy.part_paths.get(&relationship.id) {
                relationship.target = relative_relationship_target(&sheet_path, path);
            }
        }
        if !relationships.relationships.is_empty() {
            self.worksheet_rels.insert(idx, relationships);
        }
        if let Some(drawing) = copy.drawing {
            self.commit_drawing_copy(idx, drawing);
        }
        self.commit_part_copies(copy.parts);
        for (path, table) in copy.tables {
            self.tables.push((path, table, idx));
        }
        if !copy.local_names.is_empty() {
            let names = self.workbook_xml.defined_names.get_or_insert_with(|| {
                sheetkit_xml::workbook::DefinedNames {
                    defined_names: Vec::new(),
                }
            });
            let copied = copy.local_names.into_iter();
            names.defined_names.extend(copied.map(|name| DefinedName {
                local_sheet_id: Some(idx as u32),
                ..name
            }));
        }
        self.rebuild_sheet_index();
        Ok(idx)
    }

    /// Add the cloned drawing of the new sheet at `idx`.
    fn commit_drawing_copy(&mut self, idx: usize, copy: DrawingCopy) {
        let drawing_idx = self.drawings.len();
        self.content_types.overrides.push(ContentTypeOverride {
            part_name: format!("/{}", copy.path),
            content_type: mime_types::DRAWING.to_string(),
        });
        self.drawings.push((copy.path, copy.drawing));
        self.worksheet_drawings.insert(idx, drawing_idx);
        if !copy.relationships.relationships.is_empty() {
            self.drawing_rels.insert(drawing_idx, copy.relationships);
            self.mark_drawing_relationships_dirty(drawing_idx);
        }
    }

    /// Get a sheet's 0-based index by name. Returns `None` if not found.
    pub fn get_sheet_index(&self, name: &str) -> Option<usize> {
        crate::sheet::find_sheet_index(&self.worksheets, name)
    }

    /// Create a [`StreamWriter`](crate::stream::StreamWriter) for a new sheet.
    ///
    /// The sheet will be added to the workbook when the StreamWriter is applied
    /// via [`apply_stream_writer`](Self::apply_stream_writer).
    /// The writer uses the workbook's stream limits
    /// ([`default_stream_limits`](Self::default_stream_limits)).
    pub fn new_stream_writer(&self, sheet_name: &str) -> Result<crate::stream::StreamWriter> {
        self.new_stream_writer_with_limits(sheet_name, self.default_stream_limits())
    }

    /// Create a [`StreamWriter`](crate::stream::StreamWriter) with explicit
    /// row, cell, XML, and output limits, validated for the workbook's trust
    /// level.
    pub fn new_stream_writer_with_limits(
        &self,
        sheet_name: &str,
        limits: crate::save::StreamLimits,
    ) -> Result<crate::stream::StreamWriter> {
        let limits = limits.validate_for(self.trust())?;
        crate::sheet::validate_sheet_name(sheet_name)?;
        let mut names = self.worksheets.iter().map(|(name, _)| name);
        if names.any(|name| crate::sheet::sheet_names_equal(name, sheet_name)) {
            return Err(Error::SheetAlreadyExists {
                name: sheet_name.to_string(),
            });
        }
        let writer = crate::stream::StreamWriter::try_new_validated(sheet_name, limits)?;
        Ok(writer
            .with_formula_limits(self.default_formula_limits())
            .with_date_system(self.date_system()))
    }

    /// Apply a completed [`StreamWriter`](crate::stream::StreamWriter) to the
    /// workbook, adding it as a new sheet.
    ///
    /// The streamed row data stays on disk (in a temp file) and is written
    /// directly to the ZIP archive during save, keeping memory usage constant
    /// regardless of the number of rows.
    ///
    /// **Note:** Cell values in streamed sheets cannot be read back via
    /// [`get_cell_value`](Self::get_cell_value) before saving. Save the
    /// workbook and reopen it to read the data.
    ///
    /// Style IDs written through the writer (cell, row, and column styles)
    /// may be registered with [`add_style`](Self::add_style) before or after
    /// this call. Every save checks them and returns
    /// [`Error::StyleNotFound`] with the largest missing ID, before any
    /// output is created, while one is still missing from the stylesheet.
    ///
    /// Returns the 0-based index of the new sheet.
    pub fn apply_stream_writer(&mut self, writer: crate::stream::StreamWriter) -> Result<usize> {
        let (sheet_name, streamed_data) = writer.into_streamed_data()?;

        // Add an empty WorksheetXml placeholder for sheet management
        // (sheet names, indices, metadata). The actual data lives in the
        // temp file and is streamed to the ZIP during save.
        let occupied_paths = self.occupied_part_paths();
        let idx = crate::sheet::add_sheet_with_occupied_paths(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            &sheet_name,
            WorksheetXml::default(),
            occupied_paths,
        )?;
        self.append_empty_sheet_state();

        // Store the streamed data for use during save.
        self.streamed_sheets.insert(idx, streamed_data);

        self.rebuild_sheet_index();
        Ok(idx)
    }

    /// Remove the path and kind of a deleted sheet and reindex the per-sheet
    /// maps.
    pub(crate) fn reindex_sheet_maps_after_delete(&mut self, removed_idx: usize) {
        self.sheet_paths.remove(removed_idx);
        self.sheet_kinds.remove(removed_idx);
        *self.worksheet_rels = self
            .worksheet_rels
            .iter()
            .filter_map(|(idx, rels)| {
                if *idx == removed_idx {
                    None
                } else if *idx > removed_idx {
                    Some((idx - 1, rels.clone()))
                } else {
                    Some((*idx, rels.clone()))
                }
            })
            .collect();

        self.worksheet_drawings = self
            .worksheet_drawings
            .iter()
            .filter_map(|(idx, drawing_idx)| {
                if *idx == removed_idx {
                    None
                } else if *idx > removed_idx {
                    Some((idx - 1, *drawing_idx))
                } else {
                    Some((*idx, *drawing_idx))
                }
            })
            .collect();
    }

    /// Conflict keys of the names already used by tables (name and display name),
    /// including deferred table parts, and by defined names. These share one
    /// case-insensitive namespace.
    fn taken_table_names(&self) -> std::collections::HashSet<String> {
        use crate::defined_names::name_conflict_key;
        let mut taken = std::collections::HashSet::new();
        for (_, table, _) in &self.tables {
            taken.insert(name_conflict_key(&table.name));
            taken.insert(name_conflict_key(&table.display_name));
        }
        if let Some(entries) = self
            .deferred_parts
            .entries(crate::workbook::aux::AuxCategory::Tables)
        {
            for (_, bytes) in entries {
                if let Ok(table) =
                    sheetkit_xml::table::parse_table_xml(&String::from_utf8_lossy(bytes))
                {
                    taken.insert(name_conflict_key(&table.name));
                    taken.insert(name_conflict_key(&table.display_name));
                }
            }
        }
        for defined in crate::defined_names::get_all_defined_names(&self.workbook_xml) {
            taken.insert(name_conflict_key(&defined.name));
        }
        taken
    }

    /// Ensure a drawing exists for the given sheet index, creating one if needed.
    /// Returns the drawing index, or the hydration error when the worksheet
    /// cannot be parsed; in that case the workbook is left unchanged.
    pub(crate) fn ensure_drawing_for_sheet(&mut self, sheet_idx: usize) -> Result<usize> {
        if let Some(&idx) = self.worksheet_drawings.get(&sheet_idx) {
            return Ok(idx);
        }

        // A lazily opened worksheet may fail to parse. Hydrate before any
        // state changes so the error leaves the workbook unchanged.
        self.ensure_hydrated(sheet_idx)?;

        let idx = self.drawings.len();
        let drawing_path = self.allocate_graph_part_path("xl/drawings/drawing", ".xml");
        self.drawings
            .push((drawing_path.clone(), DrawingDoc::empty()));
        self.worksheet_drawings.insert(sheet_idx, idx);

        // Add drawing reference to the worksheet.
        let ws_rid = self.next_worksheet_rid(sheet_idx);
        self.mark_sheet_dirty(sheet_idx);
        self.worksheets[sheet_idx].1.get_mut().unwrap().drawing = Some(DrawingRef {
            r_id: ws_rid.clone(),
        });

        // Add worksheet->drawing relationship.
        let drawing_rel_target = crate::workbook_paths::relative_relationship_target(
            &self.sheet_part_path(sheet_idx),
            &drawing_path,
        );
        let ws_rels = self
            .worksheet_rels
            .entry(sheet_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        ws_rels.relationships.push(Relationship {
            id: ws_rid,
            rel_type: rel_types::DRAWING.to_string(),
            target: drawing_rel_target,
            target_mode: None,
        });

        // Add content type for the drawing.
        self.content_types.overrides.push(ContentTypeOverride {
            part_name: format!("/{drawing_path}"),
            content_type: mime_types::DRAWING.to_string(),
        });

        Ok(idx)
    }

    /// Every package path in use, plus the ASCII-lowercased form of each so
    /// that allocators can skip case variants of used part names. A name that
    /// only has a relationship part is in use too: a new part under it would
    /// inherit the relationships.
    pub(crate) fn occupied_part_paths(&self) -> std::collections::HashSet<String> {
        let mut paths: std::collections::HashSet<String> = self
            .content_types
            .overrides
            .iter()
            .map(|entry| entry.part_name.trim_start_matches('/').to_string())
            .collect();
        paths.extend((0..self.worksheets.len()).map(|idx| self.sheet_part_path(idx)));
        // Among them the note drawings, which have no content type of their own.
        for (sheet_idx, rels) in &self.worksheet_rels {
            let sheet_path = self.sheet_part_path(*sheet_idx);
            let rels = rels.relationships.iter();
            paths.extend(rels.filter_map(|rel| internal_target(&sheet_path, rel)));
        }
        paths.extend(self.charts.iter().map(|(path, _)| path.clone()));
        paths.extend(self.raw_charts.iter().map(|(path, _)| path.clone()));
        paths.extend(self.drawings.iter().map(|(path, _)| path.clone()));
        paths.extend(self.raw_graph_parts.keys().cloned());
        paths.extend(self.images.iter().map(|(path, _)| path.clone()));
        paths.extend(self.tables.iter().map(|(path, _, _)| path.clone()));
        paths.extend(self.pivot_tables.iter().map(|(path, _)| path.clone()));
        paths.extend(self.pivot_cache_defs.iter().map(|(path, _)| path.clone()));
        paths.extend(
            self.pivot_cache_records
                .iter()
                .map(|(path, _)| path.clone()),
        );
        paths.extend(self.slicer_defs.iter().map(|(path, _)| path.clone()));
        paths.extend(self.slicer_caches.iter().map(|(path, _)| path.clone()));
        paths.extend(self.unknown_parts.iter().map(|(path, _)| path.clone()));
        paths.extend(
            self.deferred_parts
                .remaining_parts()
                .map(|(path, _)| path.to_string()),
        );
        let owners: Vec<String> = paths
            .iter()
            .filter(|path| path.ends_with(".rels"))
            .map(|path| rels_path_to_owner(path))
            .collect();
        paths.extend(owners);
        let folded: Vec<String> = paths
            .iter()
            .filter(|path| path.bytes().any(|byte| byte.is_ascii_uppercase()))
            .map(|path| path.to_ascii_lowercase())
            .collect();
        paths.extend(folded);
        paths
    }

    pub(crate) fn next_available_part_path(&self, prefix: &str, suffix: &str) -> String {
        let occupied = self.occupied_part_paths();
        let number = PartNumbers::collect(&occupied, prefix, suffix).take();
        format!("{prefix}{number}{suffix}")
    }

    /// Take the first free path `{prefix}{number}{suffix}` for a new drawing,
    /// chart or image.
    ///
    /// The numbers in use are collected once per prefix and suffix, so that n
    /// additions cost O(n). A path is never handed out twice. Code that adds or
    /// removes such a part in another way must clear `part_numbers`.
    pub(super) fn allocate_graph_part_path(&mut self, prefix: &str, suffix: &str) -> String {
        let key = (prefix.to_string(), suffix.to_string());
        if !self.part_numbers.contains_key(&key) {
            let numbers = PartNumbers::collect(&self.occupied_part_paths(), prefix, suffix);
            self.part_numbers.insert(key.clone(), numbers);
        }
        let numbers = self.part_numbers.entry(key).or_default();
        format!("{prefix}{}{suffix}", numbers.take())
    }

    /// Generate the next relationship ID for a worksheet's rels.
    pub(crate) fn next_worksheet_rid(&self, sheet_idx: usize) -> String {
        let existing = self
            .worksheet_rels
            .get(&sheet_idx)
            .map(|r| r.relationships.as_slice())
            .unwrap_or(&[]);
        crate::sheet::next_rid(existing)
    }

    /// Generate the next relationship ID for a drawing's rels.
    pub(crate) fn next_drawing_rid(&self, drawing_idx: usize) -> String {
        let existing = self
            .drawing_rels
            .get(&drawing_idx)
            .map(|r| r.relationships.as_slice())
            .unwrap_or(&[]);
        // The usual answer, found without collecting the IDs in use.
        let candidate = format!("rId{}", existing.len() + 1);
        if existing.iter().all(|r| r.id != candidate) {
            return candidate;
        }
        crate::sheet::next_rid(existing)
    }
}
