use super::aux::{internal_target, is_external, rels_path_to_owner};
use super::drawing_doc::{DrawingDoc, DrawingIndex};
use super::*;
use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};

mod rows_cols;
mod structural;
#[cfg(test)]
#[allow(clippy::approx_constant)]
mod tests;

/// Which parts the relationships of a package name.
struct RelationshipUses {
    /// Number of relationships that name each part.
    counts: HashMap<String, usize>,
    /// Targets in each relationship part that is kept as bytes, by its path.
    raw_targets: HashMap<String, Vec<String>>,
}

/// Numbers of the parts whose names share a prefix and a suffix.
#[derive(Debug, Default)]
pub(super) struct PartNumbers {
    /// Numbers in use when the names were collected.
    taken: HashSet<usize>,
    /// The number handed out last; every smaller one is in use.
    last: usize,
}

/// The number in `path` when it reads `{prefix}{number}{suffix}`.
fn part_number(path: &str, prefix: &str, suffix: &str) -> Option<usize> {
    let digits = path.strip_prefix(prefix)?.strip_suffix(suffix)?;
    let number: usize = digits.parse().ok()?;
    (number.to_string() == digits).then_some(number)
}

fn next_numbered_part_path(
    prefix: &str,
    suffix: &str,
    existing: &std::collections::HashSet<String>,
) -> String {
    let mut number = 1usize;
    loop {
        let candidate = format!("{prefix}{number}{suffix}");
        // `existing` also holds ASCII-lowercased paths; OPC part names are
        // case-insensitive, so a case variant of a used name is taken too.
        if !existing.contains(&candidate) && !existing.contains(&candidate.to_ascii_lowercase()) {
            return candidate;
        }
        number += 1;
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
/// drawing, tables and controls of the copy with relationships of their own.
fn drop_unresolved_references(worksheet: &mut WorksheetXml, relationships: &Relationships) {
    let known: HashSet<&str> = relationships
        .relationships
        .iter()
        .map(|relationship| relationship.id.as_str())
        .collect();
    let is_resolved = |fragment: &XmlFragment| {
        let mut prefixes = Vec::new();
        collect_relationship_prefixes(fragment, &mut prefixes);
        references_resolve(fragment, &prefixes, &known)
    };
    worksheet.legacy_drawing = None;
    worksheet
        .opaque
        .retain(|child| is_resolved(&child.fragment));
    worksheet.ext_lst.retain(is_resolved);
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

fn clone_threaded_comments_with_new_ids(
    source: &sheetkit_xml::threaded_comment::ThreadedComments,
    occupied_ids: &mut std::collections::HashSet<String>,
) -> sheetkit_xml::threaded_comment::ThreadedComments {
    let mut cloned = source.clone();
    let mut remapped = std::collections::HashMap::new();
    for comment in &mut cloned.comments {
        let new_id = loop {
            let candidate = format!("{{{}}}", uuid::Uuid::new_v4().to_string().to_uppercase());
            if occupied_ids.insert(candidate.clone()) {
                break candidate;
            }
        };
        remapped.insert(comment.id.clone(), new_id.clone());
        comment.id = new_id;
    }
    for comment in &mut cloned.comments {
        if let Some(parent_id) = &mut comment.parent_id {
            if let Some(new_parent_id) = remapped.get(parent_id) {
                *parent_id = new_parent_id.clone();
            }
        }
    }
    cloned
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
    /// Returns [`Error::InvalidArgument`] for a chart, dialog or macro sheet.
    pub fn delete_sheet(&mut self, name: &str) -> Result<()> {
        let idx = self.sheet_index(name)?;
        self.assert_parallel_vecs_in_sync();
        if self.worksheets.len() <= 1 {
            return Err(Error::InvalidSheetName(
                "cannot delete the last sheet in a workbook".into(),
            ));
        }
        if self.worksheet_rels.get(&idx).is_some_and(|rels| {
            rels.relationships.iter().any(|relationship| {
                relationship.rel_type == rel_types::PIVOT_TABLE
                    || relationship.rel_type == rel_types::SLICER
                    || relationship.rel_type == rel_types::SLICER_CACHE
            })
        }) {
            return Err(Error::InvalidArgument(
                "cannot delete a sheet with pivot or slicer relationships safely".into(),
            ));
        }
        self.ensure_drawing_relationships_hydratable(idx)?;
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
        }
        if let Some(book_views) = &mut self.workbook_xml.book_views {
            let last_sheet_idx = self.worksheets.len().saturating_sub(1) as u32;
            for view in &mut book_views.workbook_views {
                let tabs = [&mut view.active_tab, &mut view.first_sheet];
                for tab in tabs.into_iter().flatten() {
                    if *tab > idx as u32 {
                        *tab -= 1;
                    }
                    *tab = (*tab).min(last_sheet_idx);
                }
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
        self.remove_unreferenced_unknown_targets(&deleted_direct_targets);
        self.rebuild_sheet_index();
        Ok(())
    }

    fn remove_unreferenced_unknown_targets(&mut self, deleted_targets: &[String]) {
        if deleted_targets.is_empty() {
            return;
        }
        // Resolve every remaining internal relationship once, then test each
        // deleted target against the set instead of rescanning per target.
        let mut referenced = HashSet::new();
        let mut add_internal_targets = |source_path: &str, rels: &Relationships| {
            for relationship in &rels.relationships {
                if relationship.target_mode.as_deref() != Some("External") {
                    referenced.insert(crate::workbook_paths::resolve_relationship_target(
                        source_path,
                        &relationship.target,
                    ));
                }
            }
        };
        for (sheet_idx, rels) in &self.worksheet_rels {
            add_internal_targets(&self.sheet_part_path(*sheet_idx), rels);
        }
        add_internal_targets("xl/workbook.xml", &self.workbook_rels);
        add_internal_targets("", &self.package_rels);
        for (drawing_idx, rels) in &self.drawing_rels {
            add_internal_targets(&self.drawings[*drawing_idx].0, rels);
        }
        let unreferenced: HashSet<&str> = deleted_targets
            .iter()
            .map(String::as_str)
            .filter(|target| !referenced.contains(*target))
            .collect();
        if unreferenced.is_empty() {
            return;
        }
        self.unknown_parts
            .retain(|(path, _)| !unreferenced.contains(path.as_str()));
        self.content_types.overrides.retain(|entry| {
            !entry
                .part_name
                .strip_prefix('/')
                .is_some_and(|path| unreferenced.contains(path))
        });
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
            super::io::xml_from_str::<sheetkit_xml::threaded_comment::ThreadedComments>(xml).is_ok()
        })?;
        parse_entries(AuxCategory::PersonList, &|xml| {
            super::io::xml_from_str::<sheetkit_xml::threaded_comment::PersonList>(xml).is_ok()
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
                if sheet_idx == deleted_sheet_idx {
                    continue;
                }
                if self.sheet_kind(sheet_idx) == SheetKind::Worksheet
                    && self.note_vml_path(sheet_idx).as_deref() == Some(path.as_str())
                {
                    self.sheet_vml[sheet_idx] = Some(bytes);
                } else {
                    // The drawing of a header image, which no operation edits.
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
        let vml = self.note_vml_path(sheet_idx);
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
                let valid =
                    match parse {
                        0 => sheetkit_xml::comments::parse_comments_xml(xml).is_ok(),
                        1 => sheetkit_xml::table::parse_table_xml(xml).is_ok(),
                        2 => super::io::xml_from_str::<
                            sheetkit_xml::threaded_comment::ThreadedComments,
                        >(xml)
                        .is_ok(),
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
                    super::io::xml_from_str(xml)
                        .map_err(|error| Error::XmlDeserialize(error.to_string()))?,
                );
            }
        }
        if let Some(path) = vml {
            if let Some(bytes) = self.deferred_parts.remove_path(AuxCategory::Vml, &path) {
                let controls =
                    crate::control::parse_form_control_configs(&String::from_utf8_lossy(&bytes));
                self.sheet_vml[sheet_idx] = Some(bytes);
                if self.sheet_form_controls[sheet_idx].is_empty() && !controls.is_empty() {
                    self.sheet_form_controls[sheet_idx] = controls;
                }
            }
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
                        } else if relationship.rel_type == rel_types::CHART {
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

    /// Remove the charts, images and uninterpreted parts among `candidates`
    /// that no relationship of the package names any more, each with its own
    /// relationships, and then every part that only those named: the style,
    /// colors and embedded data of a chart, for example.
    ///
    /// Keeps all of them when a relationship part cannot be read, because it
    /// may name one of them.
    pub(super) fn remove_unreferenced_parts(&mut self, candidates: Vec<String>) {
        if candidates.is_empty() {
            return;
        }
        let Some(mut uses) = self.relationship_uses() else {
            return;
        };
        let mut removed = HashSet::new();
        let mut pending = candidates;
        while let Some(path) = pending.pop() {
            if uses.counts.get(&path).is_some_and(|count| *count > 0) {
                continue;
            }
            let rels_path = relationship_part_path(&path);
            for target in uses.raw_targets.remove(&rels_path).unwrap_or_default() {
                if let Some(count) = uses.counts.get_mut(&target) {
                    *count -= 1;
                }
                pending.push(target);
            }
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
    pub fn set_sheet_name(&mut self, old_name: &str, new_name: &str) -> Result<()> {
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
    /// Returns [`Error::InvalidArgument`] for a chart, dialog or macro sheet.
    pub fn copy_sheet(&mut self, source: &str, target: &str) -> Result<usize> {
        let _scope = self.aux_parse_scope();
        let src_idx = self.sheet_index(source)?;
        crate::sheet::validate_sheet_name(target)?;
        if self.worksheets.iter().any(|(name, _)| name == target) {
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

        let cloned_streamed = self
            .streamed_sheets
            .get(&src_idx)
            .map(crate::stream::StreamedSheetData::try_clone)
            .transpose()?;
        let mut cloned_worksheet = if let Some(worksheet) = self.worksheets[src_idx].1.get() {
            worksheet.clone()
        } else if let Some(raw) = self.raw_sheet_xml[src_idx].as_ref() {
            let xml =
                std::str::from_utf8(raw).map_err(|error| Error::XmlParse(error.to_string()))?;
            super::io::xml_from_str(xml)
                .map_err(|error| Error::XmlDeserialize(error.to_string()))?
        } else {
            WorksheetXml::default()
        };

        let source_rels = self
            .worksheet_rels
            .get(&src_idx)
            .cloned()
            .unwrap_or_else(crate::workbook_paths::default_relationships);
        validate_worksheet_relationship_ids(&cloned_worksheet, &source_rels)?;
        let has_rel_type = |rel_type: &str| {
            source_rels
                .relationships
                .iter()
                .any(|relationship| relationship.rel_type == rel_type)
        };
        let source_has_drawing = has_rel_type(rel_types::DRAWING);
        let source_has_comments = has_rel_type(rel_types::COMMENTS);
        let source_has_vml = has_rel_type(rel_types::VML_DRAWING);
        let source_has_controls = has_rel_type(rel_types::CONTROL_PROPERTIES);
        let source_has_tables = has_rel_type(rel_types::TABLE);
        let source_has_threaded =
            has_rel_type(sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT);
        let occupied_aux_paths = self.occupied_part_paths();
        for relationship in &source_rels.relationships {
            let supported = relationship.rel_type == rel_types::HYPERLINK
                || relationship.rel_type == rel_types::DRAWING
                || relationship.rel_type == rel_types::COMMENTS
                || relationship.rel_type == rel_types::VML_DRAWING
                || relationship.rel_type == rel_types::CONTROL_PROPERTIES
                || relationship.rel_type == rel_types::TABLE
                || relationship.rel_type
                    == sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT;
            if !supported {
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

        let source_sheet_path = self.sheet_part_path(src_idx);
        let managed_rel_count = |rel_type: &str| {
            source_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_type)
                .count()
        };
        let content_type_matches = |path: &str, content_type: &str| {
            self.content_types.overrides.iter().any(|entry| {
                entry.part_name.trim_start_matches('/') == path
                    && entry.content_type == content_type
            })
        };
        if source_has_comments {
            let relationship = source_rels
                .relationships
                .iter()
                .find(|relationship| relationship.rel_type == rel_types::COMMENTS)
                .unwrap();
            let path = crate::workbook_paths::resolve_relationship_target(
                &source_sheet_path,
                &relationship.target,
            );
            if managed_rel_count(rel_types::COMMENTS) != 1
                || self.sheet_comments[src_idx].is_none()
                || !content_type_matches(&path, mime_types::COMMENTS)
            {
                return Err(Error::InvalidArgument(
                    "worksheet comments relationship is unresolved".into(),
                ));
            }
        }
        if source_has_vml {
            let relationship = source_rels
                .relationships
                .iter()
                .find(|relationship| relationship.rel_type == rel_types::VML_DRAWING)
                .unwrap();
            let path = crate::workbook_paths::resolve_relationship_target(
                &source_sheet_path,
                &relationship.target,
            );
            let has_managed_vml = self.sheet_vml[src_idx].is_some()
                || !self.sheet_form_controls[src_idx].is_empty()
                || self.sheet_comments[src_idx].is_some();
            if managed_rel_count(rel_types::VML_DRAWING) != 1
                || !has_managed_vml
                || !occupied_aux_paths.contains(&path)
            {
                return Err(Error::InvalidArgument(
                    "worksheet VML relationship is unresolved".into(),
                ));
            }
        }
        if source_has_controls {
            let control_relationships: Vec<&Relationship> = source_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::CONTROL_PROPERTIES)
                .collect();
            let all_resolved = control_relationships.iter().all(|relationship| {
                let path = crate::workbook_paths::resolve_relationship_target(
                    &source_sheet_path,
                    &relationship.target,
                );
                self.unknown_parts
                    .iter()
                    .any(|(unknown_path, _)| unknown_path == &path)
                    && content_type_matches(&path, mime_types::CONTROL_PROPERTIES)
            });
            if !all_resolved
                || control_relationships.len() != self.sheet_form_controls[src_idx].len()
            {
                return Err(Error::InvalidArgument(
                    "worksheet form-control relationships are unresolved".into(),
                ));
            }
        }
        if source_has_tables {
            let table_relationships: Vec<&Relationship> = source_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::TABLE)
                .collect();
            let source_tables: Vec<&str> = self
                .tables
                .iter()
                .filter(|(_, _, sheet_idx)| *sheet_idx == src_idx)
                .map(|(path, _, _)| path.as_str())
                .collect();
            let all_resolved = table_relationships.iter().all(|relationship| {
                let path = crate::workbook_paths::resolve_relationship_target(
                    &source_sheet_path,
                    &relationship.target,
                );
                source_tables.contains(&path.as_str())
                    && content_type_matches(&path, mime_types::TABLE)
            });
            if !all_resolved || table_relationships.len() != source_tables.len() {
                return Err(Error::InvalidArgument(
                    "worksheet table relationship is unresolved".into(),
                ));
            }
        }
        if source_has_threaded {
            let relationship = source_rels
                .relationships
                .iter()
                .find(|relationship| {
                    relationship.rel_type
                        == sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT
                })
                .unwrap();
            let path = crate::workbook_paths::resolve_relationship_target(
                &source_sheet_path,
                &relationship.target,
            );
            if managed_rel_count(sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT) != 1
                || self.sheet_threaded_comments[src_idx].is_none()
                || !content_type_matches(
                    &path,
                    sheetkit_xml::threaded_comment::THREADED_COMMENTS_CONTENT_TYPE,
                )
            {
                return Err(Error::InvalidArgument(
                    "worksheet threaded-comment relationship is unresolved".into(),
                ));
            }
        }
        if source_has_drawing {
            let drawing_relationships: Vec<&Relationship> = source_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::DRAWING)
                .collect();
            let mapped_drawing_path = self
                .worksheet_drawings
                .get(&src_idx)
                .and_then(|drawing_idx| self.drawings.get(*drawing_idx))
                .map(|(path, _)| path.as_str());
            let resolved_path = drawing_relationships.first().map(|relationship| {
                crate::workbook_paths::resolve_relationship_target(
                    &source_sheet_path,
                    &relationship.target,
                )
            });
            if drawing_relationships.len() != 1
                || resolved_path.as_deref() != mapped_drawing_path
                || !resolved_path
                    .as_deref()
                    .is_some_and(|path| content_type_matches(path, mime_types::DRAWING))
            {
                return Err(Error::InvalidArgument(
                    "worksheet drawing relationship is unresolved".into(),
                ));
            }
        }

        let mut cloned_drawing = None;
        if source_has_drawing {
            let drawing_idx = *self.worksheet_drawings.get(&src_idx).ok_or_else(|| {
                Error::InvalidArgument("worksheet drawing relationship is unresolved".into())
            })?;
            let (source_drawing_path, source_drawing) =
                self.drawings.get(drawing_idx).ok_or_else(|| {
                    Error::InvalidArgument("worksheet drawing part is missing".into())
                })?;
            let new_drawing_path =
                next_numbered_part_path("xl/drawings/drawing", ".xml", &occupied_aux_paths);
            // A drawing that only holds shapes has no relationships.
            let mut new_drawing_rels = self
                .drawing_rels
                .get(&drawing_idx)
                .cloned()
                .unwrap_or_else(default_relationships);
            validate_drawing_relationship_ids(source_drawing, &new_drawing_rels)?;
            let mut cloned_charts = Vec::new();
            let mut cloned_images = Vec::new();
            let mut reserved_chart_paths = occupied_aux_paths.clone();
            let mut reserved_image_paths = occupied_aux_paths.clone();
            for relationship in &mut new_drawing_rels.relationships {
                // Linked files and hyperlinks name nothing in the package.
                if is_external(relationship) || relationship.rel_type == rel_types::HYPERLINK {
                    continue;
                }
                if relationship.rel_type == rel_types::IMAGE {
                    let source_image_path = crate::workbook_paths::resolve_relationship_target(
                        source_drawing_path,
                        &relationship.target,
                    );
                    let (_, image_bytes) = self
                        .images
                        .iter()
                        .find(|(path, _)| *path == source_image_path)
                        .ok_or_else(|| {
                            Error::InvalidArgument(format!(
                                "drawing image target '{source_image_path}' is missing"
                            ))
                        })?;
                    let extension = source_image_path
                        .rsplit_once('.')
                        .map(|(_, extension)| extension)
                        .ok_or_else(|| {
                            Error::InvalidArgument(format!(
                                "drawing image target '{source_image_path}' has no extension"
                            ))
                        })?;
                    let new_image_path = next_numbered_part_path(
                        "xl/media/image",
                        &format!(".{extension}"),
                        &reserved_image_paths,
                    );
                    reserved_image_paths.insert(new_image_path.clone());
                    cloned_images.push((new_image_path.clone(), image_bytes.clone()));
                    relationship.target = crate::workbook_paths::relative_relationship_target(
                        &new_drawing_path,
                        &new_image_path,
                    );
                    continue;
                }
                if relationship.rel_type != rel_types::CHART {
                    return Err(Error::InvalidArgument(format!(
                        "cannot copy unsupported drawing relationship type '{}'",
                        relationship.rel_type
                    )));
                }
                let source_chart_path = crate::workbook_paths::resolve_relationship_target(
                    source_drawing_path,
                    &relationship.target,
                );
                let new_chart_path =
                    next_numbered_part_path("xl/charts/chart", ".xml", &reserved_chart_paths);
                if let Some((_, chart)) = self
                    .charts
                    .iter()
                    .find(|(path, _)| *path == source_chart_path)
                {
                    cloned_charts.push((new_chart_path.clone(), Some(chart.clone()), None));
                } else if let Some((_, raw)) = self
                    .raw_charts
                    .iter()
                    .find(|(path, _)| *path == source_chart_path)
                {
                    cloned_charts.push((new_chart_path.clone(), None, Some(raw.clone())));
                } else {
                    return Err(Error::InvalidArgument(format!(
                        "drawing chart target '{source_chart_path}' is missing"
                    )));
                }
                reserved_chart_paths.insert(new_chart_path.clone());
                relationship.target = crate::workbook_paths::relative_relationship_target(
                    &new_drawing_path,
                    &new_chart_path,
                );
            }
            cloned_drawing = Some((
                new_drawing_path,
                source_drawing.clone(),
                new_drawing_rels,
                cloned_charts,
                cloned_images,
            ));
        }

        let max_table_id = self
            .tables
            .iter()
            .map(|(_, table, _)| table.id)
            .max()
            .unwrap_or(0);
        let mut reserved_table_paths = occupied_aux_paths.clone();
        let mut cloned_tables = Vec::new();
        let mut taken_table_names = self.taken_table_names();
        for (offset, (_, source_table, _)) in self
            .tables
            .iter()
            .filter(|(_, _, sheet_idx)| *sheet_idx == src_idx)
            .enumerate()
        {
            let new_path =
                next_numbered_part_path("xl/tables/table", ".xml", &reserved_table_paths);
            reserved_table_paths.insert(new_path.clone());
            let mut table = source_table.clone();
            let id_increment = u32::try_from(offset)
                .ok()
                .and_then(|offset| offset.checked_add(1))
                .ok_or_else(|| Error::InvalidArgument("table ID allocation overflow".into()))?;
            table.id = max_table_id
                .checked_add(id_increment)
                .ok_or_else(|| Error::InvalidArgument("table ID allocation overflow".into()))?;
            let base_name = format!("{}_Copy", table.name);
            let mut name = base_name.clone();
            let mut suffix = 2usize;
            while taken_table_names.contains(&name.to_lowercase()) {
                name = format!("{base_name}{suffix}");
                suffix += 1;
            }
            crate::table::validate_table_name("table name", &name)?;
            taken_table_names.insert(name.to_lowercase());
            table.name = name.clone();
            table.display_name = name;
            cloned_tables.push((new_path, table));
        }

        let mut copied_rels = source_rels;
        copied_rels.relationships.retain(|relationship| {
            relationship.rel_type == rel_types::HYPERLINK
                || relationship.rel_type == rel_types::DRAWING
        });
        drop_unresolved_references(&mut cloned_worksheet, &copied_rels);

        let idx = crate::sheet::add_sheet_with_occupied_paths(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            target,
            cloned_worksheet,
            occupied_aux_paths,
        )?;
        self.append_sheet_path();
        self.sheet_comments
            .push(self.sheet_comments[src_idx].clone());
        self.sheet_sparklines
            .push(self.sheet_sparklines[src_idx].clone());
        self.sheet_sparklines_hydrated.push(true);
        self.sheet_vml.push(
            self.sheet_vml[src_idx]
                .as_deref()
                .and_then(crate::control::strip_form_control_shapes_from_vml),
        );
        self.raw_sheet_xml.push(None);
        self.sheet_dirty.push(true);
        self.sheet_included.push(true);
        self.sheet_materialized.push(true);
        self.sheet_package_backed.push(false);
        let mut occupied_thread_ids: std::collections::HashSet<String> = self
            .sheet_threaded_comments
            .iter()
            .flatten()
            .flat_map(|threaded| threaded.comments.iter().map(|comment| comment.id.clone()))
            .collect();
        self.sheet_threaded_comments
            .push(
                self.sheet_threaded_comments[src_idx]
                    .as_ref()
                    .map(|threaded| {
                        clone_threaded_comments_with_new_ids(threaded, &mut occupied_thread_ids)
                    }),
            );
        self.sheet_form_controls
            .push(self.sheet_form_controls[src_idx].clone());
        self.sheet_controls_dirty.push(true);
        if let Some(cloned) = cloned_streamed {
            self.streamed_sheets.insert(idx, cloned);
        }

        if let Some((drawing_path, drawing, drawing_rels, cloned_charts, cloned_images)) =
            cloned_drawing
        {
            let drawing_idx = self.drawings.len();
            for relationship in &mut copied_rels.relationships {
                if relationship.rel_type == rel_types::DRAWING {
                    relationship.target = crate::workbook_paths::relative_relationship_target(
                        &self.sheet_part_path(idx),
                        &drawing_path,
                    );
                }
            }
            self.part_numbers.clear();
            self.drawings.push((drawing_path.clone(), drawing));
            self.worksheet_drawings.insert(idx, drawing_idx);
            if !drawing_rels.relationships.is_empty() {
                self.drawing_rels.insert(drawing_idx, drawing_rels);
                self.mark_drawing_relationships_dirty(drawing_idx);
            }
            self.content_types.overrides.push(ContentTypeOverride {
                part_name: format!("/{drawing_path}"),
                content_type: mime_types::DRAWING.to_string(),
            });
            for (path, typed, raw) in cloned_charts {
                self.content_types.overrides.push(ContentTypeOverride {
                    part_name: format!("/{path}"),
                    content_type: mime_types::CHART.to_string(),
                });
                if let Some(chart) = typed {
                    self.mark_graph_part_dirty(&path);
                    self.charts.push((path, chart));
                } else if let Some(bytes) = raw {
                    self.mark_graph_part_dirty(&path);
                    self.raw_charts.push((path, bytes));
                }
            }
            self.images.extend(cloned_images);
        }
        if !copied_rels.relationships.is_empty() {
            self.worksheet_rels.insert(idx, copied_rels);
        }
        for (path, table) in cloned_tables {
            self.tables.push((path, table, idx));
        }
        self.rebuild_sheet_index();
        Ok(idx)
    }

    /// Get a sheet's 0-based index by name. Returns `None` if not found.
    pub fn get_sheet_index(&self, name: &str) -> Option<usize> {
        crate::sheet::find_sheet_index(&self.worksheets, name)
    }

    /// Get the name of the active sheet.
    pub fn get_active_sheet(&self) -> &str {
        let idx = crate::sheet::active_sheet_index(&self.workbook_xml);
        self.worksheets
            .get(idx)
            .map(|(n, _)| n.as_str())
            .or_else(|| self.worksheets.first().map(|(n, _)| n.as_str()))
            .unwrap_or("")
    }

    /// Set the active sheet by name.
    pub fn set_active_sheet(&mut self, name: &str) -> Result<()> {
        let idx = crate::sheet::find_sheet_index(&self.worksheets, name).ok_or_else(|| {
            Error::SheetNotFound {
                name: name.to_string(),
            }
        })?;
        crate::sheet::set_active_sheet_index(&mut self.workbook_xml, idx as u32);
        Ok(())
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
        if self.worksheets.iter().any(|(n, _)| n == sheet_name) {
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
        self.worksheet_rels = self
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

    /// Lowercased names already used by tables (name and display name),
    /// including deferred table parts, and by defined names. These share one
    /// case-insensitive namespace.
    fn taken_table_names(&self) -> std::collections::HashSet<String> {
        let mut taken = std::collections::HashSet::new();
        for (_, table, _) in &self.tables {
            taken.insert(table.name.to_lowercase());
            taken.insert(table.display_name.to_lowercase());
        }
        if let Some(entries) = self
            .deferred_parts
            .entries(crate::workbook::aux::AuxCategory::Tables)
        {
            for (_, bytes) in entries {
                if let Ok(table) =
                    sheetkit_xml::table::parse_table_xml(&String::from_utf8_lossy(bytes))
                {
                    taken.insert(table.name.to_lowercase());
                    taken.insert(table.display_name.to_lowercase());
                }
            }
        }
        for defined in crate::defined_names::get_all_defined_names(&self.workbook_xml) {
            taken.insert(defined.name.to_lowercase());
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
        next_numbered_part_path(prefix, suffix, &occupied)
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
            let taken = self
                .occupied_part_paths()
                .iter()
                .filter_map(|path| part_number(path, prefix, suffix))
                .collect();
            self.part_numbers
                .insert(key.clone(), PartNumbers { taken, last: 0 });
        }
        let numbers = self.part_numbers.entry(key).or_default();
        loop {
            numbers.last += 1;
            if !numbers.taken.contains(&numbers.last) {
                return format!("{prefix}{}{suffix}", numbers.last);
            }
        }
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
