//! Notes, their VML drawings, form controls, threaded comments and persons.

use std::borrow::Cow;

use super::plan::{
    internal_target, push_relationship, ClaimedPath, ControlLinks, PartBody, PartOrder, SavePlan,
    XmlModel,
};
use super::worksheet_emit::{
    parse_worksheet_control_entries, parse_worksheet_control_entries_reader,
};
use super::*;
use crate::control::{is_control_relationship, relationship_id};
use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};

/// Highest VML shape ID that Excel accepts for a form control.
const MAX_CONTROL_SHAPE_ID: usize = 67_098_623;

/// Notes, VML and form controls of a sheet whose parts SheetKit holds in
/// memory and therefore writes itself.
pub(super) struct SheetNotes<'a> {
    index: usize,
    comments: Option<&'a Comments>,
    vml: Option<Cow<'a, [u8]>>,
    /// The controls that a save adds; `None` while the controls are unchanged.
    controls: Option<Vec<NewControl<'a>>>,
}

/// A form control that has no `<control>` element and no properties part yet.
struct NewControl<'a> {
    shape_id: usize,
    name: String,
    config: &'a crate::control::FormControlConfig,
}

/// A part that keeps the path and the relationship it has in the source.
struct StoredLink {
    path: ClaimedPath,
    /// ID of the relationship that names the path.
    id: String,
}

/// The stored links of one sheet; `None` for a part that is not written or
/// needs a new path.
struct NoteLinks {
    comments: Option<StoredLink>,
    vml: Option<StoredLink>,
}

/// How a save links a sheet to its part of one type.
#[derive(Clone, Copy)]
enum WrittenLink<'a> {
    /// The save writes no such part itself.
    None,
    /// Through the source relationship with this ID.
    Stored(&'a str),
    /// Through a new relationship.
    New,
}

impl Workbook {
    /// Collect the sheets whose notes, VML or controls this save writes.
    pub(super) fn survey_sheet_notes(&self) -> Result<Vec<SheetNotes<'_>>> {
        let mut surveyed = Vec::new();
        for index in 0..self.worksheets.len() {
            let comments = self.sheet_comments.get(index).and_then(Option::as_ref);
            let source_vml = self.sheet_vml.get(index).and_then(Option::as_deref);
            let controls_dirty = self
                .sheet_controls_dirty
                .get(index)
                .copied()
                .unwrap_or(false);
            if comments.is_none() && source_vml.is_none() && !controls_dirty {
                continue;
            }

            let mut vml = source_vml.map(Cow::Borrowed);
            // On a clean sheet the drawing of the source is right, and so is
            // one that no operation on the notes has loaded.
            let is_dirty = self.sheet_dirty.get(index).copied().unwrap_or(true);
            if let Some(comments) = comments {
                if is_dirty && (vml.is_some() || !self.has_unloaded_note_vml(index, comments)) {
                    vml = Some(vml_with_notes(vml, comments));
                }
            }
            let controls = if controls_dirty {
                let stored =
                    source_vml.map_or(0, |vml| crate::control::form_control_shape_ids(vml).len());
                Some(self.draw_new_controls(index, &mut vml, stored)?)
            } else {
                None
            };
            surveyed.push(SheetNotes {
                index,
                comments,
                vml,
                controls,
            });
        }
        Ok(surveyed)
    }

    /// Plan the comments, VML and control parts of the surveyed sheets and
    /// synchronize the worksheet relationships.
    ///
    /// Paths come from relationship targets of the file, so one is reused only
    /// while no other part owns it. A part that keeps its path also keeps its
    /// relationship, so that a clean worksheet can stay as it is. All sheets
    /// claim their stored paths before any sheet gets a new one.
    pub(super) fn plan_comments_vml<'a>(
        &'a self,
        plan: &mut SavePlan<'a>,
        surveyed: Vec<SheetNotes<'a>>,
    ) -> Result<()> {
        let preserved = self.preserved_part_paths();
        let mut stored = Vec::with_capacity(surveyed.len());
        for sheet in &surveyed {
            let mut claim = |is_written: bool, rel_type: &str| {
                if !is_written {
                    return Ok(None);
                }
                self.claim_stored_link(plan, sheet.index, rel_type, &preserved)
            };
            stored.push(NoteLinks {
                comments: claim(sheet.comments.is_some(), rel_types::COMMENTS)?,
                vml: claim(sheet.vml.is_some(), rel_types::VML_DRAWING)?,
            });
        }

        let mut planned = surveyed.iter().zip(&stored).peekable();
        for index in 0..self.worksheets.len() {
            let sheet = planned.next_if(|(sheet, _)| sheet.index == index);
            let link = |part: fn(&NoteLinks) -> &Option<StoredLink>, is_written: bool| {
                let id = sheet.and_then(|(_, links)| part(links).as_ref());
                match id {
                    Some(link) => WrittenLink::Stored(&link.id),
                    None if is_written => WrittenLink::New,
                    None => WrittenLink::None,
                }
            };
            let comments = link(
                |links| &links.comments,
                sheet.is_some_and(|(sheet, _)| sheet.comments.is_some()),
            );
            let vml = link(
                |links| &links.vml,
                sheet.is_some_and(|(sheet, _)| sheet.vml.is_some()),
            );
            self.drop_stale_links(plan, index, rel_types::COMMENTS, comments, &preserved);
            if self.drop_stale_links(plan, index, rel_types::VML_DRAWING, vml, &preserved) {
                plan.sheet_links[index].legacy_drawing = Some(None);
            }
        }

        for (sheet, links) in surveyed.into_iter().zip(stored) {
            self.plan_sheet_notes(plan, sheet, links)?;
        }
        Ok(())
    }

    fn plan_sheet_notes<'a>(
        &'a self,
        plan: &mut SavePlan<'a>,
        sheet: SheetNotes<'a>,
        stored: NoteLinks,
    ) -> Result<()> {
        let index = sheet.index;
        let sheet_path = self.sheet_part_path(index);
        if let Some(comments) = sheet.comments {
            let path = match stored.comments {
                Some(link) => link.path,
                None => {
                    let path = plan.claim_numbered("xl/comments", ".xml")?;
                    let target = relative_relationship_target(&sheet_path, path.as_str());
                    push_relationship(plan.sheet_rels_mut(index), rel_types::COMMENTS, target);
                    path
                }
            };
            let body = match comments.unchanged_source() {
                Some(source) => PartBody::XmlBytes(source.as_bytes().into()),
                None => PartBody::Xml(XmlModel::Comments(comments)),
            };
            plan.add(path, PartOrder::Comments, Some(mime_types::COMMENTS), body);
        }

        if let Some(controls) = sheet.controls {
            // A copied sheet has the elements of controls that it does not own.
            let kept = plan.worksheet_rels.get(&index).into_iter();
            let kept = kept
                .flat_map(|relationships| &relationships.relationships)
                .filter(|relationship| is_control_relationship(&relationship.rel_type))
                .map(|relationship| relationship.id.clone())
                .collect();
            let mut added = Vec::with_capacity(controls.len());
            for control in controls {
                let path = plan.claim_numbered("xl/ctrlProps/ctrlProp", ".xml")?;
                let target = relative_relationship_target(&sheet_path, path.as_str());
                let id = push_relationship(
                    plan.sheet_rels_mut(index),
                    rel_types::CONTROL_PROPERTIES,
                    target,
                );
                let xml = crate::control::build_control_property_xml(control.config);
                plan.add(
                    path,
                    PartOrder::Comments,
                    Some(mime_types::CONTROL_PROPERTIES),
                    PartBody::XmlBytes(xml.into_bytes().into()),
                );
                added.push((control.shape_id, id, control.name));
            }
            plan.sheet_links[index].controls = Some(ControlLinks { kept, added });
        }

        if let Some(vml) = sheet.vml {
            let is_dirty = self.sheet_dirty.get(index).copied().unwrap_or(true);
            let path = match stored.vml {
                Some(link) => {
                    if is_dirty {
                        plan.sheet_links[index].legacy_drawing = Some(Some(link.id));
                    }
                    link.path
                }
                None => {
                    let path = plan.claim_numbered("xl/drawings/vmlDrawing", ".vml")?;
                    let target = relative_relationship_target(&sheet_path, path.as_str());
                    let relationships = plan.sheet_rels_mut(index);
                    let id = push_relationship(relationships, rel_types::VML_DRAWING, target);
                    plan.sheet_links[index].legacy_drawing = Some(Some(id));
                    path
                }
            };
            plan.add(
                path,
                PartOrder::Comments,
                Some(mime_types::VML_DRAWING),
                PartBody::XmlBytes(vml),
            );
            let defaults = &mut plan.content_types.defaults;
            if !defaults.iter().any(|entry| entry.extension == "vml") {
                defaults.push(ContentTypeDefault {
                    extension: "vml".to_string(),
                    content_type: mime_types::VML_DRAWING.to_string(),
                });
            }
        }
        Ok(())
    }

    /// Claim the first path that a source relationship of `rel_type` names and
    /// that no other part owns, neither one of `plan` nor one of the
    /// `preserved` source parts. This is the path a loaded part was read from,
    /// because loading takes a part out of the preserved ones.
    fn claim_stored_link(
        &self,
        plan: &mut SavePlan<'_>,
        index: usize,
        rel_type: &str,
        preserved: &HashSet<String>,
    ) -> Result<Option<StoredLink>> {
        let sheet_path = self.sheet_part_path(index);
        let stored = self
            .worksheet_rels
            .get(&index)
            .into_iter()
            .flat_map(|relationships| &relationships.relationships)
            .filter(|relationship| relationship.rel_type == rel_type)
            .find_map(|relationship| {
                let path = internal_target(&sheet_path, relationship)?;
                let is_free =
                    plan.is_reusable(&path) && !preserved.contains(&path.to_ascii_lowercase());
                is_free.then(|| (path, relationship.id.clone()))
            });
        let Some((path, id)) = stored else {
            return Ok(None);
        };
        let path = plan.claim(path)?;
        Ok(Some(StoredLink { path, id }))
    }

    /// Paths, in ASCII lower case, of the source parts that this workbook keeps
    /// without having loaded them. A save writes their original bytes.
    pub(super) fn preserved_part_paths(&self) -> HashSet<String> {
        let unknown = self.unknown_parts.iter().map(|(path, _)| path.as_str());
        let deferred = self.deferred_parts.remaining_parts().map(|(path, _)| path);
        unknown
            .chain(deferred)
            .map(str::to_ascii_lowercase)
            .collect()
    }

    /// Whether a source part that has not been loaded draws the notes of the
    /// sheet. An edit of the notes loads the part first, except a structural
    /// edit when the part is an unknown one; changed notes then need a new
    /// drawing.
    fn has_unloaded_note_vml(&self, index: usize, comments: &Comments) -> bool {
        self.note_vml_path(index).is_some_and(|path| {
            self.deferred_parts
                .get_path(crate::workbook::aux::AuxCategory::Vml, &path)
                .is_some()
                || (comments.unchanged_source().is_some()
                    && self.unknown_parts.iter().any(|(stored, _)| *stored == path))
        })
    }

    /// Drop the `rel_type` relationships of a sheet whose target this save does
    /// not write. When it writes the sheet's part of this type, the
    /// relationship in `link` stays, and of the others those to `preserved`
    /// parts, such as the drawing of a header image. Without such a part, a
    /// clean sheet keeps all relationships, because its XML may refer to them.
    /// Returns whether any was dropped.
    fn drop_stale_links(
        &self,
        plan: &mut SavePlan<'_>,
        index: usize,
        rel_type: &str,
        link: WrittenLink<'_>,
        preserved: &HashSet<String>,
    ) -> bool {
        let Some(mut relationships) = plan.worksheet_rels.remove(&index) else {
            return false;
        };
        let is_dirty = self.sheet_dirty.get(index).copied().unwrap_or(true);
        let sheet_path = self.sheet_part_path(index);
        let before = relationships.relationships.len();
        relationships.relationships.retain(|relationship| {
            if relationship.rel_type != rel_type {
                return true;
            }
            let Some(target) = internal_target(&sheet_path, relationship) else {
                return true;
            };
            match link {
                WrittenLink::None => !is_dirty || !plan.lacks(&target),
                WrittenLink::Stored(id) if relationship.id == id => true,
                WrittenLink::Stored(_) | WrittenLink::New => is_preserved(plan, preserved, &target),
            }
        });
        let dropped = relationships.relationships.len() != before;
        plan.worksheet_rels.insert(index, relationships);
        dropped
    }

    /// `(shapeId, r:id, name)` of every `control` element of the worksheet, form
    /// controls and others.
    pub(in crate::workbook) fn control_entries(
        &self,
        index: usize,
    ) -> Result<Vec<(usize, String, String)>> {
        if let Some(worksheet) = self.loaded_worksheet(index) {
            let typed = worksheet.controls.iter();
            let mut entries: Vec<_> = typed
                .flat_map(|controls| &controls.controls)
                .map(|control| {
                    let name = control.name.clone().unwrap_or_default();
                    (control.shape_id as usize, control.r_id.clone(), name)
                })
                .collect();
            for child in &worksheet.opaque {
                collect_control_entries(&child.fragment, &mut entries);
            }
            return Ok(entries);
        }
        let retained = self
            .raw_sheet_xml
            .get(index)
            .and_then(Option::as_deref)
            .and_then(|raw| std::str::from_utf8(raw).ok());
        if let Some(xml) = retained {
            return parse_worksheet_control_entries(xml);
        }
        match self.spool_source_sheet(index)? {
            Some(spool) => parse_worksheet_control_entries_reader(std::io::BufReader::new(spool)),
            None => Ok(Vec::new()),
        }
    }

    /// Add the shapes of new controls to `vml` and list these controls. The
    /// first `stored` controls of the sheet are in its drawing already.
    fn draw_new_controls<'a>(
        &'a self,
        index: usize,
        vml: &mut Option<Cow<'a, [u8]>>,
        stored: usize,
    ) -> Result<Vec<NewControl<'a>>> {
        let controls = self
            .sheet_form_controls
            .get(index)
            .map(Vec::as_slice)
            .unwrap_or_default();
        if controls.is_empty() {
            return Ok(Vec::new());
        }
        let new_controls = controls.get(stored..).ok_or_else(|| {
            Error::InvalidArgument("cannot safely preserve existing form controls".to_string())
        })?;
        if new_controls.is_empty() {
            return Ok(Vec::new());
        }
        let start_id = vml
            .as_deref()
            .map(crate::control::next_vml_shape_id)
            .unwrap_or(1025);
        let last_shape_id = start_id
            .checked_add(new_controls.len() - 1)
            .ok_or_else(|| Error::InvalidArgument("form control shape ID overflow".to_string()))?;
        if last_shape_id > MAX_CONTROL_SHAPE_ID {
            return Err(Error::InvalidArgument(
                "form control shape IDs exceed Excel's supported range".to_string(),
            ));
        }
        let merged = match vml.as_deref() {
            Some(existing) => crate::control::merge_vml_controls(existing, new_controls, start_id),
            None => crate::control::build_form_control_vml(new_controls, 1025).into_bytes(),
        };
        *vml = Some(merged.into());

        let entries = self.control_entries(index)?;
        let mut names: HashSet<String> = entries.into_iter().map(|(_, _, name)| name).collect();
        let mut number = stored;
        Ok(new_controls
            .iter()
            .enumerate()
            .map(|(offset, config)| {
                let object_type = config.control_type.object_type();
                let name = loop {
                    number += 1;
                    let name = format!("{object_type} {number}");
                    if names.insert(name.clone()) {
                        break name;
                    }
                };
                NewControl {
                    shape_id: start_id + offset,
                    name,
                    config,
                }
            })
            .collect())
    }

    /// Plan the loaded threaded comments and the person list. The list is written
    /// when it names someone, even without a thread, or when there is a thread. A
    /// person list that was not read stays as it is. A part that was
    /// read from the source keeps its path and its relationship. Relationships
    /// to parts that are neither written nor still preserved are dropped.
    pub(super) fn plan_threaded_comments<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        use sheetkit_xml::threaded_comment::{
            PERSON_LIST_CONTENT_TYPE, REL_TYPE_PERSON, REL_TYPE_THREADED_COMMENT,
            THREADED_COMMENTS_CONTENT_TYPE,
        };

        let preserved = self.preserved_part_paths();
        let threads = |index: usize| self.sheet_threaded_comments.get(index)?.as_ref();
        let mut stored = Vec::with_capacity(self.worksheets.len());
        for index in 0..self.worksheets.len() {
            stored.push(match threads(index) {
                Some(_) => {
                    self.claim_stored_link(plan, index, REL_TYPE_THREADED_COMMENT, &preserved)?
                }
                None => None,
            });
        }
        for (index, stored) in stored.into_iter().enumerate() {
            let sheet_path = self.sheet_part_path(index);
            if let Some(mut relationships) = plan.worksheet_rels.remove(&index) {
                relationships.relationships.retain(|relationship| {
                    relationship.rel_type != REL_TYPE_THREADED_COMMENT
                        || stored
                            .as_ref()
                            .is_some_and(|link| link.id == relationship.id)
                        || internal_target(&sheet_path, relationship)
                            .is_none_or(|target| is_preserved(plan, &preserved, &target))
                });
                plan.worksheet_rels.insert(index, relationships);
            }
            let Some(threads) = threads(index) else {
                continue;
            };
            let path = match stored {
                Some(link) => link.path,
                None => {
                    let path = (index + 1..)
                        .map(|number| format!("xl/threadedComments/threadedComment{number}.xml"))
                        .find(|path| {
                            !plan.claims(path) && !preserved.contains(&path.to_ascii_lowercase())
                        })
                        .ok_or_else(|| {
                            Error::Internal("no free threaded comment path".to_string())
                        })?;
                    let target = relative_relationship_target(&sheet_path, &path);
                    let relationships = plan.sheet_rels_mut(index);
                    push_relationship(relationships, REL_TYPE_THREADED_COMMENT, target);
                    plan.claim(path)?
                }
            };
            plan.add(
                path,
                PartOrder::Comments,
                Some(THREADED_COMMENTS_CONTENT_TYPE),
                PartBody::Xml(XmlModel::ThreadedComments(threads)),
            );
        }

        const WORKBOOK_PATH: &str = "xl/workbook.xml";
        const DEFAULT_PATH: &str = "xl/persons/person.xml";
        let has_unread_persons = self.deferred_person_list().is_some()
            || plan.workbook_rels.relationships.iter().any(|relationship| {
                relationship.rel_type == REL_TYPE_PERSON
                    && internal_target(WORKBOOK_PATH, relationship)
                        .is_some_and(|path| preserved.contains(&path.to_ascii_lowercase()))
            });
        let writes_persons = !has_unread_persons
            && (!self.person_list.persons.is_empty()
                || self.sheet_threaded_comments.iter().any(Option::is_some));
        let stored = plan
            .workbook_rels
            .relationships
            .iter()
            .find_map(|relationship| {
                if !writes_persons || relationship.rel_type != REL_TYPE_PERSON {
                    return None;
                }
                let path = internal_target(WORKBOOK_PATH, relationship)?;
                let is_free = path == DEFAULT_PATH || plan.is_reusable(&path);
                let is_loaded = is_free && !preserved.contains(&path.to_ascii_lowercase());
                is_loaded.then(|| (path, relationship.id.clone()))
            });
        let mut relationships = std::mem::take(&mut plan.workbook_rels.relationships);
        relationships.retain(|relationship| {
            relationship.rel_type != REL_TYPE_PERSON
                || stored
                    .as_ref()
                    .is_some_and(|(_, id)| *id == relationship.id)
                || internal_target(WORKBOOK_PATH, relationship)
                    .is_none_or(|target| is_preserved(plan, &preserved, &target))
        });
        plan.workbook_rels.relationships = relationships;
        if writes_persons {
            let path = match stored {
                Some((path, _)) => path,
                None => {
                    push_relationship(
                        &mut plan.workbook_rels,
                        REL_TYPE_PERSON,
                        relative_relationship_target(WORKBOOK_PATH, DEFAULT_PATH),
                    );
                    DEFAULT_PATH.to_string()
                }
            };
            plan.add_new(
                path,
                PartOrder::Comments,
                Some(PERSON_LIST_CONTENT_TYPE),
                PartBody::Xml(XmlModel::Persons(&self.person_list)),
            )?;
        }
        Ok(())
    }
}

/// Add the `control` elements at or below `element` to `entries`, one for each
/// alternative that the markup offers.
fn collect_control_entries(element: &XmlFragment, entries: &mut Vec<(usize, String, String)>) {
    if element.local_name() == "control" {
        let shape_id = element.attr("shapeId").and_then(|id| id.parse().ok());
        if let (Some(shape_id), Some(id)) = (shape_id, relationship_id(element)) {
            let name = element.attr("name").unwrap_or_default().to_string();
            entries.push((shape_id, id.to_string(), name));
        }
        return;
    }
    for child in &element.children {
        if let XmlFragmentChild::Element(child) = child {
            collect_control_entries(child, entries);
        }
    }
}

/// Whether `target` is one of the `preserved` source parts. A name that may be
/// stored in another form counts as one, because nothing proves it absent.
fn is_preserved(plan: &SavePlan<'_>, preserved: &HashSet<String>, target: &str) -> bool {
    preserved.contains(&target.to_ascii_lowercase())
        || (!plan.claims(target) && !plan.lacks(target))
}

/// VML that shows `comments`. The drawing of unchanged notes stays as it is;
/// after an edit only the shapes of removed and new notes change. VML in which
/// the note shapes cannot be told apart gets a default shape for every note.
fn vml_with_notes<'a>(vml: Option<Cow<'a, [u8]>>, comments: &Comments) -> Cow<'a, [u8]> {
    let cells: Vec<&str> = comments
        .comment_list
        .comments
        .iter()
        .map(|comment| comment.r#ref.as_str())
        .collect();
    let Some(vml) = vml else {
        return crate::vml::build_vml_drawing(&cells).into_bytes().into();
    };
    if comments.unchanged_source().is_some() && crate::vml::has_note_shapes(&vml) {
        return vml;
    }
    let synced = crate::vml::sync_note_shapes(&vml, &crate::vml::cell_positions(&cells));
    if let Some(synced) = synced {
        return synced.into_owned().into();
    }
    match crate::vml::strip_vml_comment_shapes_from_vml(&vml) {
        Some(rest) => {
            let start_id = crate::control::next_vml_shape_id(&rest);
            crate::vml::merge_vml_comments(&rest, &cells, start_id).into()
        }
        None => crate::vml::build_vml_drawing(&cells).into_bytes().into(),
    }
}
