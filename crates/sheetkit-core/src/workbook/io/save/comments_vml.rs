//! Notes, their VML drawings, form controls, threaded comments and persons.

use std::borrow::Cow;

use super::plan::{
    internal_target, push_relationship, ClaimedPath, PartBody, PartOrder, SavePlan, XmlModel,
};
use super::worksheet_emit::{
    parse_worksheet_control_entries, parse_worksheet_control_entries_reader,
};
use super::*;

/// Highest VML shape ID that Excel accepts for a form control.
const MAX_CONTROL_SHAPE_ID: usize = 67_098_623;

/// Notes, VML and form controls of a sheet whose parts SheetKit holds in
/// memory and therefore writes itself.
pub(super) struct SheetNotes<'a> {
    index: usize,
    comments: Option<&'a Comments>,
    vml: Option<Cow<'a, [u8]>>,
    /// Every control of an edited sheet; `None` while the controls are unchanged.
    controls: Option<Vec<ControlEntry<'a>>>,
}

/// One `<control>` of a worksheet.
enum ControlEntry<'a> {
    /// A control of the source; its relationship and properties part stay.
    Kept {
        shape_id: usize,
        id: String,
        name: String,
    },
    New {
        shape_id: usize,
        name: String,
        control: &'a crate::control::FormControlConfig,
    },
}

/// Paths claimed for one sheet; `None` until one is found.
#[derive(Default)]
struct NotePaths {
    comments: Option<ClaimedPath>,
    vml: Option<ClaimedPath>,
}

impl Workbook {
    /// Collect the sheets whose notes, VML or controls this save writes, and
    /// leave out the properties parts of deleted form controls.
    pub(super) fn survey_sheet_notes<'a>(
        &'a self,
        plan: &mut SavePlan<'a>,
    ) -> Result<Vec<SheetNotes<'a>>> {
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
            if let Some(comments) = comments {
                vml = Some(vml_with_notes(vml, comments));
            }
            let controls = if controls_dirty {
                let source_entries = self.source_control_entries(index)?;
                let shape_ids = source_vml
                    .map(crate::control::form_control_shape_ids)
                    .unwrap_or_default();
                self.omit_deleted_controls(plan, index, &source_entries, &shape_ids);
                Some(self.merge_controls(index, &mut vml, source_entries, &shape_ids)?)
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
    /// while no other part owns it. All sheets claim their stored paths before
    /// any sheet gets a new one.
    pub(super) fn plan_comments_vml<'a>(
        &'a self,
        plan: &mut SavePlan<'a>,
        surveyed: Vec<SheetNotes<'a>>,
    ) -> Result<()> {
        let mut paths = Vec::with_capacity(surveyed.len());
        for sheet in &surveyed {
            let mut claimed = NotePaths::default();
            if sheet.comments.is_some() {
                claimed.comments =
                    self.claim_stored_path(plan, sheet.index, rel_types::COMMENTS)?;
            }
            if sheet.vml.is_some() {
                claimed.vml = self.claim_stored_path(plan, sheet.index, rel_types::VML_DRAWING)?;
            }
            paths.push(claimed);
        }

        let mut written = vec![(false, false); self.worksheets.len()];
        for sheet in &surveyed {
            written[sheet.index] = (sheet.comments.is_some(), sheet.vml.is_some());
        }
        for (index, (comments, vml)) in written.into_iter().enumerate() {
            self.drop_replaced_relationships(plan, index, rel_types::COMMENTS, comments);
            if self.drop_replaced_relationships(plan, index, rel_types::VML_DRAWING, vml) {
                plan.sheet_links[index].legacy_drawing = Some(None);
            }
        }

        for (sheet, claimed) in surveyed.into_iter().zip(paths) {
            self.plan_sheet_notes(plan, sheet, claimed)?;
        }
        Ok(())
    }

    fn plan_sheet_notes<'a>(
        &'a self,
        plan: &mut SavePlan<'a>,
        sheet: SheetNotes<'a>,
        claimed: NotePaths,
    ) -> Result<()> {
        let index = sheet.index;
        let sheet_path = self.sheet_part_path(index);
        if let Some(comments) = sheet.comments {
            let path = match claimed.comments {
                Some(path) => path,
                None => plan.claim_numbered("xl/comments", ".xml")?,
            };
            let target = relative_relationship_target(&sheet_path, path.as_str());
            push_relationship(plan.sheet_rels_mut(index), rel_types::COMMENTS, target);
            plan.add(
                path,
                PartOrder::Comments,
                Some(mime_types::COMMENTS),
                PartBody::Xml(XmlModel::Comments(comments)),
            );
        }

        if let Some(controls) = sheet.controls {
            let mut entries = Vec::with_capacity(controls.len());
            for control in controls {
                entries.push(match control {
                    ControlEntry::Kept { shape_id, id, name } => (shape_id, id, name),
                    ControlEntry::New {
                        shape_id,
                        name,
                        control,
                    } => {
                        let path = plan.claim_numbered("xl/ctrlProps/ctrlProp", ".xml")?;
                        let target = relative_relationship_target(&sheet_path, path.as_str());
                        let id = push_relationship(
                            plan.sheet_rels_mut(index),
                            rel_types::CONTROL_PROPERTIES,
                            target,
                        );
                        let xml = crate::control::build_control_property_xml(control);
                        plan.add(
                            path,
                            PartOrder::Comments,
                            Some(mime_types::CONTROL_PROPERTIES),
                            PartBody::XmlBytes(xml.into_bytes().into()),
                        );
                        (shape_id, id, name)
                    }
                });
            }
            plan.sheet_links[index].controls = Some(entries);
        }

        if let Some(vml) = sheet.vml {
            let path = match claimed.vml {
                Some(path) => path,
                None => plan.claim_numbered("xl/drawings/vmlDrawing", ".vml")?,
            };
            let target = relative_relationship_target(&sheet_path, path.as_str());
            let id = push_relationship(plan.sheet_rels_mut(index), rel_types::VML_DRAWING, target);
            plan.sheet_links[index].legacy_drawing = Some(Some(id));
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

    /// Claim the first path that the source relationships of `rel_type` name
    /// and that no other part owns.
    fn claim_stored_path(
        &self,
        plan: &mut SavePlan<'_>,
        index: usize,
        rel_type: &str,
    ) -> Result<Option<ClaimedPath>> {
        let sheet_path = self.sheet_part_path(index);
        let stored = self
            .worksheet_rels
            .get(&index)
            .into_iter()
            .flat_map(|relationships| &relationships.relationships)
            .filter(|relationship| relationship.rel_type == rel_type)
            .map(|relationship| resolve_relationship_target(&sheet_path, &relationship.target))
            .find(|path| plan.is_reusable(path));
        stored.map(|path| plan.claim(path)).transpose()
    }

    /// Drop the `rel_type` relationships of a sheet: all of them when this save
    /// writes the part itself (`replaced`), and otherwise, on an edited sheet,
    /// those whose target it does not write. Relationships to parts that are
    /// still copied from the source stay, and a clean sheet keeps all of them,
    /// because its XML may refer to them. Returns whether any was dropped.
    fn drop_replaced_relationships(
        &self,
        plan: &mut SavePlan<'_>,
        index: usize,
        rel_type: &str,
        replaced: bool,
    ) -> bool {
        let Some(mut relationships) = plan.worksheet_rels.remove(&index) else {
            return false;
        };
        let is_dirty = self.sheet_dirty.get(index).copied().unwrap_or(true);
        let sheet_path = self.sheet_part_path(index);
        let before = relationships.relationships.len();
        relationships.relationships.retain(|relationship| {
            relationship.rel_type != rel_type
                || (!replaced
                    && (!is_dirty
                        || internal_target(&sheet_path, relationship)
                            .is_none_or(|target| !plan.lacks(&target))))
        });
        let dropped = relationships.relationships.len() != before;
        plan.worksheet_rels.insert(index, relationships);
        dropped
    }

    /// The `<control>` entries of the source worksheet.
    fn source_control_entries(&self, index: usize) -> Result<Vec<(usize, String, String)>> {
        let retained = self
            .raw_sheet_xml
            .get(index)
            .and_then(Option::as_deref)
            .and_then(|raw| std::str::from_utf8(raw).ok());
        if let Some(xml) = retained {
            return parse_worksheet_control_entries(xml);
        }
        if !self
            .sheet_package_backed
            .get(index)
            .copied()
            .unwrap_or(false)
        {
            return Ok(Vec::new());
        }
        let source = self
            .package_source
            .as_ref()
            .ok_or_else(|| Error::Internal("package-backed sheet has no source".to_string()))?;
        let spool = source.spool_xml_part(&self.sheet_part_path(index), &self.limits.open)?;
        parse_worksheet_control_entries_reader(std::io::BufReader::new(spool))
    }

    /// Remove the relationships of source controls whose shape is gone and
    /// leave their properties parts out.
    fn omit_deleted_controls(
        &self,
        plan: &mut SavePlan<'_>,
        index: usize,
        source_entries: &[(usize, String, String)],
        shape_ids: &[usize],
    ) {
        let deleted: HashSet<&str> = source_entries
            .iter()
            .filter(|(shape_id, _, _)| !shape_ids.contains(shape_id))
            .map(|(_, id, _)| id.as_str())
            .collect();
        let Some(mut relationships) = plan.worksheet_rels.remove(&index) else {
            return;
        };
        let sheet_path = self.sheet_part_path(index);
        relationships.relationships.retain(|relationship| {
            let is_deleted = deleted.contains(relationship.id.as_str());
            if is_deleted {
                plan.omit(&resolve_relationship_target(
                    &sheet_path,
                    &relationship.target,
                ));
            }
            !is_deleted
        });
        plan.worksheet_rels.insert(index, relationships);
    }

    /// Add the shapes of new controls to `vml` and list every control of the
    /// sheet. The first `shape_ids.len()` controls are those of the source.
    fn merge_controls<'a>(
        &'a self,
        index: usize,
        vml: &mut Option<Cow<'a, [u8]>>,
        source_entries: Vec<(usize, String, String)>,
        shape_ids: &[usize],
    ) -> Result<Vec<ControlEntry<'a>>> {
        let controls = self
            .sheet_form_controls
            .get(index)
            .map(Vec::as_slice)
            .unwrap_or_default();
        if controls.is_empty() {
            return Ok(Vec::new());
        }
        let new_controls = controls.get(shape_ids.len()..).ok_or_else(|| {
            Error::InvalidArgument("cannot safely preserve existing form controls".to_string())
        })?;
        let start_id = vml
            .as_deref()
            .map(crate::control::next_vml_shape_id)
            .unwrap_or(1025);
        let last_shape_id = start_id
            .checked_add(new_controls.len().saturating_sub(1))
            .ok_or_else(|| Error::InvalidArgument("form control shape ID overflow".to_string()))?;
        if (!new_controls.is_empty() && last_shape_id > MAX_CONTROL_SHAPE_ID)
            || shape_ids.iter().any(|id| *id > MAX_CONTROL_SHAPE_ID)
        {
            return Err(Error::InvalidArgument(
                "form control shape IDs exceed Excel's supported range".to_string(),
            ));
        }
        if !new_controls.is_empty() {
            let merged = match vml.as_deref() {
                Some(existing) => {
                    crate::control::merge_vml_controls(existing, new_controls, start_id)
                }
                None => crate::control::build_form_control_vml(new_controls, 1025).into_bytes(),
            };
            *vml = Some(merged.into());
        }

        let has_properties = |id: &str| {
            self.worksheet_rels.get(&index).is_some_and(|rels| {
                rels.relationships.iter().any(|relationship| {
                    relationship.id == id && relationship.rel_type == rel_types::CONTROL_PROPERTIES
                })
            })
        };
        let mut kept: HashMap<usize, (String, String)> = source_entries
            .into_iter()
            .filter(|(_, id, _)| has_properties(id))
            .map(|(shape_id, id, name)| (shape_id, (id, name)))
            .collect();
        let new_ids = (0..new_controls.len()).map(|offset| start_id + offset);
        Ok(shape_ids
            .iter()
            .copied()
            .chain(new_ids)
            .zip(controls)
            .enumerate()
            .map(
                |(offset, (shape_id, control))| match kept.remove(&shape_id) {
                    Some((id, name)) => ControlEntry::Kept { shape_id, id, name },
                    None => ControlEntry::New {
                        shape_id,
                        name: format!("{} {}", control.control_type.object_type(), offset + 1),
                        control,
                    },
                },
            )
            .collect())
    }

    /// Plan the loaded threaded comments and the person list. Their paths are
    /// derived from the sheet index, so all relationships are rebuilt unless
    /// the source parts are still deferred.
    pub(super) fn plan_threaded_comments<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        use crate::workbook::aux::AuxCategory;
        use sheetkit_xml::threaded_comment::{
            PERSON_LIST_CONTENT_TYPE, REL_TYPE_PERSON, REL_TYPE_THREADED_COMMENT,
            THREADED_COMMENTS_CONTENT_TYPE,
        };

        let is_deferred = self
            .deferred_parts
            .has_category(AuxCategory::ThreadedComments)
            || self.deferred_parts.has_category(AuxCategory::PersonList);
        if !is_deferred {
            for relationships in plan.worksheet_rels.values_mut() {
                relationships
                    .relationships
                    .retain(|relationship| relationship.rel_type != REL_TYPE_THREADED_COMMENT);
            }
            plan.workbook_rels
                .relationships
                .retain(|relationship| relationship.rel_type != REL_TYPE_PERSON);
        }

        let mut has_threads = false;
        for (index, threads) in self.sheet_threaded_comments.iter().enumerate() {
            let Some(threads) = threads else {
                continue;
            };
            has_threads = true;
            let path = format!("xl/threadedComments/threadedComment{}.xml", index + 1);
            let target = relative_relationship_target(&self.sheet_part_path(index), &path);
            push_relationship(
                plan.sheet_rels_mut(index),
                REL_TYPE_THREADED_COMMENT,
                target,
            );
            plan.add_new(
                path,
                PartOrder::Comments,
                Some(THREADED_COMMENTS_CONTENT_TYPE),
                PartBody::Xml(XmlModel::ThreadedComments(threads)),
            )?;
        }
        if has_threads {
            push_relationship(
                &mut plan.workbook_rels,
                REL_TYPE_PERSON,
                "persons/person.xml".to_string(),
            );
            plan.add_new(
                "xl/persons/person.xml",
                PartOrder::Comments,
                Some(PERSON_LIST_CONTENT_TYPE),
                PartBody::Xml(XmlModel::Persons(&self.person_list)),
            )?;
        }
        Ok(())
    }
}

/// VML that shows `comments`. Existing note shapes are kept; otherwise a
/// default shape per note is added next to the unrelated shapes.
fn vml_with_notes<'a>(vml: Option<Cow<'a, [u8]>>, comments: &Comments) -> Cow<'a, [u8]> {
    let has_note_shapes = vml
        .as_deref()
        .is_some_and(|vml| String::from_utf8_lossy(vml).contains("ObjectType=\"Note\""));
    let cells = || -> Vec<&str> {
        let comments = &comments.comment_list.comments;
        comments
            .iter()
            .map(|comment| comment.r#ref.as_str())
            .collect()
    };
    match vml {
        Some(vml) if has_note_shapes => vml,
        Some(vml) => {
            let start_id = crate::control::next_vml_shape_id(&vml);
            crate::vml::merge_vml_comments(&vml, &cells(), start_id).into()
        }
        None => crate::vml::build_vml_drawing(&cells()).into_bytes().into(),
    }
}
