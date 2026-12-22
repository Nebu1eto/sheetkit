//! Notes, threaded comments and persons.

use super::*;

impl Workbook {
    /// Hydrate deferred comment and VML data for a sheet.
    ///
    /// In Lazy mode, comment XML and VML bytes are stored as raw data in
    /// `deferred_parts` instead of being parsed. This method parses them into
    /// `sheet_comments` and `sheet_vml`, then removes the consumed entries from
    /// `deferred_parts` so they are not written as duplicates on save.
    ///
    /// This is called automatically before any comment mutation or query to
    /// ensure pre-existing comments are preserved. When the comments part
    /// cannot be decoded or parsed, returns its typed error and leaves the
    /// comment and VML parts deferred, so save writes the original bytes back.
    pub(in crate::workbook) fn hydrate_comments(&mut self, sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let comment_path = self
            .worksheet_rels
            .get(&sheet_idx)
            .and_then(|rels| {
                rels.relationships
                    .iter()
                    .find(|r| r.rel_type == rel_types::COMMENTS)
            })
            .map(|rel| {
                let sheet_path = self.sheet_part_path(sheet_idx);
                resolve_relationship_target(&sheet_path, &rel.target)
            });

        if let Some(ref path) = comment_path {
            if let Some(raw_bytes) = self.deferred_parts.get_path(AuxCategory::Comments, path) {
                let parsed = crate::workbook::aux::parse_aux_part(
                    path,
                    raw_bytes,
                    sheetkit_xml::comments::parse_comments_xml,
                )?;
                self.deferred_parts.remove_path(AuxCategory::Comments, path);
                match &mut self.sheet_comments[sheet_idx] {
                    Some(existing) => {
                        let mut merged = parsed;
                        for comment in std::mem::take(&mut existing.comment_list.comments) {
                            let author_name = existing
                                .authors
                                .authors
                                .get(comment.author_id as usize)
                                .cloned()
                                .unwrap_or_default();
                            let new_author_id = match merged
                                .authors
                                .authors
                                .iter()
                                .position(|a| a == &author_name)
                            {
                                Some(idx) => idx as u32,
                                None => {
                                    merged.authors.authors.push(author_name);
                                    (merged.authors.authors.len() - 1) as u32
                                }
                            };
                            merged
                                .comment_list
                                .comments
                                .retain(|c| c.r#ref != comment.r#ref);
                            merged
                                .comment_list
                                .comments
                                .push(sheetkit_xml::comments::Comment {
                                    author_id: new_author_id,
                                    ..comment
                                });
                        }
                        self.sheet_comments[sheet_idx] = Some(merged);
                    }
                    None => {
                        self.sheet_comments[sheet_idx] = Some(parsed);
                    }
                }
                self.deferred_parts.mark_dirty(AuxCategory::Comments);
            }
        }

        self.load_note_vml(sheet_idx);
        Ok(())
    }

    /// Move the VML part that draws the notes and form controls of a sheet into
    /// `sheet_vml` unless the sheet has one.
    ///
    /// An unread part is deferred or, when the sheet also has a header image and
    /// the part an unusual name, unknown.
    pub(in crate::workbook) fn load_note_vml(&mut self, sheet_idx: usize) {
        use crate::workbook::aux::AuxCategory;

        let has_unread_parts =
            self.deferred_parts.has_category(AuxCategory::Vml) || !self.unknown_parts.is_empty();
        if self.sheet_vml[sheet_idx].is_some() || !has_unread_parts {
            return;
        }
        let Some(path) = self.note_vml_path(sheet_idx) else {
            return;
        };
        let bytes = match self.deferred_parts.remove_path(AuxCategory::Vml, &path) {
            Some(bytes) => {
                self.deferred_parts.mark_dirty(AuxCategory::Vml);
                bytes
            }
            None => {
                let stored = self
                    .unknown_parts
                    .iter()
                    .position(|(name, _)| *name == path);
                let Some(position) = stored else {
                    return;
                };
                self.unknown_parts.remove(position).1
            }
        };
        self.sheet_vml[sheet_idx] = Some(bytes);
    }

    /// Add a comment to a cell on the given sheet.
    ///
    /// The reference is stored in its canonical form (`a1` and `$A$1` become
    /// `A1`); an invalid one returns `Error::InvalidCellReference`. An existing
    /// comment on the cell is replaced and keeps its box. When saving, the VML
    /// drawing gets a default box for a new comment, and all other boxes keep
    /// their size, position, visibility and style.
    pub fn add_comment(&mut self, sheet: &str, config: &CommentConfig) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        let cell = crate::comment::canonical_cell(&config.cell)?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        // One scan serves both the thread-twin check and the replacement.
        let existing = crate::comment::find_comment_index(&self.sheet_comments[idx], &cell);
        if let Some(index) = existing {
            let current = crate::comment::comment_config_at(&self.sheet_comments[idx], index);
            reject_threaded_twin(current.as_ref(), &cell)?;
        }
        crate::comment::add_comment_with_existing(
            &mut self.sheet_comments[idx],
            &cell,
            config,
            existing.is_some(),
        );
        self.mark_sheet_dirty(idx);
        Ok(())
    }

    /// Get all comments for a sheet.
    ///
    /// If the workbook was opened in Lazy mode, deferred comment data is
    /// hydrated on demand before returning results.
    ///
    /// Legacy comments that only mirror a threaded comment (author `tc=...`
    /// with the `[Threaded comment]` placeholder text) are excluded, matching
    /// Excel, which lists them as threaded comments rather than notes.
    pub fn get_comments(&mut self, sheet: &str) -> Result<Vec<CommentConfig>> {
        let idx = self.sheet_index(sheet)?;
        self.hydrate_comments(idx)?;
        crate::comment::check_all_comments_output(
            &self.sheet_comments[idx],
            self.limits.repeated_getter_bytes,
        )?;
        Ok(crate::comment::get_all_comments(&self.sheet_comments[idx])
            .into_iter()
            .filter(|c| !crate::threaded_comment::is_legacy_twin(&c.author, &c.text))
            .collect())
    }

    /// Remove a comment from a cell on the given sheet.
    ///
    /// The boxes of the other comments stay as they are. When the last comment
    /// on a sheet is removed, the VML drawing part is cleaned up automatically
    /// during save. An invalid reference returns `Error::InvalidCellReference`; a
    /// cell without a comment is not an error.
    pub fn remove_comment(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        let cell = &crate::comment::canonical_cell(cell)?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        self.reject_note_change_on_threaded_cell(idx, cell)?;
        if crate::comment::remove_comment(&mut self.sheet_comments[idx], cell) {
            self.mark_sheet_dirty(idx);
            self.drop_shapes_of_last_note(idx);
        }
        Ok(())
    }

    /// Cut the note shapes from the drawing of a sheet without notes. While the
    /// sheet has notes, the save matches the shapes with them in one pass.
    fn drop_shapes_of_last_note(&mut self, idx: usize) {
        if self.sheet_comments[idx].is_none() {
            self.sheet_vml[idx] = self.sheet_vml[idx]
                .as_deref()
                .and_then(crate::vml::strip_vml_comment_shapes_from_vml);
        }
        self.drop_pictures_of_last_shape(idx);
    }

    /// Remove the pictures that the notes and controls of a sheet showed once the
    /// sheet has neither notes nor a drawing for them.
    pub(in crate::workbook) fn drop_pictures_of_last_shape(&mut self, idx: usize) {
        if self.sheet_vml[idx].is_some() || self.sheet_comments[idx].is_some() {
            return;
        }
        if let Some(path) = self.note_vml_path(idx) {
            self.remove_relationships_of(&path);
        }
    }

    /// Add a threaded comment to a cell on the given sheet.
    ///
    /// Returns the generated comment ID. If the author does not exist in the
    /// person list, they are added automatically. The legacy comment Excel
    /// requires alongside each thread is created or updated on the same cell.
    /// Fails when the cell already holds an ordinary note: Excel keeps either
    /// a note or a thread on a cell, never both.
    ///
    /// A cell holds one thread, so a comment without a parent on a cell that has
    /// a thread returns `Error::InvalidArgument`. The parent of a reply must be on
    /// the same cell; a reply to a reply joins the same thread. The reference is
    /// stored in its canonical form, and an invalid one returns
    /// `Error::InvalidCellReference`.
    pub fn add_threaded_comment(
        &mut self,
        sheet: &str,
        cell: &str,
        input: &ThreadedCommentInput,
    ) -> Result<String> {
        let idx = self.sheet_index(sheet)?;
        let cell = &crate::comment::canonical_cell(cell)?;
        self.hydrate_threaded_comments()?;
        self.hydrate_comments(idx)?;
        if let Some(existing) = crate::comment::get_comment(&self.sheet_comments[idx], cell) {
            if !crate::threaded_comment::is_legacy_twin(&existing.author, &existing.text) {
                return Err(Error::InvalidArgument(format!(
                    "cell {cell} already has a note; Excel keeps either a note or a threaded comment on a cell, remove the note first"
                )));
            }
        }
        let id = crate::threaded_comment::add_threaded_comment(
            &mut self.sheet_threaded_comments[idx],
            &mut self.person_list,
            cell,
            input,
        )?;
        self.sync_threaded_comment_legacy_twin(idx, cell)?;
        Ok(id)
    }

    /// Reject note edits on a cell whose legacy comment is a thread twin, so
    /// the thread keeps the twin Excel needs; delete the thread instead.
    fn reject_note_change_on_threaded_cell(&self, idx: usize, cell: &str) -> Result<()> {
        let current = crate::comment::get_comment(&self.sheet_comments[idx], cell);
        reject_threaded_twin(current.as_ref(), cell)
    }

    /// Rewrite the legacy comment that mirrors the thread on `cell`.
    ///
    /// Excel ignores threaded comments without a legacy twin carrying the
    /// `[Threaded comment]` placeholder. When the cell has no thread left,
    /// only a placeholder twin is removed; ordinary notes are kept.
    fn sync_threaded_comment_legacy_twin(&mut self, idx: usize, cell: &str) -> Result<()> {
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        match crate::threaded_comment::legacy_comment_for_cell(
            &self.sheet_threaded_comments[idx],
            cell,
        ) {
            Some((author, text)) => crate::comment::add_comment(
                &mut self.sheet_comments[idx],
                &CommentConfig {
                    cell: cell.to_string(),
                    author,
                    text,
                },
            ),
            None => {
                let is_twin = crate::comment::get_comment(&self.sheet_comments[idx], cell)
                    .is_some_and(|c| crate::threaded_comment::is_legacy_twin(&c.author, &c.text));
                if !is_twin {
                    return Ok(());
                }
                crate::comment::remove_comment(&mut self.sheet_comments[idx], cell);
            }
        }
        self.mark_sheet_dirty(idx);
        self.drop_shapes_of_last_note(idx);
        Ok(())
    }

    /// Get all threaded comments for a sheet.
    pub fn get_threaded_comments(&self, sheet: &str) -> Result<Vec<ThreadedCommentData>> {
        let idx = self.sheet_index(sheet)?;
        let (threaded_comments, person_list) = self.threaded_comment_view(idx)?;
        crate::threaded_comment::check_threaded_comments_output(
            &threaded_comments,
            &person_list,
            None,
            self.limits.repeated_getter_bytes,
        )?;
        Ok(crate::threaded_comment::get_threaded_comments(
            &threaded_comments,
            &person_list,
        ))
    }

    /// Get threaded comments for a specific cell on a sheet.
    pub fn get_threaded_comments_by_cell(
        &self,
        sheet: &str,
        cell: &str,
    ) -> Result<Vec<ThreadedCommentData>> {
        let idx = self.sheet_index(sheet)?;
        let cell = &crate::comment::canonical_cell(cell)?;
        let (threaded_comments, person_list) = self.threaded_comment_view(idx)?;
        crate::threaded_comment::check_threaded_comments_output(
            &threaded_comments,
            &person_list,
            Some(cell),
            self.limits.repeated_getter_bytes,
        )?;
        Ok(crate::threaded_comment::get_threaded_comments_by_cell(
            &threaded_comments,
            &person_list,
            cell,
        ))
    }

    /// Delete a threaded comment by its ID, with all direct and nested replies.
    ///
    /// Returns an error if the comment was not found.
    pub fn delete_threaded_comment(&mut self, sheet: &str, comment_id: &str) -> Result<()> {
        self.hydrate_threaded_comments()?;
        let idx = self.sheet_index(sheet)?;
        self.hydrate_comments(idx)?;
        let cell = self.sheet_threaded_comments[idx].as_ref().and_then(|tc| {
            tc.comments
                .iter()
                .find(|c| c.id == comment_id)
                .map(|c| c.cell_ref.clone())
        });
        crate::threaded_comment::delete_threaded_comment(
            &mut self.sheet_threaded_comments[idx],
            comment_id,
        )?;
        if let Some(cell) = cell {
            self.sync_threaded_comment_legacy_twin(idx, &cell)?;
        }
        Ok(())
    }

    /// Set the resolved (done) state of a threaded comment.
    ///
    /// Returns an error if the comment was not found.
    pub fn resolve_threaded_comment(
        &mut self,
        sheet: &str,
        comment_id: &str,
        done: bool,
    ) -> Result<()> {
        self.hydrate_threaded_comments()?;
        let idx = self.sheet_index(sheet)?;
        crate::threaded_comment::resolve_threaded_comment(
            &mut self.sheet_threaded_comments[idx],
            comment_id,
            done,
        )
    }

    /// Add a person to the person list, like [`Self::try_add_person`], but without
    /// an error. When the person list of the file cannot be read, a save keeps
    /// that list and the added person is not written.
    pub fn add_person(&mut self, input: &PersonInput) -> String {
        // The signature has no error channel. Callers that need the reason use
        // the fallible method.
        self.try_add_person(input)
            .unwrap_or_else(|_| crate::threaded_comment::add_person(&mut self.person_list, input))
    }

    /// Add a person to the person list. Returns the person ID.
    ///
    /// If a person with the same display name already exists, also in the opened
    /// file, returns their ID. The list is saved even without a thread. Returns
    /// the typed error of a person list that cannot be decoded or parsed.
    pub fn try_add_person(&mut self, input: &PersonInput) -> Result<String> {
        self.hydrate_persons()?;
        Ok(crate::threaded_comment::add_person(
            &mut self.person_list,
            input,
        ))
    }

    /// Read the deferred person list, if any, into `person_list`. On an error the
    /// part stays deferred, so a save writes the original bytes.
    fn hydrate_persons(&mut self) -> Result<()> {
        use crate::workbook::aux::{parse_aux_part, AuxCategory};

        let _scope = self.aux_parse_scope();
        let Some((path, bytes)) = self.deferred_person_list() else {
            return Ok(());
        };
        let persons = parse_aux_part(
            path,
            bytes,
            sheetkit_xml::threaded_comment::parse_person_list_xml,
        )?;
        let path = path.to_string();
        self.deferred_parts
            .remove_path(AuxCategory::PersonList, &path);
        self.deferred_parts.mark_dirty(AuxCategory::PersonList);
        self.person_list = persons;
        Ok(())
    }

    /// Get all persons in the person list.
    pub fn get_persons(&self) -> Vec<PersonData> {
        let _scope = self.aux_parse_scope();

        if !self.person_list.persons.is_empty() {
            return crate::threaded_comment::get_persons(&self.person_list);
        }

        let persons = self
            .deferred_person_list()
            .and_then(|(path, bytes)| {
                crate::workbook::aux::parse_aux_part(
                    path,
                    bytes,
                    sheetkit_xml::threaded_comment::parse_person_list_xml,
                )
                .ok()
            })
            .unwrap_or_else(|| self.person_list.clone());
        crate::threaded_comment::get_persons(&persons)
    }

    /// Build a read-only threaded-comment view for a sheet, including deferred
    /// threaded comments and person list when present. Returns the typed
    /// error of a deferred part that cannot be decoded or parsed.
    fn threaded_comment_view(
        &self,
        sheet_idx: usize,
    ) -> Result<(
        Option<sheetkit_xml::threaded_comment::ThreadedComments>,
        sheetkit_xml::threaded_comment::PersonList,
    )> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::{parse_aux_part, AuxCategory};

        let mut threaded = self
            .sheet_threaded_comments
            .get(sheet_idx)
            .cloned()
            .flatten();
        if threaded.is_none() {
            let tc_path = self
                .worksheet_rels
                .get(&sheet_idx)
                .and_then(|rels| {
                    rels.relationships.iter().find(|r| {
                        r.rel_type == sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT
                    })
                })
                .map(|rel| {
                    let sheet_path = self.sheet_part_path(sheet_idx);
                    resolve_relationship_target(&sheet_path, &rel.target)
                });
            if let Some(tc_path) = tc_path {
                if let Some(bytes) = self
                    .deferred_parts
                    .get_path(AuxCategory::ThreadedComments, &tc_path)
                {
                    threaded = Some(parse_aux_part(
                        &tc_path,
                        bytes,
                        sheetkit_xml::threaded_comment::parse_threaded_comments_xml,
                    )?);
                }
            }
        }

        let persons = if self.person_list.persons.is_empty() {
            match self.deferred_person_list() {
                Some((path, bytes)) => parse_aux_part(
                    path,
                    bytes,
                    sheetkit_xml::threaded_comment::parse_person_list_xml,
                )?,
                None => self.person_list.clone(),
            }
        } else {
            self.person_list.clone()
        };

        Ok((threaded, persons))
    }
}

/// Reject a note edit when the cell's current legacy comment is the twin of
/// a threaded comment.
fn reject_threaded_twin(current: Option<&CommentConfig>, cell: &str) -> Result<()> {
    if current.is_some_and(|c| crate::threaded_comment::is_legacy_twin(&c.author, &c.text)) {
        return Err(Error::InvalidArgument(format!(
            "cell {cell} holds a threaded comment; delete the thread instead of editing its note"
        )));
    }
    Ok(())
}
