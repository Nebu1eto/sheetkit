use super::*;

impl Workbook {
    /// Add a data validation rule to a sheet.
    pub fn add_data_validation(
        &mut self,
        sheet: &str,
        config: &DataValidationConfig,
    ) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::validation::add_validation(ws, config)
    }

    /// Get all data validation rules for a sheet.
    pub fn get_data_validations(&self, sheet: &str) -> Result<Vec<DataValidationConfig>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::validation::get_validations(ws))
    }

    /// Remove a data validation rule matching the given cell range from a sheet.
    pub fn remove_data_validation(&mut self, sheet: &str, sqref: &str) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::validation::remove_validation(ws, sqref)
    }

    /// Set conditional formatting rules on a cell range of a sheet.
    ///
    /// `sqref` accepts cells, two-cell ranges, and whole-column or whole-row
    /// ranges separated by whitespace; column and row ranges are stored the
    /// way Excel stores them (`A:A` as `A1:A1048576`, `2:5` as
    /// `A2:XFD5`). See [`crate::conditional::set_conditional_format`] for the
    /// accepted forms and errors.
    pub fn set_conditional_format(
        &mut self,
        sheet: &str,
        sqref: &str,
        rules: &[ConditionalFormatRule],
    ) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        self.invalidate_streamed(idx);
        self.ensure_hydrated(idx)?;
        self.mark_sheet_dirty(idx);
        let ws = self.worksheets[idx].1.get_mut().unwrap();
        crate::conditional::set_conditional_format_with_scan_limit(
            ws,
            &mut self.stylesheet,
            sqref,
            rules,
            self.limits.style_scan_entries,
        )
    }

    /// Get all conditional formatting rules for a sheet.
    ///
    /// Returns a list of `(sqref, rules)` pairs.
    pub fn get_conditional_formats(
        &self,
        sheet: &str,
    ) -> Result<Vec<(String, Vec<ConditionalFormatRule>)>> {
        let ws = self.worksheet_ref(sheet)?;
        crate::conditional::check_conditional_formats_output(
            ws,
            &self.stylesheet,
            self.limits.repeated_getter_bytes,
        )?;
        Ok(crate::conditional::get_conditional_formats(
            ws,
            &self.stylesheet,
        ))
    }

    /// Delete conditional formatting rules for a specific cell range on a sheet.
    ///
    /// Matches stored ranges exactly or in their normalized form, so
    /// `"A:A"` deletes rules stored as `A1:A1048576`. See
    /// [`crate::conditional::delete_conditional_format`].
    pub fn delete_conditional_format(&mut self, sheet: &str, sqref: &str) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::conditional::delete_conditional_format(ws, sqref)
    }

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
    fn hydrate_comments(&mut self, sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        if !self.deferred_parts.has_category(AuxCategory::Comments)
            && !self.deferred_parts.has_category(AuxCategory::Vml)
        {
            return Ok(());
        }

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
                let parsed: sheetkit_xml::comments::Comments =
                    crate::workbook::aux::parse_aux_xml(path, raw_bytes)?;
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
                                    r#ref: comment.r#ref,
                                    author_id: new_author_id,
                                    text: comment.text,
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

        let vml_path = self
            .worksheet_rels
            .get(&sheet_idx)
            .and_then(|rels| {
                rels.relationships
                    .iter()
                    .find(|r| r.rel_type == rel_types::VML_DRAWING)
            })
            .map(|rel| {
                let sheet_path = self.sheet_part_path(sheet_idx);
                resolve_relationship_target(&sheet_path, &rel.target)
            });

        if let Some(ref path) = vml_path {
            if let Some(vml_bytes) = self.deferred_parts.remove_path(AuxCategory::Vml, path) {
                if self.sheet_vml[sheet_idx].is_none() {
                    self.sheet_vml[sheet_idx] = Some(vml_bytes);
                }
                self.deferred_parts.mark_dirty(AuxCategory::Vml);
            }
        }
        Ok(())
    }

    /// Add a comment to a cell on the given sheet.
    ///
    /// A VML drawing part is generated automatically when saving so that
    /// the comment renders correctly in Excel.
    pub fn add_comment(&mut self, sheet: &str, config: &CommentConfig) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        // One scan serves both the thread-twin check and the replacement.
        let existing = crate::comment::find_comment_index(&self.sheet_comments[idx], &config.cell);
        if let Some(index) = existing {
            let current = crate::comment::comment_config_at(&self.sheet_comments[idx], index);
            reject_threaded_twin(current.as_ref(), &config.cell)?;
        }
        crate::comment::add_comment_with_existing(
            &mut self.sheet_comments[idx],
            config,
            existing.is_some(),
        );
        self.mark_sheet_dirty(idx);
        if idx < self.sheet_vml.len() {
            self.sheet_vml[idx] = self.sheet_vml[idx]
                .as_deref()
                .and_then(crate::vml::strip_vml_comment_shapes_from_vml);
        }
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
    /// When the last comment on a sheet is removed, the VML drawing part is
    /// cleaned up automatically during save.
    pub fn remove_comment(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        self.reject_note_change_on_threaded_cell(idx, cell)?;
        if crate::comment::remove_comment(&mut self.sheet_comments[idx], cell) {
            self.mark_sheet_dirty(idx);
            if idx < self.sheet_vml.len() {
                self.sheet_vml[idx] = self.sheet_vml[idx]
                    .as_deref()
                    .and_then(crate::vml::strip_vml_comment_shapes_from_vml);
            }
        }
        Ok(())
    }

    /// Add a threaded comment to a cell on the given sheet.
    ///
    /// Returns the generated comment ID. If the author does not exist in the
    /// person list, they are added automatically. The legacy comment Excel
    /// requires alongside each thread is created or updated on the same cell.
    /// Fails when the cell already holds an ordinary note: Excel keeps either
    /// a note or a thread on a cell, never both.
    pub fn add_threaded_comment(
        &mut self,
        sheet: &str,
        cell: &str,
        input: &ThreadedCommentInput,
    ) -> Result<String> {
        self.hydrate_threaded_comments()?;
        let idx = self.sheet_index(sheet)?;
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

    /// Rewrite the legacy comment that mirrors the thread on `cell`.
    ///
    /// Excel ignores threaded comments without a legacy twin carrying the
    /// `[Threaded comment]` placeholder. When the cell has no thread left,
    /// only a placeholder twin is removed; ordinary notes are kept.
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
        if idx < self.sheet_vml.len() {
            self.sheet_vml[idx] = self.sheet_vml[idx]
                .as_deref()
                .and_then(crate::vml::strip_vml_comment_shapes_from_vml);
        }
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

    /// Delete a threaded comment by its ID.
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

    /// Add a person to the person list. Returns the person ID.
    /// If a person with the same display name already exists, returns their ID.
    pub fn add_person(&mut self, input: &PersonInput) -> String {
        crate::threaded_comment::add_person(&mut self.person_list, input)
    }

    /// Get all persons in the person list.
    pub fn get_persons(&self) -> Vec<PersonData> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        if !self.person_list.persons.is_empty() {
            return crate::threaded_comment::get_persons(&self.person_list);
        }

        let persons = self
            .deferred_parts
            .get_path(AuxCategory::PersonList, "xl/persons/person.xml")
            .and_then(|bytes| {
                crate::workbook::aux::parse_aux_xml("xl/persons/person.xml", bytes).ok()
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
        use crate::workbook::aux::{parse_aux_xml, AuxCategory};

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
                    threaded = Some(parse_aux_xml(&tc_path, bytes)?);
                }
            }
        }

        let persons = if self.person_list.persons.is_empty() {
            match self
                .deferred_parts
                .get_path(AuxCategory::PersonList, "xl/persons/person.xml")
            {
                Some(bytes) => parse_aux_xml("xl/persons/person.xml", bytes)?,
                None => self.person_list.clone(),
            }
        } else {
            self.person_list.clone()
        };

        Ok((threaded, persons))
    }

    /// Set an auto-filter on a sheet for the given cell range.
    pub fn set_auto_filter(&mut self, sheet: &str, range: &str) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::table::set_auto_filter(ws, range)
    }

    /// Remove the auto-filter from a sheet.
    pub fn remove_auto_filter(&mut self, sheet: &str) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::table::remove_auto_filter(ws);
        Ok(())
    }

    /// Add a table to a sheet.
    ///
    /// Creates the table XML part, adds the appropriate relationship and
    /// content type entries. The table name must be unique within the workbook.
    /// Header names are written into the header row; when a column defines a
    /// totals label or function, the label or `SUBTOTAL` formula is written into
    /// the last row of `config.range`, which is the totals row.
    pub fn add_table(&mut self, sheet: &str, config: &crate::table::TableConfig) -> Result<()> {
        use crate::workbook::aux::AuxCategory;

        crate::table::validate_table_config(config)?;
        let header_cells = crate::table::table_header_cells(config)?;
        let totals_cells = crate::table::table_totals_cells(config)?;
        let sheet_idx = self.sheet_index(sheet)?;
        self.hydrate_tables()?;

        // Table names share one case-insensitive namespace with every other
        // table name, table display name, and defined name in the workbook.
        let display_name = crate::table::effective_display_name(config);
        let new_names = [config.name.to_lowercase(), display_name.to_lowercase()];
        let collides = |existing: &str| {
            let existing = existing.to_lowercase();
            new_names.contains(&existing)
        };
        if self
            .tables
            .iter()
            .any(|(_, t, _)| collides(&t.name) || collides(&t.display_name))
        {
            return Err(Error::TableAlreadyExists {
                name: config.name.clone(),
            });
        }
        if let Some(defined) = crate::defined_names::get_all_defined_names(&self.workbook_xml)
            .into_iter()
            .find(|dn| collides(&dn.name))
        {
            return Err(Error::InvalidArgument(format!(
                "table name conflicts with defined name: {}",
                defined.name
            )));
        }

        // Assign the lowest table ID not used by any table in the workbook.
        let used_ids: std::collections::HashSet<u32> =
            self.tables.iter().map(|(_, t, _)| t.id).collect();
        let table_id = (1..=u32::MAX)
            .find(|id| !used_ids.contains(id))
            .ok_or_else(|| Error::InvalidArgument("no table id available".into()))?;

        let table_path = self.next_available_part_path("xl/tables/table", ".xml");
        let table_xml = crate::table::build_table_xml(config, table_id);

        for (cell, name) in header_cells {
            self.set_cell_value(sheet, &cell, name)?;
        }
        for (cell, content) in totals_cells {
            match content {
                crate::table::TotalsCell::Label(label) => {
                    self.set_cell_value(sheet, &cell, label)?;
                }
                crate::table::TotalsCell::Formula(formula) => {
                    self.set_cell_formula(sheet, &cell, &formula)?;
                }
            }
        }
        self.tables.push((table_path, table_xml, sheet_idx));
        self.deferred_parts.mark_dirty(AuxCategory::Tables);
        self.mark_sheet_dirty(sheet_idx);
        Ok(())
    }

    /// List all tables on a sheet.
    ///
    /// Returns metadata for each table associated with the given sheet.
    pub fn get_tables(&self, sheet: &str) -> Result<Vec<crate::table::TableInfo>> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let sheet_idx = self.sheet_index(sheet)?;
        let mut tables = self.tables.clone();

        let resolve_table_sheet_idx = |table_path: &str| -> Option<usize> {
            for (idx, rels) in &self.worksheet_rels {
                for rel in &rels.relationships {
                    if rel.rel_type != rel_types::TABLE {
                        continue;
                    }
                    let resolved =
                        resolve_relationship_target(&self.sheet_part_path(*idx), &rel.target);
                    if resolved == table_path {
                        return Some(*idx);
                    }
                }
            }
            None
        };

        if let Some(entries) = self.deferred_parts.entries(AuxCategory::Tables) {
            for (path, bytes) in entries {
                if tables.iter().any(|(existing, _, _)| existing == path) {
                    continue;
                }
                let table_xml: sheetkit_xml::table::TableXml =
                    crate::workbook::aux::parse_aux_xml(path, bytes)?;
                if let Some(idx) = resolve_table_sheet_idx(path) {
                    tables.push((path.clone(), table_xml, idx));
                }
            }
        }

        let infos = tables
            .iter()
            .filter(|(_, _, idx)| *idx == sheet_idx)
            .map(|(_, table_xml, _)| crate::table::table_xml_to_info(table_xml))
            .collect();
        Ok(infos)
    }

    /// Delete a table from a sheet by name.
    ///
    /// Removes the table part, relationship, and content type entries.
    pub fn delete_table(&mut self, sheet: &str, table_name: &str) -> Result<()> {
        use crate::workbook::aux::AuxCategory;

        self.hydrate_tables()?;
        let sheet_idx = self.sheet_index(sheet)?;

        let pos = self
            .tables
            .iter()
            .position(|(_, t, idx)| t.name == table_name && *idx == sheet_idx);
        match pos {
            Some(i) => {
                self.tables.remove(i);
                self.deferred_parts.mark_dirty(AuxCategory::Tables);
                self.mark_sheet_dirty(sheet_idx);
                Ok(())
            }
            None => Err(Error::TableNotFound {
                name: table_name.to_string(),
            }),
        }
    }

    /// Set freeze panes on a sheet.
    ///
    /// The cell reference indicates the top-left cell of the scrollable area.
    /// For example, `"A2"` freezes row 1, `"B1"` freezes column A, and `"B2"`
    /// freezes both row 1 and column A.
    pub fn set_panes(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::sheet::set_panes(ws, cell)
    }

    /// Remove any freeze or split panes from a sheet.
    pub fn unset_panes(&mut self, sheet: &str) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::sheet::unset_panes(ws);
        Ok(())
    }

    /// Get the current freeze pane cell reference for a sheet, if any.
    ///
    /// Returns the top-left cell of the unfrozen area (e.g., `"A2"` if row 1
    /// is frozen), or `None` if no panes are configured.
    pub fn get_panes(&self, sheet: &str) -> Result<Option<String>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::sheet::get_panes(ws))
    }

    /// Set page margins on a sheet.
    pub fn set_page_margins(
        &mut self,
        sheet: &str,
        margins: &crate::page_layout::PageMarginsConfig,
    ) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::page_layout::set_page_margins(ws, margins)
    }

    /// Get page margins for a sheet, returning Excel defaults if not set.
    pub fn get_page_margins(&self, sheet: &str) -> Result<crate::page_layout::PageMarginsConfig> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::page_layout::get_page_margins(ws))
    }

    /// Set page setup options (orientation, paper size, scale, fit-to-page).
    ///
    /// Only non-`None` parameters are applied; existing values for `None`
    /// parameters are preserved.
    pub fn set_page_setup(
        &mut self,
        sheet: &str,
        orientation: Option<crate::page_layout::Orientation>,
        paper_size: Option<crate::page_layout::PaperSize>,
        scale: Option<u32>,
        fit_to_width: Option<u32>,
        fit_to_height: Option<u32>,
    ) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::page_layout::set_page_setup(
            ws,
            orientation,
            paper_size,
            scale,
            fit_to_width,
            fit_to_height,
        )
    }

    /// Get the page orientation for a sheet.
    pub fn get_orientation(&self, sheet: &str) -> Result<Option<crate::page_layout::Orientation>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::page_layout::get_orientation(ws))
    }

    /// Get the paper size for a sheet.
    pub fn get_paper_size(&self, sheet: &str) -> Result<Option<crate::page_layout::PaperSize>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::page_layout::get_paper_size(ws))
    }

    /// Get scale, fit-to-width, and fit-to-height values for a sheet.
    ///
    /// Returns `(scale, fit_to_width, fit_to_height)`, each `None` if not set.
    pub fn get_page_setup_details(
        &self,
        sheet: &str,
    ) -> Result<(Option<u32>, Option<u32>, Option<u32>)> {
        let ws = self.worksheet_ref(sheet)?;
        Ok((
            crate::page_layout::get_scale(ws),
            crate::page_layout::get_fit_to_width(ws),
            crate::page_layout::get_fit_to_height(ws),
        ))
    }

    /// Set header and footer text for printing.
    pub fn set_header_footer(
        &mut self,
        sheet: &str,
        header: Option<&str>,
        footer: Option<&str>,
    ) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::page_layout::set_header_footer(ws, header, footer)
    }

    /// Get the header and footer text for a sheet.
    pub fn get_header_footer(&self, sheet: &str) -> Result<(Option<String>, Option<String>)> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::page_layout::get_header_footer(ws))
    }

    /// Set print options on a sheet.
    pub fn set_print_options(
        &mut self,
        sheet: &str,
        grid_lines: Option<bool>,
        headings: Option<bool>,
        h_centered: Option<bool>,
        v_centered: Option<bool>,
    ) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::page_layout::set_print_options(ws, grid_lines, headings, h_centered, v_centered)
    }

    /// Get print options for a sheet.
    ///
    /// Returns `(grid_lines, headings, horizontal_centered, vertical_centered)`.
    #[allow(clippy::type_complexity)]
    pub fn get_print_options(
        &self,
        sheet: &str,
    ) -> Result<(Option<bool>, Option<bool>, Option<bool>, Option<bool>)> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::page_layout::get_print_options(ws))
    }

    /// Insert a horizontal page break before the given 1-based row.
    pub fn insert_page_break(&mut self, sheet: &str, row: u32) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::page_layout::insert_page_break(ws, row)
    }

    /// Remove a horizontal page break at the given 1-based row.
    pub fn remove_page_break(&mut self, sheet: &str, row: u32) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::page_layout::remove_page_break(ws, row)
    }

    /// Get all row page break positions (1-based row numbers).
    pub fn get_page_breaks(&self, sheet: &str) -> Result<Vec<u32>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::page_layout::get_page_breaks(ws))
    }

    /// Set a hyperlink on a cell.
    ///
    /// For external URLs and email links, a relationship entry is created in
    /// the worksheet's `.rels` file. Internal sheet references use only the
    /// `location` attribute without a relationship.
    ///
    /// `cell` is a cell or a top-left to bottom-right range in any A1
    /// spelling (`"b2"`, `"$B$2"`, `"$b2:c$3"`); it is stored in canonical
    /// form (`"B2"`, `"B2:C3"`) and replaces any link on the same cell or
    /// range. See [`crate::hyperlink::set_cell_hyperlink`] for the errors.
    pub fn set_cell_hyperlink(
        &mut self,
        sheet: &str,
        cell: &str,
        link: crate::hyperlink::HyperlinkType,
        display: Option<&str>,
        tooltip: Option<&str>,
    ) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        self.invalidate_streamed(sheet_idx);
        self.ensure_hydrated(sheet_idx)?;
        self.mark_sheet_dirty(sheet_idx);
        let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();
        let rels = self
            .worksheet_rels
            .entry(sheet_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        crate::hyperlink::set_cell_hyperlink(ws, rels, cell, &link, display, tooltip)
    }

    /// Get hyperlink information for a cell.
    ///
    /// Returns `None` if the cell has no hyperlink. `cell` matches the
    /// stored reference in any A1 spelling.
    pub fn get_cell_hyperlink(
        &self,
        sheet: &str,
        cell: &str,
    ) -> Result<Option<crate::hyperlink::HyperlinkInfo>> {
        let sheet_idx = self.sheet_index(sheet)?;
        let ws = self.worksheet_ref_by_index(sheet_idx)?;
        let empty_rels = Relationships {
            xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
            relationships: vec![],
        };
        let rels = self.worksheet_rels.get(&sheet_idx).unwrap_or(&empty_rels);
        crate::hyperlink::get_cell_hyperlink(ws, rels, cell)
    }

    /// Delete a hyperlink from a cell.
    ///
    /// Removes both the hyperlink element from the worksheet XML and any
    /// associated relationship entry. `cell` matches the stored reference
    /// in any A1 spelling.
    pub fn delete_cell_hyperlink(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        self.invalidate_streamed(sheet_idx);
        self.ensure_hydrated(sheet_idx)?;
        self.mark_sheet_dirty(sheet_idx);
        let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();
        let rels = self
            .worksheet_rels
            .entry(sheet_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        crate::hyperlink::delete_cell_hyperlink(ws, rels, cell)
    }

    /// Protect the workbook structure and/or windows.
    pub fn protect_workbook(&mut self, config: WorkbookProtectionConfig) {
        let password_hash = config.password.as_ref().map(|p| {
            let hash = crate::protection::legacy_password_hash(p);
            format!("{:04X}", hash)
        });
        self.workbook_xml.workbook_protection = Some(WorkbookProtection {
            workbook_password: password_hash,
            lock_structure: if config.lock_structure {
                Some(true)
            } else {
                None
            },
            lock_windows: if config.lock_windows {
                Some(true)
            } else {
                None
            },
            revisions_password: None,
            lock_revision: if config.lock_revision {
                Some(true)
            } else {
                None
            },
        });
    }

    /// Remove workbook protection.
    pub fn unprotect_workbook(&mut self) {
        self.workbook_xml.workbook_protection = None;
    }

    /// Check if the workbook is protected.
    pub fn is_workbook_protected(&self) -> bool {
        self.workbook_xml.workbook_protection.is_some()
    }

    /// Resolve a theme color by index (0-11) with optional tint.
    /// Returns the ARGB hex string (e.g. "FF4472C4") or None if the index is out of range.
    pub fn get_theme_color(&self, index: u32, tint: Option<f64>) -> Option<String> {
        crate::theme::resolve_theme_color(&self.theme_colors, index, tint)
    }

    /// Add or update a defined name in the workbook.
    ///
    /// If `scope` is `None`, the name is workbook-scoped (visible from all sheets).
    /// If `scope` is `Some(sheet_name)`, it is sheet-scoped using the sheet's 0-based index.
    /// If a name with the same name and scope already exists, its value and comment are updated.
    /// Returns `Error::InvalidDefinedName` when `value` is empty or whitespace, or
    /// when `name` matches a table name or display name in any letter case: tables
    /// and defined names share one namespace, whatever the scope.
    pub fn set_defined_name(
        &mut self,
        name: &str,
        value: &str,
        scope: Option<&str>,
        comment: Option<&str>,
    ) -> Result<()> {
        let dn_scope = self.resolve_defined_name_scope(scope)?;
        if self.table_name_taken(name) {
            return Err(Error::InvalidDefinedName(
                "defined name conflicts with a table name".into(),
            ));
        }
        crate::defined_names::set_defined_name(
            &mut self.workbook_xml,
            name,
            value,
            dn_scope,
            comment,
        )
    }

    /// True when `name` equals, ignoring case, the name or display name of a
    /// loaded or still-deferred table. Deferred tables are parsed, not
    /// hydrated, so the saved table parts stay untouched.
    fn table_name_taken(&self, name: &str) -> bool {
        let lower = name.to_lowercase();
        let matches = |table: &sheetkit_xml::table::TableXml| {
            table.name.to_lowercase() == lower || table.display_name.to_lowercase() == lower
        };
        if self.tables.iter().any(|(_, table, _)| matches(table)) {
            return true;
        }
        self.deferred_parts
            .entries(crate::workbook::aux::AuxCategory::Tables)
            .is_some_and(|entries| {
                entries.iter().any(|(_, bytes)| {
                    sheetkit_xml::table::parse_table_xml(&String::from_utf8_lossy(bytes))
                        .is_ok_and(|table| matches(&table))
                })
            })
    }

    /// Get a defined name by name and scope.
    ///
    /// If `scope` is `None`, looks for a workbook-scoped name.
    /// If `scope` is `Some(sheet_name)`, looks for a sheet-scoped name.
    /// Returns `None` if no matching defined name is found.
    pub fn get_defined_name(
        &self,
        name: &str,
        scope: Option<&str>,
    ) -> Result<Option<crate::defined_names::DefinedNameInfo>> {
        let dn_scope = self.resolve_defined_name_scope(scope)?;
        Ok(crate::defined_names::get_defined_name(
            &self.workbook_xml,
            name,
            dn_scope,
        ))
    }

    /// List all defined names in the workbook.
    pub fn get_all_defined_names(&self) -> Vec<crate::defined_names::DefinedNameInfo> {
        crate::defined_names::get_all_defined_names(&self.workbook_xml)
    }

    /// Delete a defined name by name and scope.
    ///
    /// Returns an error if the name does not exist for the given scope.
    pub fn delete_defined_name(&mut self, name: &str, scope: Option<&str>) -> Result<()> {
        let dn_scope = self.resolve_defined_name_scope(scope)?;
        crate::defined_names::delete_defined_name(&mut self.workbook_xml, name, dn_scope)
    }

    /// Protect a sheet with optional password and permission settings.
    ///
    /// Delegates to [`crate::sheet::protect_sheet`] after looking up the sheet.
    pub fn protect_sheet(
        &mut self,
        sheet: &str,
        config: &crate::sheet::SheetProtectionConfig,
    ) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::sheet::protect_sheet(ws, config)
    }

    /// Remove sheet protection.
    pub fn unprotect_sheet(&mut self, sheet: &str) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::sheet::unprotect_sheet(ws)
    }

    /// Check if a sheet is protected.
    pub fn is_sheet_protected(&self, sheet: &str) -> Result<bool> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::sheet::is_sheet_protected(ws))
    }

    /// Set sheet view display options (gridlines, formulas, zoom, view mode, etc.).
    ///
    /// Only non-`None` fields in the options struct are applied.
    pub fn set_sheet_view_options(
        &mut self,
        sheet: &str,
        opts: &crate::sheet::SheetViewOptions,
    ) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::sheet::set_sheet_view_options(ws, opts)
    }

    /// Get the current sheet view display options.
    pub fn get_sheet_view_options(&self, sheet: &str) -> Result<crate::sheet::SheetViewOptions> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::sheet::get_sheet_view_options(ws))
    }

    /// Set the visibility state of a sheet (Visible, Hidden, VeryHidden).
    ///
    /// At least one sheet must remain visible. Returns an error if hiding
    /// this sheet would leave no visible sheets.
    pub fn set_sheet_visibility(
        &mut self,
        sheet: &str,
        visibility: crate::sheet::SheetVisibility,
    ) -> Result<()> {
        let idx = self.sheet_index(sheet)?;

        if visibility != crate::sheet::SheetVisibility::Visible {
            let visible_count = self
                .workbook_xml
                .sheets
                .sheets
                .iter()
                .enumerate()
                .filter(|(i, entry)| {
                    if *i == idx {
                        return false;
                    }
                    crate::sheet::SheetVisibility::from_xml_str(entry.state.as_deref())
                        == crate::sheet::SheetVisibility::Visible
                })
                .count();
            if visible_count == 0 {
                return Err(Error::InvalidArgument(
                    "cannot hide the last visible sheet".to_string(),
                ));
            }
        }

        self.workbook_xml.sheets.sheets[idx].state = visibility.as_xml_str().map(|s| s.to_string());
        Ok(())
    }

    /// Get the visibility state of a sheet.
    pub fn get_sheet_visibility(&self, sheet: &str) -> Result<crate::sheet::SheetVisibility> {
        let idx = self.sheet_index(sheet)?;
        let entry = &self.workbook_xml.sheets.sheets[idx];
        Ok(crate::sheet::SheetVisibility::from_xml_str(
            entry.state.as_deref(),
        ))
    }

    /// Get the raw VBA project binary (`xl/vbaProject.bin`), if present.
    ///
    /// Returns `None` for standard `.xlsx` files (which have no VBA project).
    /// Returns `Some(bytes)` for `.xlsm` files that contain a VBA project.
    /// The raw bytes were admitted by the finite VBA input limit used when the
    /// workbook was opened.
    pub fn get_vba_project(&self) -> Option<&[u8]> {
        self.vba_blob.as_deref()
    }

    /// Extract VBA module source code from the workbook's VBA project.
    ///
    /// Parses the OLE/CFB container inside `xl/vbaProject.bin`, reads the
    /// `dir` stream for module metadata, and decompresses each module's
    /// source code.
    ///
    /// Returns `Ok(None)` if no VBA project is present.
    /// Returns `Ok(Some(project))` with the extracted modules and any warnings.
    /// Returns `Err` if the VBA project exists but is corrupt or unreadable.
    pub fn get_vba_modules(&self) -> Result<Option<crate::vba::VbaProject>> {
        self.get_vba_modules_with_limits(self.default_vba_limits())
    }

    /// Extract VBA modules using explicit parsing limits, validated for the
    /// workbook's trust level.
    pub fn get_vba_modules_with_limits(
        &self,
        limits: crate::vba::VbaLimits,
    ) -> Result<Option<crate::vba::VbaProject>> {
        match &self.vba_blob {
            None => Ok(None),
            Some(bin) => {
                let project = crate::vba::extract_vba_modules_for(bin, limits, self.trust())?;
                Ok(Some(project))
            }
        }
    }

    /// Hydrate form controls from VML bytes into `sheet_form_controls`.
    ///
    /// When a workbook is opened from a file, existing form controls are stored
    /// only as raw VML bytes in `sheet_vml`. This method parses the VML and
    /// populates `sheet_form_controls` so that add/delete/get operations work
    /// correctly on files with pre-existing controls.
    ///
    fn hydrate_form_controls(&mut self, idx: usize) {
        while self.sheet_form_controls.len() <= idx {
            self.sheet_form_controls.push(vec![]);
        }
        if !self.sheet_form_controls[idx].is_empty() {
            return;
        }
        if let Some(Some(vml_bytes)) = self.sheet_vml.get(idx) {
            let vml_str = String::from_utf8_lossy(vml_bytes);
            let parsed = crate::control::parse_form_control_configs(&vml_str);
            if !parsed.is_empty() {
                self.sheet_form_controls[idx] = parsed;
            }
        }
    }

    /// Add a form control to a sheet.
    ///
    /// The control is positioned at the cell specified in `config.cell`.
    /// Supported control types: Button, CheckBox, OptionButton, SpinButton,
    /// ScrollBar, GroupBox, Label.
    pub fn add_form_control(
        &mut self,
        sheet: &str,
        config: crate::control::FormControlConfig,
    ) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        config.validate()?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        self.sheet_form_controls[idx].push(config);
        self.sheet_controls_dirty[idx] = true;
        self.mark_sheet_dirty(idx);
        Ok(())
    }

    /// Get all form controls on a sheet.
    ///
    /// If the sheet has VML content from an opened file, form controls are
    /// hydrated from the VML first and then returned.
    pub fn get_form_controls(
        &mut self,
        sheet: &str,
    ) -> Result<Vec<crate::control::FormControlInfo>> {
        let idx = self.sheet_index(sheet)?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);

        let controls = &self.sheet_form_controls[idx];
        if !controls.is_empty() {
            let vml = crate::control::build_form_control_vml(controls, 1025);
            return Ok(crate::control::parse_form_controls(&vml));
        }

        Ok(vec![])
    }

    /// Delete a form control from a sheet by its 0-based index.
    pub fn delete_form_control(&mut self, sheet: &str, index: usize) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        if index >= self.sheet_form_controls[idx].len() {
            return Err(Error::InvalidArgument(format!(
                "form control index {index} out of bounds (sheet has {} controls)",
                self.sheet_form_controls[idx].len()
            )));
        }
        if let Some(Some(vml_bytes)) = self.sheet_vml.get(idx) {
            self.sheet_vml[idx] = crate::control::remove_form_control_shape(vml_bytes, index);
        }
        self.sheet_form_controls[idx].remove(index);
        self.sheet_controls_dirty[idx] = true;
        self.mark_sheet_dirty(idx);
        Ok(())
    }

    /// Resolve an optional sheet name to a [`DefinedNameScope`](crate::defined_names::DefinedNameScope).
    fn resolve_defined_name_scope(
        &self,
        scope: Option<&str>,
    ) -> Result<crate::defined_names::DefinedNameScope> {
        match scope {
            None => Ok(crate::defined_names::DefinedNameScope::Workbook),
            Some(sheet_name) => {
                let idx = self.sheet_index(sheet_name)?;
                Ok(crate::defined_names::DefinedNameScope::Sheet(idx as u32))
            }
        }
    }

    /// Render a worksheet to an SVG string.
    ///
    /// Produces a visual representation of the sheet's cells, styles, gridlines,
    /// and headers. The `options` parameter controls which sheet, range, and
    /// visual features to include.
    pub fn render_to_svg(&self, options: &crate::render::RenderOptions) -> Result<String> {
        self.render_to_svg_with_limits(options, self.default_traversal_limits())
    }

    /// Renders a worksheet using explicit dense traversal limits, validated
    /// for the workbook's trust level. The SVG size is also bounded by the
    /// workbook's SVG output limit (64 MiB for untrusted workbooks).
    pub fn render_to_svg_with_limits(
        &self,
        options: &crate::render::RenderOptions,
        limits: crate::traversal::TraversalLimits,
    ) -> Result<String> {
        let limits = limits.validate_for(self.trust())?;
        let ws = self.worksheet_ref(&options.sheet_name)?;
        crate::render::render_to_svg_with_theme_and_limits(
            ws,
            &self.sst_runtime,
            &self.stylesheet,
            &self.theme_colors,
            options,
            limits,
            self.limits.svg_output_bytes,
        )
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::workbook::open_options::{OpenOptions, ReadMode};
    use std::io::Read;
    use tempfile::TempDir;

    fn zip_part(buffer: &[u8], name: &str) -> Vec<u8> {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
        let mut bytes = Vec::new();
        archive
            .by_name(name)
            .unwrap()
            .read_to_end(&mut bytes)
            .unwrap();
        bytes
    }

    fn zip_entry_count(buffer: &[u8], name: &str) -> usize {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
        (0..archive.len())
            .filter(|index| archive.by_index(*index).unwrap().name() == name)
            .count()
    }

    fn with_unrelated_vml_shape(vml: Vec<u8>) -> Vec<u8> {
        let mut vml = String::from_utf8(vml).unwrap();
        let close_pos = vml.rfind("</xml>").unwrap();
        vml.insert_str(
            close_pos,
            " <v:shape id=\"unrelated-shape\" type=\"#_x0000_t75\">\n\
              <x:ClientData ObjectType=\"Pict\"/>\n\
             </v:shape>\n",
        );
        vml.into_bytes()
    }

    #[test]
    fn test_workbook_add_data_validation() {
        let mut wb = Workbook::new();
        let config =
            crate::validation::DataValidationConfig::dropdown("A1:A100", &["Yes", "No", "Maybe"]);
        wb.add_data_validation("Sheet1", &config).unwrap();

        let validations = wb.get_data_validations("Sheet1").unwrap();
        assert_eq!(validations.len(), 1);
        assert_eq!(validations[0].sqref, "A1:A100");
    }

    #[test]
    fn test_workbook_remove_data_validation() {
        let mut wb = Workbook::new();
        let config1 = crate::validation::DataValidationConfig::dropdown("A1:A100", &["Yes", "No"]);
        let config2 = crate::validation::DataValidationConfig::whole_number("B1:B100", 1, 100);
        wb.add_data_validation("Sheet1", &config1).unwrap();
        wb.add_data_validation("Sheet1", &config2).unwrap();

        wb.remove_data_validation("Sheet1", "A1:A100").unwrap();

        let validations = wb.get_data_validations("Sheet1").unwrap();
        assert_eq!(validations.len(), 1);
        assert_eq!(validations[0].sqref, "B1:B100");
    }

    #[test]
    fn test_workbook_data_validation_sheet_not_found() {
        let mut wb = Workbook::new();
        let config = crate::validation::DataValidationConfig::dropdown("A1:A100", &["Yes", "No"]);
        let result = wb.add_data_validation("NoSheet", &config);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_data_validation_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("validation_roundtrip.xlsx");

        let mut wb = Workbook::new();
        let config =
            crate::validation::DataValidationConfig::dropdown("A1:A50", &["Red", "Blue", "Green"]);
        wb.add_data_validation("Sheet1", &config).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let validations = wb2.get_data_validations("Sheet1").unwrap();
        assert_eq!(validations.len(), 1);
        assert_eq!(validations[0].sqref, "A1:A50");
        assert_eq!(
            validations[0].validation_type,
            crate::validation::ValidationType::List
        );
    }

    #[test]
    fn test_workbook_add_comment() {
        let mut wb = Workbook::new();
        let config = crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Test comment".to_string(),
        };
        wb.add_comment("Sheet1", &config).unwrap();

        let comments = wb.get_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].cell, "A1");
        assert_eq!(comments[0].author, "Alice");
        assert_eq!(comments[0].text, "Test comment");
    }

    #[test]
    fn test_workbook_remove_comment() {
        let mut wb = Workbook::new();
        let config = crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Test comment".to_string(),
        };
        wb.add_comment("Sheet1", &config).unwrap();
        wb.remove_comment("Sheet1", "A1").unwrap();

        let comments = wb.get_comments("Sheet1").unwrap();
        assert!(comments.is_empty());
    }

    #[test]
    fn test_remove_missing_comment_preserves_clean_worksheet_bytes() {
        let mut workbook = Workbook::new();
        workbook
            .add_comment(
                "Sheet1",
                &crate::comment::CommentConfig {
                    cell: "A1".to_string(),
                    author: "Author".to_string(),
                    text: "Existing comment".to_string(),
                },
            )
            .unwrap();
        let original = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new().read_mode(ReadMode::Eager);
        let mut opened = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
        let sheet_path = "xl/worksheets/sheet1.xml";
        let vml_path = "xl/drawings/vmlDrawing1.vml";
        let rels_path = "xl/worksheets/_rels/sheet1.xml.rels";
        let raw_sheet = zip_part(&original, sheet_path);
        let raw_vml = zip_part(&original, vml_path);
        let raw_rels = zip_part(&original, rels_path);

        opened.remove_comment("Sheet1", "B2").unwrap();
        let saved = opened.save_to_buffer().unwrap();

        assert!(!opened.is_sheet_dirty(0));
        assert_eq!(zip_part(&saved, sheet_path), raw_sheet);
        assert_eq!(zip_part(&saved, vml_path), raw_vml);
        assert_eq!(zip_part(&saved, rels_path), raw_rels);
        assert_eq!(zip_entry_count(&saved, vml_path), 1);
    }

    #[test]
    fn test_workbook_multiple_comments() {
        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Alice".to_string(),
                text: "First".to_string(),
            },
        )
        .unwrap();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "B2".to_string(),
                author: "Bob".to_string(),
                text: "Second".to_string(),
            },
        )
        .unwrap();

        let comments = wb.get_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 2);
    }

    #[test]
    fn test_workbook_comment_sheet_not_found() {
        let mut wb = Workbook::new();
        let config = crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Test".to_string(),
        };
        let result = wb.add_comment("NoSheet", &config);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_comment_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("comment_roundtrip.xlsx");

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "A saved comment".to_string(),
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        // Verify the comments XML was written to the ZIP.
        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(
            archive.by_name("xl/comments1.xml").is_ok(),
            "comments1.xml should be present in the ZIP"
        );
    }

    #[test]
    fn test_workbook_comment_roundtrip_open() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("comment_roundtrip_open.xlsx");

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Persist me".to_string(),
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        let mut wb2 = Workbook::open(&path).unwrap();
        let comments = wb2.get_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].cell, "A1");
        assert_eq!(comments[0].author, "Author");
        assert_eq!(comments[0].text, "Persist me");
    }

    #[test]
    fn test_workbook_comment_produces_vml_part() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("comment_vml.xlsx");

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "B3".to_string(),
                author: "Tester".to_string(),
                text: "VML check".to_string(),
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(
            archive.by_name("xl/drawings/vmlDrawing1.vml").is_ok(),
            "vmlDrawing1.vml should be present in the ZIP"
        );

        // Verify the VML content references the correct cell.
        let mut vml_data = Vec::new();
        archive
            .by_name("xl/drawings/vmlDrawing1.vml")
            .unwrap()
            .read_to_end(&mut vml_data)
            .unwrap();
        let vml_str = String::from_utf8(vml_data).unwrap();
        assert!(vml_str.contains("<x:Row>2</x:Row>"));
        assert!(vml_str.contains("<x:Column>1</x:Column>"));
        assert!(vml_str.contains("ObjectType=\"Note\""));
    }

    #[test]
    fn test_workbook_comment_vml_roundtrip_open() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("comment_vml_roundtrip.xlsx");

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Roundtrip VML".to_string(),
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        // Reopen and re-save.
        let wb2 = Workbook::open(&path).unwrap();
        let path2 = dir.path().join("comment_vml_roundtrip2.xlsx");
        wb2.save(&path2).unwrap();

        // Verify VML part is preserved through the round-trip.
        let file = std::fs::File::open(&path2).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(archive.by_name("xl/drawings/vmlDrawing1.vml").is_ok());

        // Comments should still be readable.
        let mut wb3 = Workbook::open(&path2).unwrap();
        let comments = wb3.get_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].text, "Roundtrip VML");
    }

    #[test]
    fn test_lazy_vml_mutations_preserve_comments_controls_and_unrelated_shapes() {
        use crate::workbook::aux::AuxCategory;

        let mut original = Workbook::new();
        original
            .add_comment(
                "Sheet1",
                &crate::comment::CommentConfig {
                    cell: "A1".to_string(),
                    author: "Author".to_string(),
                    text: "Existing comment".to_string(),
                },
            )
            .unwrap();
        original
            .add_form_control(
                "Sheet1",
                crate::control::FormControlConfig::button("C1", "Existing control"),
            )
            .unwrap();
        let source = original.save_to_buffer().unwrap();

        let options = OpenOptions::new().read_mode(ReadMode::Lazy);
        let mut opened = Workbook::open_from_buffer_with_options(&source, &options).unwrap();
        let vml_path = "xl/drawings/vmlDrawing1.vml";
        let vml = opened
            .deferred_parts
            .remove_path(AuxCategory::Vml, vml_path)
            .unwrap();
        assert!(opened
            .deferred_parts
            .insert(vml_path.to_string(), with_unrelated_vml_shape(vml)));

        opened
            .add_comment(
                "Sheet1",
                &crate::comment::CommentConfig {
                    cell: "B2".to_string(),
                    author: "Author".to_string(),
                    text: "Added comment".to_string(),
                },
            )
            .unwrap();
        opened
            .add_form_control(
                "Sheet1",
                crate::control::FormControlConfig::checkbox("D2", "Added control"),
            )
            .unwrap();

        let saved = opened.save_to_buffer().unwrap();
        let vml = String::from_utf8(zip_part(&saved, vml_path)).unwrap();
        assert!(vml.contains("id=\"unrelated-shape\""));
        assert_eq!(vml.matches("ObjectType=\"Note\"").count(), 2);
        assert_eq!(vml.matches("ObjectType=\"Button\"").count(), 1);
        assert_eq!(vml.matches("ObjectType=\"Checkbox\"").count(), 1);
        assert_eq!(zip_entry_count(&saved, vml_path), 1);
        assert_eq!(
            zip_entry_count(&saved, "xl/worksheets/_rels/sheet1.xml.rels"),
            1
        );

        let mut reopened = Workbook::open_from_buffer_with_options(&saved, &options).unwrap();
        assert_eq!(reopened.get_comments("Sheet1").unwrap().len(), 2);
        assert_eq!(reopened.get_form_controls("Sheet1").unwrap().len(), 2);
    }

    #[test]
    fn test_lazy_form_control_mutation_preserves_custom_dimensions_and_style() {
        use crate::workbook::aux::AuxCategory;

        let mut original = Workbook::new();
        let mut button = crate::control::FormControlConfig::button("B2", "Custom");
        button.width = Some(200.0);
        button.height = Some(40.0);
        button.three_d = Some(false);
        original.add_form_control("Sheet1", button).unwrap();
        let source = original.save_to_buffer().unwrap();

        let options = OpenOptions::new().read_mode(ReadMode::Lazy);
        let mut opened = Workbook::open_from_buffer_with_options(&source, &options).unwrap();
        let vml_path = "xl/drawings/vmlDrawing1.vml";
        let vml = opened
            .deferred_parts
            .remove_path(AuxCategory::Vml, vml_path)
            .unwrap();
        let vml = String::from_utf8(vml)
            .unwrap()
            .replace(
                "<x:Anchor>1, 15, 1, 10, 5, 186, 3, 181</x:Anchor>",
                "<x:Anchor>1, 100, 1, 50, 5, 200, 3, 200</x:Anchor>",
            )
            .replace(
                "<v:fill color2=\"buttonFace\" o:detectmouseclick=\"t\"/>",
                "<v:fill color2=\"buttonFace\" o:detectmouseclick=\"t\" opacity=\"50%\"/>",
            );
        assert!(opened
            .deferred_parts
            .insert(vml_path.to_string(), vml.into_bytes()));
        let (_, control_property) = opened
            .unknown_parts
            .iter_mut()
            .find(|(path, _)| path.starts_with("xl/ctrlProps/ctrlProp"))
            .unwrap();
        *control_property = String::from_utf8(control_property.clone())
            .unwrap()
            .replace(
                "<x14:formControlPr ",
                "<x14:formControlPr customFlag=\"keep\" ",
            )
            .into_bytes();
        opened
            .add_form_control(
                "Sheet1",
                crate::control::FormControlConfig::checkbox("D2", "Added"),
            )
            .unwrap();
        let saved = opened.save_to_buffer().unwrap();
        let vml = String::from_utf8(zip_part(&saved, vml_path)).unwrap();
        let controls = crate::control::parse_form_control_configs(&vml);

        assert_eq!(controls.len(), 2);
        assert!(vml.contains("<x:Anchor>1, 100, 1, 50, 5, 200, 3, 200</x:Anchor>"));
        assert!(vml.contains("opacity=\"50%\""));
        assert_eq!(controls[0].three_d, Some(false));
        assert!(vml.contains("<x:NoThreeD/>"));
        let control_property =
            String::from_utf8(zip_part(&saved, "xl/ctrlProps/ctrlProp1.xml")).unwrap();
        assert!(control_property.contains("customFlag=\"keep\""));
    }

    #[test]
    fn test_workbook_comment_vml_legacy_drawing_ref() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("comment_vml_legacy_ref.xlsx");

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "C5".to_string(),
                author: "Author".to_string(),
                text: "Legacy drawing test".to_string(),
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        // Verify the worksheet XML contains a legacyDrawing element.
        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        let mut ws_data = Vec::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_end(&mut ws_data)
            .unwrap();
        let ws_str = String::from_utf8(ws_data).unwrap();
        assert!(
            ws_str.contains("legacyDrawing"),
            "worksheet should contain legacyDrawing element"
        );
    }

    #[test]
    fn test_workbook_comment_vml_cleanup_on_last_remove() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("comment_vml_cleanup.xlsx");

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Will be removed".to_string(),
            },
        )
        .unwrap();
        wb.remove_comment("Sheet1", "A1").unwrap();
        wb.save(&path).unwrap();

        // Verify no VML part when all comments are removed.
        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(
            archive.by_name("xl/drawings/vmlDrawing1.vml").is_err(),
            "vmlDrawing1.vml should not be present when there are no comments"
        );
    }

    #[test]
    fn test_workbook_multiple_comments_vml() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("multi_comment_vml.xlsx");

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Alice".to_string(),
                text: "First".to_string(),
            },
        )
        .unwrap();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "D10".to_string(),
                author: "Bob".to_string(),
                text: "Second".to_string(),
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        let mut vml_data = Vec::new();
        archive
            .by_name("xl/drawings/vmlDrawing1.vml")
            .unwrap()
            .read_to_end(&mut vml_data)
            .unwrap();
        let vml_str = String::from_utf8(vml_data).unwrap();
        // Should have two shapes.
        assert!(vml_str.contains("_x0000_s1025"));
        assert!(vml_str.contains("_x0000_s1026"));
    }

    #[test]
    fn test_workbook_set_auto_filter() {
        let mut wb = Workbook::new();
        wb.set_auto_filter("Sheet1", "A1:D10").unwrap();

        let ws = wb.worksheet_ref("Sheet1").unwrap();
        assert!(ws.auto_filter.is_some());
        assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A1:D10");
    }

    #[test]
    fn test_workbook_remove_auto_filter() {
        let mut wb = Workbook::new();
        wb.set_auto_filter("Sheet1", "A1:D10").unwrap();
        wb.remove_auto_filter("Sheet1").unwrap();

        let ws = wb.worksheet_ref("Sheet1").unwrap();
        assert!(ws.auto_filter.is_none());
    }

    #[test]
    fn test_workbook_auto_filter_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.set_auto_filter("NoSheet", "A1:D10");
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_auto_filter_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("autofilter_roundtrip.xlsx");

        let mut wb = Workbook::new();
        wb.set_auto_filter("Sheet1", "A1:C50").unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let ws = wb2.worksheet_ref("Sheet1").unwrap();
        assert!(ws.auto_filter.is_some());
        assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A1:C50");
    }

    #[test]
    fn test_protect_unprotect_workbook() {
        let mut wb = Workbook::new();
        assert!(!wb.is_workbook_protected());

        wb.protect_workbook(crate::protection::WorkbookProtectionConfig {
            password: None,
            lock_structure: true,
            lock_windows: false,
            lock_revision: false,
        });
        assert!(wb.is_workbook_protected());

        wb.unprotect_workbook();
        assert!(!wb.is_workbook_protected());
    }

    #[test]
    fn test_protect_workbook_with_password() {
        let mut wb = Workbook::new();
        wb.protect_workbook(crate::protection::WorkbookProtectionConfig {
            password: Some("secret".to_string()),
            lock_structure: true,
            lock_windows: false,
            lock_revision: false,
        });

        let prot = wb.workbook_xml.workbook_protection.as_ref().unwrap();
        assert!(prot.workbook_password.is_some());
        let hash_str = prot.workbook_password.as_ref().unwrap();
        // Should be a 4-character uppercase hex string
        assert_eq!(hash_str.len(), 4);
        assert!(hash_str.chars().all(|c| c.is_ascii_hexdigit()));
        assert_eq!(prot.lock_structure, Some(true));
    }

    #[test]
    fn test_protect_workbook_structure_only() {
        let mut wb = Workbook::new();
        wb.protect_workbook(crate::protection::WorkbookProtectionConfig {
            password: None,
            lock_structure: true,
            lock_windows: false,
            lock_revision: false,
        });

        let prot = wb.workbook_xml.workbook_protection.as_ref().unwrap();
        assert!(prot.workbook_password.is_none());
        assert_eq!(prot.lock_structure, Some(true));
        assert!(prot.lock_windows.is_none());
        assert!(prot.lock_revision.is_none());
    }

    #[test]
    fn test_protect_workbook_save_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("protected.xlsx");

        let mut wb = Workbook::new();
        wb.protect_workbook(crate::protection::WorkbookProtectionConfig {
            password: Some("hello".to_string()),
            lock_structure: true,
            lock_windows: true,
            lock_revision: false,
        });
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert!(wb2.is_workbook_protected());
        let prot = wb2.workbook_xml.workbook_protection.as_ref().unwrap();
        assert!(prot.workbook_password.is_some());
        assert_eq!(prot.lock_structure, Some(true));
        assert_eq!(prot.lock_windows, Some(true));
    }

    #[test]
    fn test_is_workbook_protected() {
        let wb = Workbook::new();
        assert!(!wb.is_workbook_protected());

        let mut wb2 = Workbook::new();
        wb2.protect_workbook(crate::protection::WorkbookProtectionConfig {
            password: None,
            lock_structure: false,
            lock_windows: false,
            lock_revision: false,
        });
        // Even with no locks, the protection element is present
        assert!(wb2.is_workbook_protected());
    }

    #[test]
    fn test_unprotect_already_unprotected() {
        let mut wb = Workbook::new();
        assert!(!wb.is_workbook_protected());
        // Should be a no-op, not panic
        wb.unprotect_workbook();
        assert!(!wb.is_workbook_protected());
    }

    #[test]
    fn test_set_and_get_external_hyperlink() {
        use crate::hyperlink::HyperlinkType;

        let mut wb = Workbook::new();
        wb.set_cell_hyperlink(
            "Sheet1",
            "A1",
            HyperlinkType::External("https://example.com".to_string()),
            Some("Example"),
            Some("Visit Example"),
        )
        .unwrap();

        let info = wb.get_cell_hyperlink("Sheet1", "A1").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::External("https://example.com".to_string())
        );
        assert_eq!(info.display, Some("Example".to_string()));
        assert_eq!(info.tooltip, Some("Visit Example".to_string()));
    }

    #[test]
    fn test_set_and_get_internal_hyperlink() {
        use crate::hyperlink::HyperlinkType;

        let mut wb = Workbook::new();
        wb.new_sheet("Data").unwrap();
        wb.set_cell_hyperlink(
            "Sheet1",
            "B2",
            HyperlinkType::Internal("Data!A1".to_string()),
            Some("Go to Data"),
            None,
        )
        .unwrap();

        let info = wb.get_cell_hyperlink("Sheet1", "B2").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::Internal("Data!A1".to_string())
        );
        assert_eq!(info.display, Some("Go to Data".to_string()));
    }

    #[test]
    fn test_set_and_get_email_hyperlink() {
        use crate::hyperlink::HyperlinkType;

        let mut wb = Workbook::new();
        wb.set_cell_hyperlink(
            "Sheet1",
            "C3",
            HyperlinkType::Email("mailto:user@example.com".to_string()),
            None,
            None,
        )
        .unwrap();

        let info = wb.get_cell_hyperlink("Sheet1", "C3").unwrap().unwrap();
        assert_eq!(
            info.link_type,
            HyperlinkType::Email("mailto:user@example.com".to_string())
        );
    }

    #[test]
    fn test_delete_hyperlink_via_workbook() {
        use crate::hyperlink::HyperlinkType;

        let mut wb = Workbook::new();
        wb.set_cell_hyperlink(
            "Sheet1",
            "A1",
            HyperlinkType::External("https://example.com".to_string()),
            None,
            None,
        )
        .unwrap();

        wb.delete_cell_hyperlink("Sheet1", "A1").unwrap();

        let info = wb.get_cell_hyperlink("Sheet1", "A1").unwrap();
        assert!(info.is_none());
    }

    #[test]
    fn test_whole_column_conditional_format_round_trips_and_deletes() {
        use crate::conditional::{ConditionalFormatRule, ConditionalFormatType};

        let rule = ConditionalFormatRule {
            rule_type: ConditionalFormatType::ContainsText {
                text: "x".to_string(),
            },
            format: None,
            priority: None,
            stop_if_true: false,
        };
        let mut wb = Workbook::new();
        wb.set_conditional_format("Sheet1", "A:A", std::slice::from_ref(&rule))
            .unwrap();
        wb.set_conditional_format("Sheet1", "2:2", std::slice::from_ref(&rule))
            .unwrap();
        // A block written by another producer in the short form.
        wb.worksheet_mut_by_index(0)
            .unwrap()
            .conditional_formatting
            .push(sheetkit_xml::worksheet::ConditionalFormatting {
                sqref: "C:C".to_string(),
                cf_rules: vec![],
            });
        let buffer = wb.save_to_buffer().unwrap();

        for mode in [ReadMode::Eager, ReadMode::Lazy] {
            let options = OpenOptions::new().read_mode(mode);
            let mut wb = Workbook::open_from_buffer_with_options(&buffer, &options).unwrap();
            let sqrefs: Vec<String> = wb
                .get_conditional_formats("Sheet1")
                .unwrap()
                .into_iter()
                .map(|(sqref, _)| sqref)
                .collect();
            assert_eq!(sqrefs, vec!["A1:A1048576", "A2:XFD2", "C:C"]);
            wb.delete_conditional_format("Sheet1", "A:A").unwrap();
            wb.delete_conditional_format("Sheet1", "C:C").unwrap();
            wb.delete_conditional_format("Sheet1", "A2:XFD2").unwrap();
            assert!(wb.get_conditional_formats("Sheet1").unwrap().is_empty());
        }
    }

    #[test]
    fn test_hyperlink_references_are_normalized_through_save() {
        use crate::hyperlink::HyperlinkType;

        let mut wb = Workbook::new();
        let link = HyperlinkType::External("https://example.com".to_string());
        wb.set_cell_hyperlink("Sheet1", "$b$2", link.clone(), None, None)
            .unwrap();
        let buffer = wb.save_to_buffer().unwrap();
        let sheet = String::from_utf8(zip_part(&buffer, "xl/worksheets/sheet1.xml")).unwrap();
        assert!(sheet.contains("ref=\"B2\""), "{sheet}");
        let mut wb = Workbook::open_from_buffer(&buffer).unwrap();
        let info = wb.get_cell_hyperlink("Sheet1", "b2").unwrap().unwrap();
        assert_eq!(info.link_type, link);
        wb.delete_cell_hyperlink("Sheet1", "B$2").unwrap();
        assert!(wb.get_cell_hyperlink("Sheet1", "B2").unwrap().is_none());
    }

    #[test]
    fn test_hyperlink_roundtrip_save_open() {
        use crate::hyperlink::HyperlinkType;

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("hyperlink.xlsx");

        let mut wb = Workbook::new();
        wb.set_cell_hyperlink(
            "Sheet1",
            "A1",
            HyperlinkType::External("https://rust-lang.org".to_string()),
            Some("Rust"),
            Some("Rust Homepage"),
        )
        .unwrap();
        wb.set_cell_hyperlink(
            "Sheet1",
            "B1",
            HyperlinkType::Internal("Sheet1!C1".to_string()),
            Some("Go to C1"),
            None,
        )
        .unwrap();
        wb.set_cell_hyperlink(
            "Sheet1",
            "C1",
            HyperlinkType::Email("mailto:hello@example.com".to_string()),
            Some("Email"),
            None,
        )
        .unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();

        // External link roundtrip.
        let a1 = wb2.get_cell_hyperlink("Sheet1", "A1").unwrap().unwrap();
        assert_eq!(
            a1.link_type,
            HyperlinkType::External("https://rust-lang.org".to_string())
        );
        assert_eq!(a1.display, Some("Rust".to_string()));
        assert_eq!(a1.tooltip, Some("Rust Homepage".to_string()));

        // Internal link roundtrip.
        let b1 = wb2.get_cell_hyperlink("Sheet1", "B1").unwrap().unwrap();
        assert_eq!(
            b1.link_type,
            HyperlinkType::Internal("Sheet1!C1".to_string())
        );
        assert_eq!(b1.display, Some("Go to C1".to_string()));

        // Email link roundtrip.
        let c1 = wb2.get_cell_hyperlink("Sheet1", "C1").unwrap().unwrap();
        assert_eq!(
            c1.link_type,
            HyperlinkType::Email("mailto:hello@example.com".to_string())
        );
        assert_eq!(c1.display, Some("Email".to_string()));
    }

    #[test]
    fn test_hyperlink_on_nonexistent_sheet() {
        use crate::hyperlink::HyperlinkType;

        let mut wb = Workbook::new();
        let result = wb.set_cell_hyperlink(
            "NoSheet",
            "A1",
            HyperlinkType::External("https://example.com".to_string()),
            None,
            None,
        );
        assert!(result.is_err());
    }

    #[test]
    fn test_set_defined_name_workbook_scope() {
        let mut wb = Workbook::new();
        wb.set_defined_name("SalesData", "Sheet1!$A$1:$D$10", None, None)
            .unwrap();

        let info = wb.get_defined_name("SalesData", None).unwrap().unwrap();
        assert_eq!(info.name, "SalesData");
        assert_eq!(info.value, "Sheet1!$A$1:$D$10");
        assert_eq!(info.scope, crate::defined_names::DefinedNameScope::Workbook);
        assert!(info.comment.is_none());
    }

    #[test]
    fn test_set_defined_name_sheet_scope() {
        let mut wb = Workbook::new();
        wb.set_defined_name("LocalRange", "Sheet1!$B$2:$C$5", Some("Sheet1"), None)
            .unwrap();

        let info = wb
            .get_defined_name("LocalRange", Some("Sheet1"))
            .unwrap()
            .unwrap();
        assert_eq!(info.name, "LocalRange");
        assert_eq!(info.value, "Sheet1!$B$2:$C$5");
        assert_eq!(info.scope, crate::defined_names::DefinedNameScope::Sheet(0));
    }

    #[test]
    fn test_update_existing_defined_name() {
        let mut wb = Workbook::new();
        wb.set_defined_name("DataRange", "Sheet1!$A$1:$A$10", None, None)
            .unwrap();

        wb.set_defined_name("DataRange", "Sheet1!$A$1:$A$50", None, Some("Updated"))
            .unwrap();

        let all = wb.get_all_defined_names();
        assert_eq!(all.len(), 1, "should not duplicate the entry");
        assert_eq!(all[0].value, "Sheet1!$A$1:$A$50");
        assert_eq!(all[0].comment, Some("Updated".to_string()));
    }

    #[test]
    fn test_get_all_defined_names() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();

        wb.set_defined_name("Alpha", "Sheet1!$A$1", None, None)
            .unwrap();
        wb.set_defined_name("Beta", "Sheet1!$B$1", Some("Sheet1"), None)
            .unwrap();
        wb.set_defined_name("Gamma", "Sheet2!$C$1", Some("Sheet2"), None)
            .unwrap();

        let all = wb.get_all_defined_names();
        assert_eq!(all.len(), 3);
        assert_eq!(all[0].name, "Alpha");
        assert_eq!(all[1].name, "Beta");
        assert_eq!(all[2].name, "Gamma");
    }

    #[test]
    fn test_delete_defined_name() {
        let mut wb = Workbook::new();
        wb.set_defined_name("ToDelete", "Sheet1!$A$1", None, None)
            .unwrap();
        assert!(wb.get_defined_name("ToDelete", None).unwrap().is_some());

        wb.delete_defined_name("ToDelete", None).unwrap();
        assert!(wb.get_defined_name("ToDelete", None).unwrap().is_none());
    }

    #[test]
    fn test_delete_nonexistent_defined_name_returns_error() {
        let mut wb = Workbook::new();
        let result = wb.delete_defined_name("Ghost", None);
        assert!(result.is_err());
        assert!(result.unwrap_err().to_string().contains("Ghost"));
    }

    #[test]
    fn test_defined_name_sheet_scope_requires_existing_sheet() {
        let mut wb = Workbook::new();
        let result = wb.set_defined_name("TestName", "Sheet1!$A$1", Some("NonExistent"), None);
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_defined_name_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("defined_names.xlsx");

        let mut wb = Workbook::new();
        wb.set_defined_name("Revenue", "Sheet1!$E$1:$E$100", None, Some("Total revenue"))
            .unwrap();
        wb.set_defined_name("LocalName", "Sheet1!$A$1", Some("Sheet1"), None)
            .unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let all = wb2.get_all_defined_names();
        assert_eq!(all.len(), 2);
        assert_eq!(all[0].name, "Revenue");
        assert_eq!(all[0].value, "Sheet1!$E$1:$E$100");
        assert_eq!(all[0].comment, Some("Total revenue".to_string()));
        assert_eq!(all[1].name, "LocalName");
        assert_eq!(all[1].value, "Sheet1!$A$1");
        assert_eq!(
            all[1].scope,
            crate::defined_names::DefinedNameScope::Sheet(0)
        );
    }

    #[test]
    fn test_protect_sheet_via_workbook() {
        let mut wb = Workbook::new();
        let config = crate::sheet::SheetProtectionConfig::default();
        wb.protect_sheet("Sheet1", &config).unwrap();

        assert!(wb.is_sheet_protected("Sheet1").unwrap());
    }

    #[test]
    fn test_unprotect_sheet_via_workbook() {
        let mut wb = Workbook::new();
        let config = crate::sheet::SheetProtectionConfig::default();
        wb.protect_sheet("Sheet1", &config).unwrap();
        assert!(wb.is_sheet_protected("Sheet1").unwrap());

        wb.unprotect_sheet("Sheet1").unwrap();
        assert!(!wb.is_sheet_protected("Sheet1").unwrap());
    }

    #[test]
    fn test_protect_sheet_nonexistent_returns_error() {
        let mut wb = Workbook::new();
        let config = crate::sheet::SheetProtectionConfig::default();
        let result = wb.protect_sheet("NoSuchSheet", &config);
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_is_sheet_protected_nonexistent_returns_error() {
        let wb = Workbook::new();
        let result = wb.is_sheet_protected("NoSuchSheet");
        assert!(result.is_err());
    }

    #[test]
    fn test_protect_sheet_with_password_and_permissions() {
        let mut wb = Workbook::new();
        let config = crate::sheet::SheetProtectionConfig {
            password: Some("secret".to_string()),
            format_cells: true,
            insert_rows: true,
            sort: true,
            ..crate::sheet::SheetProtectionConfig::default()
        };
        wb.protect_sheet("Sheet1", &config).unwrap();
        assert!(wb.is_sheet_protected("Sheet1").unwrap());
    }

    #[test]
    fn test_sheet_protection_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("sheet_protection.xlsx");

        let mut wb = Workbook::new();
        let config = crate::sheet::SheetProtectionConfig {
            password: Some("pass".to_string()),
            format_cells: true,
            ..crate::sheet::SheetProtectionConfig::default()
        };
        wb.protect_sheet("Sheet1", &config).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert!(wb2.is_sheet_protected("Sheet1").unwrap());
    }

    #[test]
    fn test_add_table() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        let config = TableConfig {
            name: "Sales".to_string(),
            display_name: "Sales".to_string(),
            range: "A1:C5".to_string(),
            columns: vec![
                TableColumn {
                    name: "Product".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Quantity".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Price".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            show_header_row: true,
            style_name: Some("TableStyleMedium2".to_string()),
            auto_filter: true,
            ..TableConfig::default()
        };
        wb.add_table("Sheet1", &config).unwrap();

        let tables = wb.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].name, "Sales");
        assert_eq!(tables[0].display_name, "Sales");
        assert_eq!(tables[0].range, "A1:C5");
        assert_eq!(tables[0].columns, vec!["Product", "Quantity", "Price"]);
        assert!(tables[0].auto_filter);
        assert!(tables[0].show_header_row);
        assert_eq!(tables[0].style_name, Some("TableStyleMedium2".to_string()));
    }

    #[test]
    fn test_add_table_skips_unknown_and_content_type_reserved_paths() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        wb.unknown_parts
            .push(("xl/tables/table1.xml".to_string(), b"opaque".to_vec()));
        wb.content_types.overrides.push(ContentTypeOverride {
            part_name: "/xl/tables/table2.xml".to_string(),
            content_type: mime_types::TABLE.to_string(),
        });
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "ReservedSafe".to_string(),
                display_name: "ReservedSafe".to_string(),
                range: "A1:A2".to_string(),
                columns: vec![TableColumn {
                    name: "Value".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                ..TableConfig::default()
            },
        )
        .unwrap();

        assert_eq!(wb.tables[0].0, "xl/tables/table3.xml");
    }

    #[test]
    fn test_add_table_duplicate_name_error() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        let config = TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:A5".to_string(),
            columns: vec![TableColumn {
                name: "Col".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        };
        wb.add_table("Sheet1", &config).unwrap();
        let result = wb.add_table("Sheet1", &config);
        assert!(matches!(
            result.unwrap_err(),
            Error::TableAlreadyExists { .. }
        ));
    }

    #[test]
    fn test_add_table_invalid_config() {
        use crate::table::TableConfig;

        let mut wb = Workbook::new();
        let config = TableConfig {
            name: String::new(),
            range: "A1:B5".to_string(),
            ..TableConfig::default()
        };
        assert!(wb.add_table("Sheet1", &config).is_err());
    }

    #[test]
    fn test_add_table_rejects_column_count_mismatch_without_mutation() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "existing").unwrap();
        let config = TableConfig {
            name: "Mismatch".to_string(),
            display_name: "Mismatch".to_string(),
            range: "A1:B2".to_string(),
            columns: vec![TableColumn {
                name: "Only column".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        };

        let error = wb.add_table("Sheet1", &config).unwrap_err();

        assert!(matches!(error, Error::InvalidArgument(_)));
        assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 0);
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("existing".to_string())
        );
        assert_eq!(wb.get_cell_value("Sheet1", "B1").unwrap(), CellValue::Empty);
    }

    #[test]
    fn test_add_table_writes_header_cells_and_roundtrips() {
        use crate::table::{TableColumn, TableConfig};

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("table_headers.xlsx");
        let mut wb = Workbook::new();
        let config = TableConfig {
            name: "Sales".to_string(),
            display_name: "Sales".to_string(),
            range: "B3:C5".to_string(),
            columns: vec![
                TableColumn {
                    name: "Product".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Quantity".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        };

        wb.add_table("Sheet1", &config).unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", "B3").unwrap(),
            CellValue::String("Product".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "C3").unwrap(),
            CellValue::String("Quantity".to_string())
        );

        wb.save(&path).unwrap();
        let wb = Workbook::open(&path).unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", "B3").unwrap(),
            CellValue::String("Product".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "C3").unwrap(),
            CellValue::String("Quantity".to_string())
        );
    }

    #[test]
    fn test_conditional_text_rules_roundtrip_with_priorities_and_formats() {
        use crate::conditional::{ConditionalFormatRule, ConditionalFormatType, ConditionalStyle};
        use crate::style::NumFmtStyle;

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("conditional_text_rules.xlsx");
        let mut wb = Workbook::new();
        let rules = ["0.0%", "#,##0"].map(|format_code| ConditionalFormatRule {
            rule_type: ConditionalFormatType::ContainsText {
                text: "review".to_string(),
            },
            format: Some(ConditionalStyle {
                num_fmt: Some(NumFmtStyle::Custom(format_code.to_string())),
                ..ConditionalStyle::default()
            }),
            priority: None,
            stop_if_true: false,
        });

        wb.set_conditional_format("Sheet1", "B2:B10", &rules)
            .unwrap();
        wb.save(&path).unwrap();

        let wb = Workbook::open(&path).unwrap();
        let formats = wb.get_conditional_formats("Sheet1").unwrap();
        assert_eq!(formats.len(), 1);
        assert_eq!(formats[0].0, "B2:B10");
        assert_eq!(formats[0].1.len(), 2);
        assert_eq!(formats[0].1[0].priority, Some(1));
        assert_eq!(formats[0].1[1].priority, Some(2));
        for rule in &formats[0].1 {
            assert!(matches!(
                rule.rule_type,
                ConditionalFormatType::ContainsText { ref text } if text == "review"
            ));
        }
        assert!(matches!(
            formats[0].1[0]
                .format
                .as_ref()
                .and_then(|style| style.num_fmt.as_ref()),
            Some(NumFmtStyle::Custom(code)) if code == "0.0%"
        ));
        assert!(matches!(
            formats[0].1[1]
                .format
                .as_ref()
                .and_then(|style| style.num_fmt.as_ref()),
            Some(NumFmtStyle::Custom(code)) if code == "#,##0"
        ));
    }

    #[test]
    fn test_add_table_sheet_not_found() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        let config = TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:A5".to_string(),
            columns: vec![TableColumn {
                name: "Col".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        };
        let result = wb.add_table("NoSheet", &config);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_get_tables_empty() {
        let wb = Workbook::new();
        let tables = wb.get_tables("Sheet1").unwrap();
        assert!(tables.is_empty());
    }

    #[test]
    fn test_get_tables_sheet_not_found() {
        let wb = Workbook::new();
        let result = wb.get_tables("NoSheet");
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_lazy_get_tables_without_mutation() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "LazyTable".to_string(),
                display_name: "LazyTable".to_string(),
                range: "A1:B5".to_string(),
                columns: vec![
                    TableColumn {
                        name: "A".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    TableColumn {
                        name: "B".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..TableConfig::default()
            },
        )
        .unwrap();
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
        let tables = wb2.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].name, "LazyTable");
    }

    #[test]
    fn test_delete_table() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        let config = TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:A5".to_string(),
            columns: vec![TableColumn {
                name: "Col".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        };
        wb.add_table("Sheet1", &config).unwrap();
        assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 1);

        wb.delete_table("Sheet1", "TestTable1").unwrap();
        assert!(wb.get_tables("Sheet1").unwrap().is_empty());
    }

    #[test]
    fn test_delete_table_not_found() {
        let mut wb = Workbook::new();
        let result = wb.delete_table("Sheet1", "NoTable");
        assert!(matches!(result.unwrap_err(), Error::TableNotFound { .. }));
    }

    #[test]
    fn test_delete_table_wrong_sheet() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        let config = TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:A5".to_string(),
            columns: vec![TableColumn {
                name: "Col".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        };
        wb.add_table("Sheet1", &config).unwrap();

        let result = wb.delete_table("Sheet2", "TestTable1");
        assert!(matches!(result.unwrap_err(), Error::TableNotFound { .. }));
        // Table should still exist on Sheet1.
        assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 1);
    }

    #[test]
    fn test_multiple_tables_on_sheet() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        let config1 = TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:B5".to_string(),
            columns: vec![
                TableColumn {
                    name: "Name".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Score".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        };
        let config2 = TableConfig {
            name: "TestTable2".to_string(),
            display_name: "TestTable2".to_string(),
            range: "D1:E5".to_string(),
            columns: vec![
                TableColumn {
                    name: "City".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Population".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        };
        wb.add_table("Sheet1", &config1).unwrap();
        wb.add_table("Sheet1", &config2).unwrap();

        let tables = wb.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 2);
        assert_eq!(tables[0].name, "TestTable1");
        assert_eq!(tables[1].name, "TestTable2");
    }

    #[test]
    fn test_tables_on_different_sheets() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        let config1 = TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:A5".to_string(),
            columns: vec![TableColumn {
                name: "Col1".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        };
        let config2 = TableConfig {
            name: "TestTable2".to_string(),
            display_name: "TestTable2".to_string(),
            range: "A1:A5".to_string(),
            columns: vec![TableColumn {
                name: "Col2".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        };
        wb.add_table("Sheet1", &config1).unwrap();
        wb.add_table("Sheet2", &config2).unwrap();

        assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 1);
        assert_eq!(wb.get_tables("Sheet2").unwrap().len(), 1);
        assert_eq!(wb.get_tables("Sheet1").unwrap()[0].name, "TestTable1");
        assert_eq!(wb.get_tables("Sheet2").unwrap()[0].name, "TestTable2");
    }

    #[test]
    fn test_table_save_produces_zip_parts() {
        use crate::table::{TableColumn, TableConfig};

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("table_parts.xlsx");

        let mut wb = Workbook::new();
        let config = TableConfig {
            name: "Sales".to_string(),
            display_name: "Sales".to_string(),
            range: "A1:C5".to_string(),
            columns: vec![
                TableColumn {
                    name: "Product".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Qty".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Price".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            style_name: Some("TableStyleMedium2".to_string()),
            ..TableConfig::default()
        };
        wb.add_table("Sheet1", &config).unwrap();
        wb.save(&path).unwrap();

        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();

        assert!(
            archive.by_name("xl/tables/table1.xml").is_ok(),
            "table1.xml should be present in the ZIP"
        );
        assert!(
            archive
                .by_name("xl/worksheets/_rels/sheet1.xml.rels")
                .is_ok(),
            "worksheet rels should be present"
        );

        // Verify table XML content.
        let mut table_data = Vec::new();
        archive
            .by_name("xl/tables/table1.xml")
            .unwrap()
            .read_to_end(&mut table_data)
            .unwrap();
        let table_str = String::from_utf8(table_data).unwrap();
        assert!(table_str.contains("Sales"));
        assert!(table_str.contains("A1:C5"));
        assert!(table_str.contains("TableStyleMedium2"));
        assert!(table_str.contains("autoFilter"));
        assert!(table_str.contains("tableColumn"));

        // Verify worksheet XML has tableParts element.
        let mut ws_data = Vec::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_end(&mut ws_data)
            .unwrap();
        let ws_str = String::from_utf8(ws_data).unwrap();
        assert!(
            ws_str.contains("tableParts"),
            "worksheet should contain tableParts element"
        );
        assert!(
            ws_str.contains("tablePart"),
            "worksheet should contain tablePart reference"
        );

        // Verify content types include the table.
        let mut ct_data = Vec::new();
        archive
            .by_name("[Content_Types].xml")
            .unwrap()
            .read_to_end(&mut ct_data)
            .unwrap();
        let ct_str = String::from_utf8(ct_data).unwrap();
        assert!(
            ct_str.contains("table+xml"),
            "content types should reference the table"
        );

        // Verify worksheet rels include a table relationship.
        let mut rels_data = Vec::new();
        archive
            .by_name("xl/worksheets/_rels/sheet1.xml.rels")
            .unwrap()
            .read_to_end(&mut rels_data)
            .unwrap();
        let rels_str = String::from_utf8(rels_data).unwrap();
        assert!(
            rels_str.contains("relationships/table"),
            "worksheet rels should reference the table"
        );
    }

    #[test]
    fn test_table_roundtrip_save_open() {
        use crate::table::{TableColumn, TableConfig};

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("table_roundtrip.xlsx");

        let mut wb = Workbook::new();
        let config = TableConfig {
            name: "Inventory".to_string(),
            display_name: "Inventory".to_string(),
            range: "A1:D10".to_string(),
            columns: vec![
                TableColumn {
                    name: "Item".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Stock".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Price".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Supplier".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            show_header_row: true,
            style_name: Some("TableStyleLight1".to_string()),
            auto_filter: true,
            ..TableConfig::default()
        };
        wb.add_table("Sheet1", &config).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let tables = wb2.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].name, "Inventory");
        assert_eq!(tables[0].display_name, "Inventory");
        assert_eq!(tables[0].range, "A1:D10");
        assert_eq!(
            tables[0].columns,
            vec!["Item", "Stock", "Price", "Supplier"]
        );
        assert!(tables[0].auto_filter);
        assert!(tables[0].show_header_row);
        assert_eq!(tables[0].style_name, Some("TableStyleLight1".to_string()));
    }

    #[test]
    fn test_table_roundtrip_multiple_tables() {
        use crate::table::{TableColumn, TableConfig};

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("multi_table_roundtrip.xlsx");

        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "TestTable1".to_string(),
                display_name: "TestTable1".to_string(),
                range: "A1:B5".to_string(),
                columns: vec![
                    TableColumn {
                        name: "Name".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..TableConfig::default()
            },
        )
        .unwrap();
        wb.add_table(
            "Sheet2",
            &TableConfig {
                name: "TestTable2".to_string(),
                display_name: "TestTable2".to_string(),
                range: "C1:D8".to_string(),
                columns: vec![
                    TableColumn {
                        name: "Category".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    TableColumn {
                        name: "Count".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                auto_filter: false,
                ..TableConfig::default()
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let t1 = wb2.get_tables("Sheet1").unwrap();
        assert_eq!(t1.len(), 1);
        assert_eq!(t1[0].name, "TestTable1");
        assert_eq!(t1[0].range, "A1:B5");

        let t2 = wb2.get_tables("Sheet2").unwrap();
        assert_eq!(t2.len(), 1);
        assert_eq!(t2[0].name, "TestTable2");
        assert_eq!(t2[0].range, "C1:D8");
        assert!(!t2[0].auto_filter);
    }

    #[test]
    fn test_table_roundtrip_resave() {
        use crate::table::{TableColumn, TableConfig};

        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("table_resave1.xlsx");
        let path2 = dir.path().join("table_resave2.xlsx");

        let mut wb = Workbook::new();
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "TestTable1".to_string(),
                display_name: "TestTable1".to_string(),
                range: "A1:B3".to_string(),
                columns: vec![
                    TableColumn {
                        name: "X".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    TableColumn {
                        name: "Y".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..TableConfig::default()
            },
        )
        .unwrap();
        wb.save(&path1).unwrap();

        let wb2 = Workbook::open(&path1).unwrap();
        wb2.save(&path2).unwrap();

        let wb3 = Workbook::open(&path2).unwrap();
        let tables = wb3.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].name, "TestTable1");
        assert_eq!(tables[0].columns, vec!["X", "Y"]);
    }

    #[test]
    fn test_auto_filter_not_regressed_by_tables() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("autofilter_with_table.xlsx");

        let mut wb = Workbook::new();
        wb.set_auto_filter("Sheet1", "A1:C50").unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let ws = wb2.worksheet_ref("Sheet1").unwrap();
        assert!(ws.auto_filter.is_some());
        assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A1:C50");
    }

    #[test]
    fn test_delete_sheet_removes_tables() {
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "TestTable1".to_string(),
                display_name: "TestTable1".to_string(),
                range: "A1:A5".to_string(),
                columns: vec![TableColumn {
                    name: "Col".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                ..TableConfig::default()
            },
        )
        .unwrap();
        wb.add_table(
            "Sheet2",
            &TableConfig {
                name: "TestTable2".to_string(),
                display_name: "TestTable2".to_string(),
                range: "A1:A5".to_string(),
                columns: vec![TableColumn {
                    name: "Col".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                ..TableConfig::default()
            },
        )
        .unwrap();

        wb.delete_sheet("Sheet1").unwrap();
        // T1 should be gone, T2 should still exist on Sheet2.
        let tables = wb.get_tables("Sheet2").unwrap();
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0].name, "TestTable2");
    }

    #[test]
    fn test_table_with_no_auto_filter() {
        use crate::table::{TableColumn, TableConfig};

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("table_no_filter.xlsx");

        let mut wb = Workbook::new();
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "Plain".to_string(),
                display_name: "Plain".to_string(),
                range: "A1:B3".to_string(),
                columns: vec![
                    TableColumn {
                        name: "A".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    TableColumn {
                        name: "B".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                auto_filter: false,
                ..TableConfig::default()
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let tables = wb2.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 1);
        assert!(!tables[0].auto_filter);
    }

    #[test]
    fn test_set_and_get_sheet_view_options_defaults() {
        let wb = Workbook::new();
        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.show_gridlines, Some(true));
        assert_eq!(opts.show_formulas, Some(false));
        assert_eq!(opts.show_row_col_headers, Some(true));
        assert_eq!(opts.zoom_scale, Some(100));
        assert_eq!(opts.view_mode, Some(crate::sheet::ViewMode::Normal));
        assert!(opts.top_left_cell.is_none());
    }

    #[test]
    fn test_set_sheet_view_options_gridlines_off() {
        let mut wb = Workbook::new();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                show_gridlines: Some(false),
                ..Default::default()
            },
        )
        .unwrap();

        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.show_gridlines, Some(false));
    }

    #[test]
    fn test_set_sheet_view_options_zoom() {
        let mut wb = Workbook::new();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                zoom_scale: Some(150),
                ..Default::default()
            },
        )
        .unwrap();

        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.zoom_scale, Some(150));
    }

    #[test]
    fn test_set_sheet_view_options_zoom_invalid_low() {
        let mut wb = Workbook::new();
        let result = wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                zoom_scale: Some(5),
                ..Default::default()
            },
        );
        assert!(result.is_err());
    }

    #[test]
    fn test_set_sheet_view_options_zoom_invalid_high() {
        let mut wb = Workbook::new();
        let result = wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                zoom_scale: Some(500),
                ..Default::default()
            },
        );
        assert!(result.is_err());
    }

    #[test]
    fn test_set_sheet_view_options_view_mode() {
        let mut wb = Workbook::new();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                view_mode: Some(crate::sheet::ViewMode::PageBreak),
                ..Default::default()
            },
        )
        .unwrap();

        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.view_mode, Some(crate::sheet::ViewMode::PageBreak));
    }

    #[test]
    fn test_set_sheet_view_options_page_layout() {
        let mut wb = Workbook::new();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                view_mode: Some(crate::sheet::ViewMode::PageLayout),
                ..Default::default()
            },
        )
        .unwrap();

        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.view_mode, Some(crate::sheet::ViewMode::PageLayout));
    }

    #[test]
    fn test_set_sheet_view_options_show_formulas() {
        let mut wb = Workbook::new();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                show_formulas: Some(true),
                ..Default::default()
            },
        )
        .unwrap();

        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.show_formulas, Some(true));
    }

    #[test]
    fn test_set_sheet_view_options_top_left_cell() {
        let mut wb = Workbook::new();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                top_left_cell: Some("C10".to_string()),
                ..Default::default()
            },
        )
        .unwrap();

        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.top_left_cell, Some("C10".to_string()));
    }

    #[test]
    fn test_sheet_view_options_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("view_opts.xlsx");

        let mut wb = Workbook::new();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                show_gridlines: Some(false),
                show_formulas: Some(true),
                zoom_scale: Some(200),
                view_mode: Some(crate::sheet::ViewMode::PageBreak),
                top_left_cell: Some("B5".to_string()),
                ..Default::default()
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let opts = wb2.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.show_gridlines, Some(false));
        assert_eq!(opts.show_formulas, Some(true));
        assert_eq!(opts.zoom_scale, Some(200));
        assert_eq!(opts.view_mode, Some(crate::sheet::ViewMode::PageBreak));
        assert_eq!(opts.top_left_cell, Some("B5".to_string()));
    }

    #[test]
    fn test_sheet_view_options_nonexistent_sheet() {
        let wb = Workbook::new();
        let result = wb.get_sheet_view_options("NoSheet");
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_set_sheet_view_options_preserves_panes() {
        let mut wb = Workbook::new();
        wb.set_panes("Sheet1", "B2").unwrap();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                zoom_scale: Some(150),
                ..Default::default()
            },
        )
        .unwrap();

        assert_eq!(wb.get_panes("Sheet1").unwrap(), Some("B2".to_string()));
        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.zoom_scale, Some(150));
    }

    #[test]
    fn test_get_sheet_visibility_default() {
        let wb = Workbook::new();
        let vis = wb.get_sheet_visibility("Sheet1").unwrap();
        assert_eq!(vis, crate::sheet::SheetVisibility::Visible);
    }

    #[test]
    fn test_set_sheet_visibility_hidden() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Hidden)
            .unwrap();

        let vis = wb.get_sheet_visibility("Sheet1").unwrap();
        assert_eq!(vis, crate::sheet::SheetVisibility::Hidden);
        let vis2 = wb.get_sheet_visibility("Sheet2").unwrap();
        assert_eq!(vis2, crate::sheet::SheetVisibility::Visible);
    }

    #[test]
    fn test_set_sheet_visibility_very_hidden() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::VeryHidden)
            .unwrap();

        let vis = wb.get_sheet_visibility("Sheet1").unwrap();
        assert_eq!(vis, crate::sheet::SheetVisibility::VeryHidden);
    }

    #[test]
    fn test_set_sheet_visibility_back_to_visible() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Hidden)
            .unwrap();
        wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Visible)
            .unwrap();

        let vis = wb.get_sheet_visibility("Sheet1").unwrap();
        assert_eq!(vis, crate::sheet::SheetVisibility::Visible);
    }

    #[test]
    fn test_set_sheet_visibility_cannot_hide_last_visible() {
        let mut wb = Workbook::new();
        let result = wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Hidden);
        assert!(result.is_err());
        assert!(result.unwrap_err().to_string().contains("last visible"));
    }

    #[test]
    fn test_set_sheet_visibility_cannot_hide_all() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Hidden)
            .unwrap();

        let result = wb.set_sheet_visibility("Sheet2", crate::sheet::SheetVisibility::Hidden);
        assert!(result.is_err());
    }

    #[test]
    fn test_sheet_visibility_nonexistent_sheet() {
        let wb = Workbook::new();
        let result = wb.get_sheet_visibility("NoSheet");
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_sheet_visibility_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("visibility.xlsx");

        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.new_sheet("Sheet3").unwrap();
        wb.set_sheet_visibility("Sheet2", crate::sheet::SheetVisibility::Hidden)
            .unwrap();
        wb.set_sheet_visibility("Sheet3", crate::sheet::SheetVisibility::VeryHidden)
            .unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_sheet_visibility("Sheet1").unwrap(),
            crate::sheet::SheetVisibility::Visible
        );
        assert_eq!(
            wb2.get_sheet_visibility("Sheet2").unwrap(),
            crate::sheet::SheetVisibility::Hidden
        );
        assert_eq!(
            wb2.get_sheet_visibility("Sheet3").unwrap(),
            crate::sheet::SheetVisibility::VeryHidden
        );
    }

    #[test]
    fn test_sheet_view_options_show_row_col_headers_off() {
        let mut wb = Workbook::new();
        wb.set_sheet_view_options(
            "Sheet1",
            &crate::sheet::SheetViewOptions {
                show_row_col_headers: Some(false),
                ..Default::default()
            },
        )
        .unwrap();

        let opts = wb.get_sheet_view_options("Sheet1").unwrap();
        assert_eq!(opts.show_row_col_headers, Some(false));
    }

    #[test]
    fn test_table_path_no_collision_after_delete() {
        use crate::table::{TableColumn, TableConfig};

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("table_path_collision.xlsx");

        let mut wb = Workbook::new();
        let make_config = |name: &str, range: &str| TableConfig {
            name: name.to_string(),
            display_name: name.to_string(),
            range: range.to_string(),
            columns: vec![
                TableColumn {
                    name: "A".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "B".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        };

        wb.add_table("Sheet1", &make_config("TestTable1", "A1:B5"))
            .unwrap();
        wb.add_table("Sheet1", &make_config("TestTable2", "D1:E5"))
            .unwrap();
        wb.delete_table("Sheet1", "TestTable1").unwrap();
        wb.add_table("Sheet1", &make_config("TestTable3", "G1:H5"))
            .unwrap();

        let paths: Vec<&str> = wb.tables.iter().map(|(p, _, _)| p.as_str()).collect();
        let mut unique_paths = paths.clone();
        unique_paths.sort();
        unique_paths.dedup();
        assert_eq!(
            paths.len(),
            unique_paths.len(),
            "table paths must be unique: {:?}",
            paths
        );

        wb.save(&path).unwrap();
        let wb2 = Workbook::open(&path).unwrap();
        let tables = wb2.get_tables("Sheet1").unwrap();
        assert_eq!(tables.len(), 2);
        let names: Vec<&str> = tables.iter().map(|t| t.name.as_str()).collect();
        assert!(names.contains(&"TestTable2"));
        assert!(names.contains(&"TestTable3"));
    }

    #[test]
    fn test_dangling_table_parts_after_reopen_delete_save() {
        use crate::table::{TableColumn, TableConfig};

        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("dangling_tp_step1.xlsx");
        let path2 = dir.path().join("dangling_tp_step2.xlsx");

        let mut wb = Workbook::new();
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "TestTable1".to_string(),
                display_name: "TestTable1".to_string(),
                range: "A1:B5".to_string(),
                columns: vec![
                    TableColumn {
                        name: "X".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    TableColumn {
                        name: "Y".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..TableConfig::default()
            },
        )
        .unwrap();
        wb.save(&path1).unwrap();

        let mut wb2 = Workbook::open(&path1).unwrap();
        assert_eq!(wb2.get_tables("Sheet1").unwrap().len(), 1);
        wb2.delete_table("Sheet1", "TestTable1").unwrap();
        wb2.save(&path2).unwrap();

        let file = std::fs::File::open(&path2).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        let mut ws_data = Vec::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .unwrap()
            .read_to_end(&mut ws_data)
            .unwrap();
        let ws_str = String::from_utf8(ws_data).unwrap();
        assert!(
            !ws_str.contains("tableParts"),
            "worksheet XML must not contain tableParts after all tables are deleted"
        );

        assert!(
            archive.by_name("xl/tables/table1.xml").is_err(),
            "table1.xml must not be present after deletion"
        );

        let wb3 = Workbook::open(&path2).unwrap();
        assert!(wb3.get_tables("Sheet1").unwrap().is_empty());
    }

    #[test]
    fn test_workbook_add_threaded_comment() {
        let mut wb = Workbook::new();
        let input = crate::threaded_comment::ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "Hello thread".to_string(),
            parent_id: None,
        };
        let id = wb.add_threaded_comment("Sheet1", "A1", &input).unwrap();
        assert!(!id.is_empty());

        let comments = wb.get_threaded_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].cell_ref, "A1");
        assert_eq!(comments[0].text, "Hello thread");
        assert_eq!(comments[0].author, "Alice");
    }

    #[test]
    fn test_workbook_threaded_comment_reply() {
        let mut wb = Workbook::new();
        let parent_id = wb
            .add_threaded_comment(
                "Sheet1",
                "A1",
                &crate::threaded_comment::ThreadedCommentInput {
                    author: "Alice".to_string(),
                    text: "Initial".to_string(),
                    parent_id: None,
                },
            )
            .unwrap();

        wb.add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "Reply".to_string(),
                parent_id: Some(parent_id.clone()),
            },
        )
        .unwrap();

        let comments = wb.get_threaded_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 2);
        assert_eq!(comments[1].parent_id, Some(parent_id));
    }

    #[test]
    fn test_workbook_threaded_comments_by_cell() {
        let mut wb = Workbook::new();
        wb.add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "On A1".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
        wb.add_threaded_comment(
            "Sheet1",
            "B2",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "On B2".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        let a1 = wb.get_threaded_comments_by_cell("Sheet1", "A1").unwrap();
        assert_eq!(a1.len(), 1);
        assert_eq!(a1[0].text, "On A1");

        let b2 = wb.get_threaded_comments_by_cell("Sheet1", "B2").unwrap();
        assert_eq!(b2.len(), 1);
        assert_eq!(b2[0].text, "On B2");
    }

    #[test]
    fn test_workbook_delete_threaded_comment() {
        let mut wb = Workbook::new();
        let id = wb
            .add_threaded_comment(
                "Sheet1",
                "A1",
                &crate::threaded_comment::ThreadedCommentInput {
                    author: "Alice".to_string(),
                    text: "Delete me".to_string(),
                    parent_id: None,
                },
            )
            .unwrap();

        wb.delete_threaded_comment("Sheet1", &id).unwrap();
        let comments = wb.get_threaded_comments("Sheet1").unwrap();
        assert!(comments.is_empty());
    }

    #[test]
    fn test_workbook_resolve_threaded_comment() {
        let mut wb = Workbook::new();
        let id = wb
            .add_threaded_comment(
                "Sheet1",
                "A1",
                &crate::threaded_comment::ThreadedCommentInput {
                    author: "Alice".to_string(),
                    text: "Resolve me".to_string(),
                    parent_id: None,
                },
            )
            .unwrap();

        wb.resolve_threaded_comment("Sheet1", &id, true).unwrap();
        let comments = wb.get_threaded_comments("Sheet1").unwrap();
        assert!(comments[0].done);

        wb.resolve_threaded_comment("Sheet1", &id, false).unwrap();
        let comments = wb.get_threaded_comments("Sheet1").unwrap();
        assert!(!comments[0].done);
    }

    #[test]
    fn test_workbook_add_person() {
        let mut wb = Workbook::new();
        let id = wb.add_person(&crate::threaded_comment::PersonInput {
            display_name: "Alice".to_string(),
            user_id: Some("alice@example.com".to_string()),
            provider_id: Some("ADAL".to_string()),
        });
        assert!(!id.is_empty());

        let persons = wb.get_persons();
        assert_eq!(persons.len(), 1);
        assert_eq!(persons[0].display_name, "Alice");
    }

    #[test]
    fn test_workbook_threaded_comment_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("threaded_comment_roundtrip.xlsx");

        let mut wb = Workbook::new();
        let id = wb
            .add_threaded_comment(
                "Sheet1",
                "A1",
                &crate::threaded_comment::ThreadedCommentInput {
                    author: "Alice".to_string(),
                    text: "Persisted comment".to_string(),
                    parent_id: None,
                },
            )
            .unwrap();
        wb.resolve_threaded_comment("Sheet1", &id, true).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let comments = wb2.get_threaded_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].cell_ref, "A1");
        assert_eq!(comments[0].text, "Persisted comment");
        assert_eq!(comments[0].author, "Alice");
        assert!(comments[0].done);

        let persons = wb2.get_persons();
        assert_eq!(persons.len(), 1);
        assert_eq!(persons[0].display_name, "Alice");
    }

    #[test]
    fn test_workbook_threaded_comment_buffer_roundtrip() {
        let mut wb = Workbook::new();
        let parent_id = wb
            .add_threaded_comment(
                "Sheet1",
                "B2",
                &crate::threaded_comment::ThreadedCommentInput {
                    author: "Bob".to_string(),
                    text: "Buffer test".to_string(),
                    parent_id: None,
                },
            )
            .unwrap();
        wb.add_threaded_comment(
            "Sheet1",
            "B2",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Buffer reply".to_string(),
                parent_id: Some(parent_id.clone()),
            },
        )
        .unwrap();

        let buf = wb.save_to_buffer().unwrap();
        let wb2 = Workbook::open_from_buffer(&buf).unwrap();

        let comments = wb2.get_threaded_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 2);
        assert_eq!(comments[0].text, "Buffer test");
        assert_eq!(comments[1].text, "Buffer reply");
        assert_eq!(comments[1].parent_id, Some(parent_id));
    }

    #[test]
    fn test_workbook_threaded_comment_multiple_sheets() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("tc_multi_sheet.xlsx");

        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();

        wb.add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Sheet1 comment".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
        wb.add_threaded_comment(
            "Sheet2",
            "C3",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "Sheet2 comment".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let s1 = wb2.get_threaded_comments("Sheet1").unwrap();
        assert_eq!(s1.len(), 1);
        assert_eq!(s1[0].text, "Sheet1 comment");

        let s2 = wb2.get_threaded_comments("Sheet2").unwrap();
        assert_eq!(s2.len(), 1);
        assert_eq!(s2[0].text, "Sheet2 comment");

        let persons = wb2.get_persons();
        assert_eq!(persons.len(), 2);
    }

    #[test]
    fn test_lazy_get_threaded_comments_without_mutation() {
        let mut wb = Workbook::new();
        wb.add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Deferred threaded".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
        let comments = wb2.get_threaded_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].cell_ref, "A1");
        assert_eq!(comments[0].text, "Deferred threaded");
        assert_eq!(comments[0].author, "Alice");

        let by_cell = wb2.get_threaded_comments_by_cell("Sheet1", "A1").unwrap();
        assert_eq!(by_cell.len(), 1);
        assert_eq!(by_cell[0].text, "Deferred threaded");
    }

    #[test]
    fn test_lazy_get_persons_without_mutation() {
        let mut wb = Workbook::new();
        wb.add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Deferred threaded".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
        let buf = wb.save_to_buffer().unwrap();

        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
        let persons = wb2.get_persons();
        assert_eq!(persons.len(), 1);
        assert_eq!(persons[0].display_name, "Alice");
    }

    #[test]
    fn test_workbook_threaded_comment_sheet_not_found() {
        let wb = Workbook::new();
        let result = wb.get_threaded_comments("NoSheet");
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn defined_name_cannot_take_a_table_name_in_any_scope_or_case() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "h1").unwrap();
        wb.set_cell_value("Sheet1", "B1", "h2").unwrap();
        wb.add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "Table1".to_string(),
                display_name: "Table1".to_string(),
                range: "A1:B3".to_string(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "h1".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "h2".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..crate::table::TableConfig::default()
            },
        )
        .unwrap();

        for (name, scope) in [("TABLE1", None), ("table1", Some("Sheet1"))] {
            let error = wb
                .set_defined_name(name, "Sheet1!$A$1", scope, None)
                .unwrap_err();
            assert!(matches!(error, Error::InvalidDefinedName(_)), "{name}");
        }

        // Tables still deferred after a reopen are found without hydration.
        let mut reopened = Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap();
        let error = reopened
            .set_defined_name("Table1", "Sheet1!$A$1", None, None)
            .unwrap_err();
        assert!(matches!(error, Error::InvalidDefinedName(_)));
        reopened
            .set_defined_name("Totals", "Sheet1!$A$1", None, None)
            .unwrap();
        assert!(reopened.get_all_defined_names().len() == 1);
    }

    #[test]
    fn workbook_with_empty_defined_name_value_opens() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;

        let mut wb = Workbook::new();
        wb.set_defined_name("Nm", "Sheet1!$A$1", None, None)
            .unwrap();
        assert!(matches!(
            wb.set_defined_name("Nm", " ", None, None).unwrap_err(),
            Error::InvalidDefinedName(_)
        ));
        let buffer = wb.save_to_buffer().unwrap();
        let workbook_xml = String::from_utf8(zip_part(&buffer, "xl/workbook.xml")).unwrap();
        let patched = workbook_xml.replace(
            "<definedName name=\"Nm\">Sheet1!$A$1</definedName>",
            "<definedName name=\"Nm\"/>",
        );
        assert_ne!(patched, workbook_xml);

        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&buffer)).unwrap();
        let mut output = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut output));
            let options =
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
            for index in 0..archive.len() {
                let mut entry = archive.by_index(index).unwrap();
                let name = entry.name().to_string();
                let mut bytes = Vec::new();
                entry.read_to_end(&mut bytes).unwrap();
                if name == "xl/workbook.xml" {
                    bytes = patched.clone().into_bytes();
                }
                writer.start_file(name, options).unwrap();
                writer.write_all(&bytes).unwrap();
            }
            writer.finish().unwrap();
        }

        let reopened = Workbook::open_from_buffer(&output).unwrap();
        let names = reopened.get_all_defined_names();
        assert_eq!(names.len(), 1);
        assert_eq!(names[0].name, "Nm");
        assert_eq!(names[0].value, "");
        reopened.save_to_buffer().unwrap();
    }
}
