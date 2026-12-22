use super::worksheet_emit::{
    drop_conflicting_content_types, next_control_property_path, next_numbered_package_path,
    parse_worksheet_control_entries, parse_worksheet_control_entries_reader,
    register_owned_override, serialize_workbook_with_slicer_extensions,
    serialize_worksheet_with_slicer_extras,
};
use super::*;

impl Workbook {
    pub(super) fn validate_save_model(&self, limits: crate::save::SaveLimits) -> Result<()> {
        let limits = limits.validate_for(self.trust())?;
        self.validate_streamed_style_ids()?;
        let mut rows = 0u64;
        let mut cells = 0u64;

        for (index, (_, worksheet)) in self.worksheets.iter().enumerate() {
            if let Some(streamed) = self.streamed_sheets.get(&index) {
                rows = rows.saturating_add(streamed.row_count);
                cells = cells.saturating_add(streamed.cell_count);
                let xml_bytes = streamed_worksheet_xml_bytes(streamed);
                reject_save_metric(
                    crate::resource::ResourceDimension::XmlBytes,
                    xml_bytes,
                    limits.xml_part_bytes,
                )?;
            } else if self
                .sheet_package_backed
                .get(index)
                .copied()
                .unwrap_or(false)
                && (!self.sheet_dirty.get(index).copied().unwrap_or(true)
                    || (!self.sheet_included.get(index).copied().unwrap_or(true)
                        && !self.sheet_materialized.get(index).copied().unwrap_or(true)))
            {
                let source = self.package_source.as_ref().ok_or_else(|| {
                    Error::Internal("package-backed sheet has no source".to_string())
                })?;
                let (_, raw_rows, raw_cells) = source
                    .worksheet_save_metrics(&self.sheet_part_path(index), limits.xml_part_bytes)?;
                rows = rows.saturating_add(raw_rows);
                cells = cells.saturating_add(raw_cells);
            } else if !self.sheet_dirty.get(index).copied().unwrap_or(true) {
                if let Some(Some(raw)) = self.raw_sheet_xml.get(index) {
                    let (raw_rows, raw_cells) = worksheet_xml_metrics(raw, limits.xml_part_bytes)?;
                    rows = rows.saturating_add(raw_rows);
                    cells = cells.saturating_add(raw_cells);
                } else if let Some(worksheet) = worksheet.get() {
                    rows = rows.saturating_add(
                        u64::try_from(worksheet.sheet_data.rows.len()).unwrap_or(u64::MAX),
                    );
                    for row in &worksheet.sheet_data.rows {
                        cells = cells
                            .saturating_add(u64::try_from(row.cells.len()).unwrap_or(u64::MAX));
                    }
                }
            } else if let Some(worksheet) = worksheet.get() {
                rows = rows.saturating_add(
                    u64::try_from(worksheet.sheet_data.rows.len()).unwrap_or(u64::MAX),
                );
                for row in &worksheet.sheet_data.rows {
                    cells =
                        cells.saturating_add(u64::try_from(row.cells.len()).unwrap_or(u64::MAX));
                }
            }

            reject_save_metric(
                crate::resource::ResourceDimension::RowCount,
                rows,
                limits.row_count,
            )?;
            reject_save_metric(
                crate::resource::ResourceDimension::CellCount,
                cells,
                limits.cell_count,
            )?;
        }
        Ok(())
    }

    /// Require every style ID referenced by a streamed sheet to exist in the
    /// stylesheet. Stream writers have no stylesheet, so their IDs are
    /// checked when the workbook is saved. Returns
    /// [`Error::StyleNotFound`] with the largest missing ID. Cells of
    /// loaded worksheets keep their style indexes unchecked.
    pub(super) fn validate_streamed_style_ids(&self) -> Result<()> {
        let registered = self.stylesheet.cell_xfs.xfs.len();
        let missing = self
            .streamed_sheets
            .values()
            .filter_map(|streamed| streamed.max_style_id)
            .filter(|id| usize::try_from(*id).map_or(true, |id| id >= registered))
            .max();
        match missing {
            Some(id) => Err(Error::StyleNotFound { id }),
            None => Ok(()),
        }
    }

    /// Write all workbook parts into the given ZIP writer.
    ///
    /// When `format_override` is `Some`, that format is used for the workbook
    /// content type instead of the stored `self.format`. This allows `save()`
    /// to infer the format from the file extension without mutating `self`.
    pub(super) fn write_zip_contents<W: std::io::Write + std::io::Seek>(
        &self,
        zip: &mut zip::ZipWriter<W>,
        options: SimpleFileOptions,
        format_override: Option<WorkbookFormat>,
        limits: crate::save::SaveLimits,
    ) -> Result<()> {
        let effective_format = format_override.unwrap_or(self.format);
        let preserves_vba = matches!(
            effective_format,
            WorkbookFormat::Xlsm | WorkbookFormat::Xltm | WorkbookFormat::Xlam
        );
        let emits_vba = preserves_vba && self.vba_blob.is_some();
        // OPC part names compare case-insensitively, so every VBA path match
        // uses the same ASCII case folding.
        let mut vba_part_paths = HashSet::from(["xl/vbaproject.bin".to_string()]);
        vba_part_paths.extend(
            self.workbook_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == VBA_PROJECT_REL_TYPE)
                .map(|relationship| {
                    resolve_relationship_target("xl/workbook.xml", &relationship.target)
                        .to_ascii_lowercase()
                }),
        );
        let is_vba_path = |path: &str| {
            vba_part_paths.contains(&path.trim_start_matches('/').to_ascii_lowercase())
        };
        let mut content_types = self.content_types.clone();

        // Ensure the workbook override content type matches the effective format.
        if let Some(wb_override) = content_types
            .overrides
            .iter_mut()
            .find(|o| o.part_name == "/xl/workbook.xml")
        {
            wb_override.content_type = effective_format.content_type().to_string();
        }

        // Ensure VBA project content type override and workbook relationship are
        // present when a VBA blob exists, and absent when it does not.
        // Skip when deferred_parts is non-empty: relationships are already correct.
        let has_deferred = self.deferred_parts.has_any();
        let mut workbook_rels = self.workbook_rels.clone();

        // The SST is always emitted, so normalize its package metadata in the
        // save-local clones. This also makes repeated open/save cycles idempotent.
        content_types
            .overrides
            .retain(|entry| entry.part_name != "/xl/sharedStrings.xml");
        content_types.overrides.push(ContentTypeOverride {
            part_name: "/xl/sharedStrings.xml".to_string(),
            content_type: mime_types::SHARED_STRINGS.to_string(),
        });
        workbook_rels.relationships.retain(|relationship| {
            relationship.rel_type != rel_types::SHARED_STRINGS
                && relationship.target != "sharedStrings.xml"
        });
        workbook_rels.relationships.push(Relationship {
            id: crate::sheet::next_rid(&workbook_rels.relationships),
            rel_type: rel_types::SHARED_STRINGS.to_string(),
            target: "sharedStrings.xml".to_string(),
            target_mode: None,
        });
        if emits_vba {
            let vba_part_name = "/xl/vbaProject.bin";
            content_types.overrides.retain(|entry| {
                entry.content_type != VBA_PROJECT_CONTENT_TYPE && !is_vba_path(&entry.part_name)
            });
            content_types.overrides.push(ContentTypeOverride {
                part_name: vba_part_name.to_string(),
                content_type: VBA_PROJECT_CONTENT_TYPE.to_string(),
            });
            if !content_types.defaults.iter().any(|d| d.extension == "bin") {
                content_types.defaults.push(ContentTypeDefault {
                    extension: "bin".to_string(),
                    content_type: VBA_PROJECT_CONTENT_TYPE.to_string(),
                });
            }
            workbook_rels
                .relationships
                .retain(|relationship| relationship.rel_type != VBA_PROJECT_REL_TYPE);
            let rid = crate::sheet::next_rid(&workbook_rels.relationships);
            workbook_rels.relationships.push(Relationship {
                id: rid,
                rel_type: VBA_PROJECT_REL_TYPE.to_string(),
                target: "vbaProject.bin".to_string(),
                target_mode: None,
            });
        } else if !preserves_vba || !has_deferred {
            content_types.overrides.retain(|entry| {
                entry.content_type != VBA_PROJECT_CONTENT_TYPE && !is_vba_path(&entry.part_name)
            });
            content_types
                .defaults
                .retain(|entry| entry.content_type != VBA_PROJECT_CONTENT_TYPE);
            workbook_rels
                .relationships
                .retain(|r| r.rel_type != VBA_PROJECT_REL_TYPE);
        }

        let mut worksheet_rels = self.worksheet_rels.clone();

        // Synchronize comment/form-control VML parts with worksheet relationships/content types.
        // Per-sheet VML bytes to write: (sheet_idx, zip_path, bytes).
        let mut vml_parts_to_write: Vec<(usize, String, Vec<u8>)> = Vec::new();
        // Per-sheet legacy drawing relationship IDs for worksheet XML serialization.
        let mut legacy_drawing_rids: HashMap<usize, String> = HashMap::new();
        // Per-sheet controls paired with their VML shape IDs and ctrlProp rIds.
        let mut worksheet_controls: HashMap<usize, Vec<(usize, String, String)>> = HashMap::new();
        let mut comment_parts_to_write: Vec<(usize, String)> = Vec::new();
        let mut control_parts_to_write: Vec<(String, String)> = Vec::new();
        let mut allocated_control_paths = self.occupied_part_paths();
        let mut allocated_comment_paths = self.occupied_part_paths();
        let mut allocated_vml_paths = self.occupied_part_paths();
        let mut removed_control_paths: HashSet<String> = HashSet::new();
        // Comment and VML output paths come from file relationship targets.
        // Reuse one only when it is a valid part name inside xl/ that no
        // other part and no earlier sheet owns; otherwise allocate afresh.
        let foreign_part_paths = self.foreign_comment_vml_part_paths();
        let mut claimed_part_paths: HashSet<String> = HashSet::new();
        let owned_elsewhere = |path: &str, claimed: &HashSet<String>| {
            let folded = path.to_ascii_lowercase();
            folded.ends_with(".rels")
                || is_vba_path(path)
                || foreign_part_paths.contains(&folded)
                || claimed.contains(&folded)
        };
        let reusable = |path: &str, claimed: &HashSet<String>| {
            path.len() <= crate::workbook_paths::MAX_REUSED_PART_NAME_BYTES
                && !path.ends_with('/')
                && path
                    .get(..3)
                    .is_some_and(|prefix| prefix.eq_ignore_ascii_case("xl/"))
                && crate::workbook_paths::is_valid_package_entry_name(path)
                && !owned_elsewhere(path, claimed)
        };

        // Ensure the vml extension default content type is present if any VML exists.
        let mut has_any_vml = false;

        if !self
            .deferred_parts
            .has_category(crate::workbook::aux::AuxCategory::Comments)
        {
            content_types
                .overrides
                .retain(|entry| entry.content_type != mime_types::COMMENTS);
        }
        if !self
            .deferred_parts
            .has_category(crate::workbook::aux::AuxCategory::Vml)
        {
            content_types
                .overrides
                .retain(|entry| entry.content_type != mime_types::VML_DRAWING);
        }
        // When deferred_parts is non-empty (Lazy open), skip comment/VML
        // synchronization. The original relationships and content types are already
        // correct, and deferred_parts will supply the raw bytes on save.
        for sheet_idx in 0..self.worksheets.len() {
            let sheet_path = self.sheet_part_path(sheet_idx);
            let original_comment_paths: Vec<String> = worksheet_rels
                .get(&sheet_idx)
                .into_iter()
                .flat_map(|relationships| &relationships.relationships)
                .filter(|relationship| relationship.rel_type == rel_types::COMMENTS)
                .map(|relationship| resolve_relationship_target(&sheet_path, &relationship.target))
                .collect();
            let original_vml_paths: Vec<String> = worksheet_rels
                .get(&sheet_idx)
                .into_iter()
                .flat_map(|relationships| &relationships.relationships)
                .filter(|relationship| relationship.rel_type == rel_types::VML_DRAWING)
                .map(|relationship| resolve_relationship_target(&sheet_path, &relationship.target))
                .collect();
            let controls_dirty = self
                .sheet_controls_dirty
                .get(sheet_idx)
                .copied()
                .unwrap_or(false);
            let original_control_entries = if controls_dirty {
                if let Some(entries) = self
                    .raw_sheet_xml
                    .get(sheet_idx)
                    .and_then(|raw| raw.as_deref())
                    .and_then(|raw| std::str::from_utf8(raw).ok())
                    .map(parse_worksheet_control_entries)
                    .transpose()?
                {
                    entries
                } else if self
                    .sheet_package_backed
                    .get(sheet_idx)
                    .copied()
                    .unwrap_or(false)
                {
                    let source = self.package_source.as_ref().ok_or_else(|| {
                        Error::Internal("package-backed sheet has no source".to_string())
                    })?;
                    let spool = source.spool_xml_part(&sheet_path, &self.limits.open)?;
                    parse_worksheet_control_entries_reader(std::io::BufReader::new(spool))?
                } else {
                    Vec::new()
                }
            } else {
                Vec::new()
            };
            let has_comments = self
                .sheet_comments
                .get(sheet_idx)
                .and_then(|c| c.as_ref())
                .is_some();
            let has_form_controls = self
                .sheet_form_controls
                .get(sheet_idx)
                .map(|v| !v.is_empty())
                .unwrap_or(false);
            let has_preserved_vml = self
                .sheet_vml
                .get(sheet_idx)
                .and_then(|v| v.as_ref())
                .is_some();

            // When deferred_parts is non-empty (Lazy open), skip comment/VML
            // synchronization only for sheets whose comment data is still deferred
            // (not yet hydrated). Hydrated sheets need normal relationship sync.
            if has_deferred
                && !has_comments
                && !has_form_controls
                && !has_preserved_vml
                && !controls_dirty
            {
                continue;
            }

            content_types.overrides.retain(|entry| {
                let path = entry.part_name.trim_start_matches('/');
                !original_comment_paths
                    .iter()
                    .chain(&original_vml_paths)
                    .any(|original| {
                        original == path && !owned_elsewhere(original, &claimed_part_paths)
                    })
            });

            let raw_control_shape_ids = self
                .sheet_vml
                .get(sheet_idx)
                .and_then(|vml| vml.as_deref())
                .map(crate::control::form_control_shape_ids)
                .unwrap_or_default();
            let mut retained_control_entries = if controls_dirty {
                original_control_entries
                    .iter()
                    .filter(|(shape_id, _, _)| raw_control_shape_ids.contains(shape_id))
                    .cloned()
                    .collect::<Vec<_>>()
            } else {
                Vec::new()
            };
            let removed_control_rids: HashSet<&str> = if controls_dirty {
                original_control_entries
                    .iter()
                    .filter(|(shape_id, _, _)| !raw_control_shape_ids.contains(shape_id))
                    .map(|(_, rid, _)| rid.as_str())
                    .collect()
            } else {
                HashSet::new()
            };

            if let Some(rels) = worksheet_rels.get_mut(&sheet_idx) {
                rels.relationships
                    .retain(|r| r.rel_type != rel_types::COMMENTS);
                rels.relationships
                    .retain(|r| r.rel_type != rel_types::VML_DRAWING);
                if !removed_control_rids.is_empty() {
                    for relationship in &rels.relationships {
                        if removed_control_rids.contains(relationship.id.as_str()) {
                            removed_control_paths.insert(resolve_relationship_target(
                                &sheet_path,
                                &relationship.target,
                            ));
                        }
                    }
                    rels.relationships.retain(|relationship| {
                        !removed_control_rids.contains(relationship.id.as_str())
                    });
                }
            }

            let needs_vml = has_comments || has_form_controls || has_preserved_vml;
            if !needs_vml && !has_comments {
                if controls_dirty {
                    worksheet_controls.insert(sheet_idx, Vec::new());
                }
                continue;
            }

            if has_comments {
                let comment_path = original_comment_paths
                    .iter()
                    .find(|path| reusable(path, &claimed_part_paths))
                    .cloned()
                    .unwrap_or_else(|| {
                        next_numbered_package_path(&allocated_comment_paths, "xl/comments", ".xml")
                    });
                let folded = comment_path.to_ascii_lowercase();
                for allocated in [
                    &mut allocated_comment_paths,
                    &mut allocated_vml_paths,
                    &mut allocated_control_paths,
                ] {
                    allocated.insert(comment_path.clone());
                    allocated.insert(folded.clone());
                }
                claimed_part_paths.insert(folded);
                let part_name = format!("/{}", comment_path);
                register_owned_override(&mut content_types, &part_name, mime_types::COMMENTS);

                let target = relative_relationship_target(&sheet_path, &comment_path);
                let rels = worksheet_rels
                    .entry(sheet_idx)
                    .or_insert_with(default_relationships);
                let rid = crate::sheet::next_rid(&rels.relationships);
                rels.relationships.push(Relationship {
                    id: rid,
                    rel_type: rel_types::COMMENTS.to_string(),
                    target,
                    target_mode: None,
                });
                comment_parts_to_write.push((sheet_idx, comment_path));
            }

            if !needs_vml {
                continue;
            }

            // Regenerate only owned shapes while preserving unrelated VML.
            let vml_path = original_vml_paths
                .iter()
                .find(|path| reusable(path, &claimed_part_paths))
                .cloned()
                .unwrap_or_else(|| {
                    next_numbered_package_path(
                        &allocated_vml_paths,
                        "xl/drawings/vmlDrawing",
                        ".vml",
                    )
                });
            let folded = vml_path.to_ascii_lowercase();
            for allocated in [
                &mut allocated_comment_paths,
                &mut allocated_vml_paths,
                &mut allocated_control_paths,
            ] {
                allocated.insert(vml_path.clone());
                allocated.insert(folded.clone());
            }
            claimed_part_paths.insert(folded);
            let mut vml_bytes = self
                .sheet_vml
                .get(sheet_idx)
                .and_then(|v| v.as_ref())
                .cloned();

            if has_comments
                && !vml_bytes
                    .as_deref()
                    .is_some_and(|vml| String::from_utf8_lossy(vml).contains("ObjectType=\"Note\""))
            {
                let comments = self.sheet_comments[sheet_idx].as_ref().unwrap();
                let cells: Vec<&str> = comments
                    .comment_list
                    .comments
                    .iter()
                    .map(|comment| comment.r#ref.as_str())
                    .collect();
                vml_bytes = Some(match vml_bytes {
                    Some(existing) => {
                        let start_id = crate::control::next_vml_shape_id(&existing);
                        crate::vml::merge_vml_comments(&existing, &cells, start_id)
                    }
                    None => crate::vml::build_vml_drawing(&cells).into_bytes(),
                });
            }

            if controls_dirty && has_form_controls {
                let controls = &self.sheet_form_controls[sheet_idx];
                if raw_control_shape_ids.len() > controls.len() {
                    return Err(Error::InvalidArgument(
                        "cannot safely preserve existing form controls".to_string(),
                    ));
                }
                let new_controls = &controls[raw_control_shape_ids.len()..];
                let start_id = vml_bytes
                    .as_deref()
                    .map(crate::control::next_vml_shape_id)
                    .unwrap_or(1025);
                let last_shape_id = start_id
                    .checked_add(new_controls.len().saturating_sub(1))
                    .ok_or_else(|| {
                        Error::InvalidArgument("form control shape ID overflow".to_string())
                    })?;
                if (!new_controls.is_empty() && last_shape_id > 67_098_623)
                    || raw_control_shape_ids
                        .iter()
                        .any(|shape_id| *shape_id > 67_098_623)
                {
                    return Err(Error::InvalidArgument(
                        "form control shape IDs exceed Excel's supported range".to_string(),
                    ));
                }
                if !new_controls.is_empty() {
                    vml_bytes = Some(match vml_bytes {
                        Some(existing) => {
                            crate::control::merge_vml_controls(&existing, new_controls, start_id)
                        }
                        None => {
                            crate::control::build_form_control_vml(new_controls, 1025).into_bytes()
                        }
                    });
                }

                let mut shape_ids = raw_control_shape_ids.clone();
                shape_ids.extend((0..new_controls.len()).map(|offset| start_id + offset));

                let rels = worksheet_rels
                    .entry(sheet_idx)
                    .or_insert_with(default_relationships);
                let preserved_by_shape: HashMap<usize, (String, String)> = retained_control_entries
                    .drain(..)
                    .map(|(shape_id, rid, name)| (shape_id, (rid, name)))
                    .collect();
                let mut control_entries = Vec::with_capacity(controls.len());
                for (offset, (shape_id, control)) in shape_ids.into_iter().zip(controls).enumerate()
                {
                    if let Some((rid, name)) = preserved_by_shape.get(&shape_id) {
                        if rels.relationships.iter().any(|relationship| {
                            relationship.id == *rid
                                && relationship.rel_type == rel_types::CONTROL_PROPERTIES
                        }) {
                            control_entries.push((shape_id, rid.clone(), name.clone()));
                            continue;
                        }
                    }
                    let control_path = next_control_property_path(&allocated_control_paths);
                    allocated_control_paths.insert(control_path.clone());
                    let rid = crate::sheet::next_rid(&rels.relationships);
                    rels.relationships.push(Relationship {
                        id: rid.clone(),
                        rel_type: rel_types::CONTROL_PROPERTIES.to_string(),
                        target: relative_relationship_target(&sheet_path, &control_path),
                        target_mode: None,
                    });
                    content_types.overrides.push(ContentTypeOverride {
                        part_name: format!("/{control_path}"),
                        content_type: mime_types::CONTROL_PROPERTIES.to_string(),
                    });
                    control_parts_to_write.push((
                        control_path,
                        crate::control::build_control_property_xml(control),
                    ));
                    control_entries.push((
                        shape_id,
                        rid,
                        format!("{} {}", control.control_type.object_type(), offset + 1),
                    ));
                }
                worksheet_controls.insert(sheet_idx, control_entries);
            }

            let Some(vml_bytes) = vml_bytes else {
                continue;
            };

            let vml_part_name = format!("/{}", vml_path);
            register_owned_override(&mut content_types, &vml_part_name, mime_types::VML_DRAWING);

            let rels = worksheet_rels
                .entry(sheet_idx)
                .or_insert_with(default_relationships);
            let vml_target = relative_relationship_target(&sheet_path, &vml_path);
            let vml_rid = crate::sheet::next_rid(&rels.relationships);
            rels.relationships.push(Relationship {
                id: vml_rid.clone(),
                rel_type: rel_types::VML_DRAWING.to_string(),
                target: vml_target,
                target_mode: None,
            });

            legacy_drawing_rids.insert(sheet_idx, vml_rid);
            vml_parts_to_write.push((sheet_idx, vml_path, vml_bytes));
            has_any_vml = true;
        }

        if !removed_control_paths.is_empty() {
            content_types.overrides.retain(|entry| {
                let path = entry.part_name.trim_start_matches('/');
                !removed_control_paths.contains(path)
            });
        }

        // Add vml extension default content type if needed.
        if has_any_vml && !content_types.defaults.iter().any(|d| d.extension == "vml") {
            content_types.defaults.push(ContentTypeDefault {
                extension: "vml".to_string(),
                content_type: mime_types::VML_DRAWING.to_string(),
            });
        }

        // Synchronize table parts with worksheet relationships and content types.
        // Also build tableParts references for each worksheet.
        // In Lazy mode, untouched deferred tables should remain pass-through.
        // Once table data is mutated (or new live tables exist), we fully
        // resynchronize worksheet rels/content types/tableParts.
        use crate::workbook::aux::AuxCategory;
        let mut table_parts_by_sheet: HashMap<usize, Vec<String>> = HashMap::new();
        let should_sync_tables = !has_deferred
            || self.deferred_parts.is_dirty(AuxCategory::Tables)
            || !self.tables.is_empty();
        if should_sync_tables {
            for (sheet_idx, _) in self.worksheets.iter().enumerate() {
                if let Some(rels) = worksheet_rels.get_mut(&sheet_idx) {
                    rels.relationships
                        .retain(|r| r.rel_type != rel_types::TABLE);
                }
            }
            content_types
                .overrides
                .retain(|o| o.content_type != mime_types::TABLE);
        }
        for (table_path, _table_xml, sheet_idx) in &self.tables {
            let part_name = format!("/{table_path}");
            content_types.overrides.push(ContentTypeOverride {
                part_name,
                content_type: mime_types::TABLE.to_string(),
            });

            let sheet_path = self.sheet_part_path(*sheet_idx);
            let target = relative_relationship_target(&sheet_path, table_path);
            let rels = worksheet_rels
                .entry(*sheet_idx)
                .or_insert_with(default_relationships);
            let rid = crate::sheet::next_rid(&rels.relationships);
            rels.relationships.push(Relationship {
                id: rid.clone(),
                rel_type: rel_types::TABLE.to_string(),
                target,
                target_mode: None,
            });
            table_parts_by_sheet
                .entry(*sheet_idx)
                .or_default()
                .push(rid);
        }

        let has_deferred_threaded = self
            .deferred_parts
            .has_category(crate::workbook::aux::AuxCategory::ThreadedComments)
            || self
                .deferred_parts
                .has_category(crate::workbook::aux::AuxCategory::PersonList);
        if !has_deferred_threaded {
            // Threaded-comment targets are sheet-index based, so rebuild the entire
            // relationship and override set after sheet lifecycle changes.
            content_types.overrides.retain(|override_entry| {
                override_entry.content_type
                    != sheetkit_xml::threaded_comment::THREADED_COMMENTS_CONTENT_TYPE
                    && override_entry.content_type
                        != sheetkit_xml::threaded_comment::PERSON_LIST_CONTENT_TYPE
            });
            for rels in worksheet_rels.values_mut() {
                rels.relationships.retain(|relationship| {
                    relationship.rel_type
                        != sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT
                });
            }
            workbook_rels.relationships.retain(|relationship| {
                relationship.rel_type != sheetkit_xml::threaded_comment::REL_TYPE_PERSON
            });
        }

        // Register threaded comment content types and relationships before writing.
        let has_any_threaded = self.sheet_threaded_comments.iter().any(|tc| tc.is_some());
        if has_any_threaded {
            for (i, tc) in self.sheet_threaded_comments.iter().enumerate() {
                if tc.is_some() {
                    let tc_path = format!("xl/threadedComments/threadedComment{}.xml", i + 1);
                    let tc_part_name = format!("/{tc_path}");
                    register_owned_override(
                        &mut content_types,
                        &tc_part_name,
                        sheetkit_xml::threaded_comment::THREADED_COMMENTS_CONTENT_TYPE,
                    );

                    let sheet_path = self.sheet_part_path(i);
                    let target = relative_relationship_target(&sheet_path, &tc_path);
                    let rels = worksheet_rels
                        .entry(i)
                        .or_insert_with(default_relationships);
                    let rid = crate::sheet::next_rid(&rels.relationships);
                    rels.relationships.push(Relationship {
                        id: rid,
                        rel_type: sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT
                            .to_string(),
                        target,
                        target_mode: None,
                    });
                }
            }

            let person_part_name = "/xl/persons/person.xml";
            register_owned_override(
                &mut content_types,
                person_part_name,
                sheetkit_xml::threaded_comment::PERSON_LIST_CONTENT_TYPE,
            );

            // Add person relationship to workbook_rels so Excel can discover the person list.
            let rid = crate::sheet::next_rid(&workbook_rels.relationships);
            workbook_rels.relationships.push(Relationship {
                id: rid,
                rel_type: sheetkit_xml::threaded_comment::REL_TYPE_PERSON.to_string(),
                target: "persons/person.xml".to_string(),
                target_mode: None,
            });
        }

        let raw_preserved_paths: HashSet<String> = self
            .unknown_parts
            .iter()
            .filter(|(path, _)| !is_vba_path(path))
            .map(|(path, _)| path.clone())
            .chain(
                self.deferred_parts
                    .remaining_parts()
                    .filter(|(path, _)| !is_vba_path(path))
                    .map(|(path, _)| path.to_string()),
            )
            .collect();
        let mut generated_lifecycle_paths: HashSet<String> = HashSet::from([
            "[Content_Types].xml".to_string(),
            "_rels/.rels".to_string(),
            "xl/workbook.xml".to_string(),
            "xl/_rels/workbook.xml.rels".to_string(),
            "xl/styles.xml".to_string(),
            "xl/sharedStrings.xml".to_string(),
        ]);
        generated_lifecycle_paths
            .extend((0..self.worksheets.len()).map(|i| self.sheet_part_path(i)));
        generated_lifecycle_paths
            .extend(comment_parts_to_write.iter().map(|(_, path)| path.clone()));
        generated_lifecycle_paths
            .extend(vml_parts_to_write.iter().map(|(_, path, _)| path.clone()));
        generated_lifecycle_paths
            .extend(control_parts_to_write.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths.extend(self.drawings.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths.extend(self.charts.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths.extend(self.raw_charts.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths.extend(self.raw_graph_parts.keys().cloned());
        generated_lifecycle_paths.extend(self.images.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths.extend(self.tables.iter().map(|(path, _, _)| path.clone()));
        generated_lifecycle_paths.extend(self.pivot_tables.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths
            .extend(self.pivot_cache_defs.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths.extend(
            self.pivot_cache_records
                .iter()
                .map(|(path, _)| path.clone()),
        );
        generated_lifecycle_paths.extend(self.slicer_defs.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths.extend(self.slicer_caches.iter().map(|(path, _)| path.clone()));
        generated_lifecycle_paths.extend(
            worksheet_rels
                .keys()
                .map(|sheet_idx| relationship_part_path(&self.sheet_part_path(*sheet_idx))),
        );
        generated_lifecycle_paths.extend(self.drawing_rels.keys().filter_map(|drawing_idx| {
            self.drawings
                .get(*drawing_idx)
                .map(|(path, _)| relationship_part_path(path))
        }));
        if self.theme_xml.is_some() {
            generated_lifecycle_paths.insert("xl/theme/theme1.xml".to_string());
        }
        if emits_vba {
            generated_lifecycle_paths.insert("xl/vbaProject.bin".to_string());
        }
        if self.core_properties.is_some() {
            generated_lifecycle_paths.insert("docProps/core.xml".to_string());
        }
        if self.app_properties.is_some() {
            generated_lifecycle_paths.insert("docProps/app.xml".to_string());
        }
        if self.custom_properties.is_some() {
            generated_lifecycle_paths.insert("docProps/custom.xml".to_string());
        }
        generated_lifecycle_paths.extend(self.raw_doc_props.keys().cloned());
        if has_any_threaded {
            generated_lifecycle_paths.extend(
                self.sheet_threaded_comments
                    .iter()
                    .enumerate()
                    .filter(|(_, threaded)| threaded.is_some())
                    .map(|(i, _)| format!("xl/threadedComments/threadedComment{}.xml", i + 1)),
            );
            generated_lifecycle_paths.insert("xl/persons/person.xml".to_string());
        }
        if let Some(conflict) = generated_lifecycle_paths
            .intersection(&raw_preserved_paths)
            .next()
        {
            return Err(Error::InvalidArgument(format!(
                "cannot save because owned part path '{conflict}' conflicts with preserved raw data"
            )));
        }
        drop_conflicting_content_types(
            &mut content_types,
            &generated_lifecycle_paths,
            &raw_preserved_paths,
        );

        // [Content_Types].xml
        write_xml_part(
            zip,
            "[Content_Types].xml",
            &content_types,
            options,
            limits.xml_part_bytes,
        )?;

        // _rels/.rels
        write_xml_part(
            zip,
            "_rels/.rels",
            &self.package_rels,
            options,
            limits.xml_part_bytes,
        )?;

        // xl/workbook.xml
        let slicer_index = self.table_slicer_index();
        let slicer_cache_rids: Vec<(&str, Option<bool>)> = workbook_rels
            .relationships
            .iter()
            .filter(|rel| rel.rel_type == rel_types::SLICER_CACHE)
            .map(|rel| {
                let path = resolve_relationship_target("xl/workbook.xml", &rel.target);
                (rel.id.as_str(), slicer_index.cache_is_table(&path))
            })
            .collect();
        let workbook_needs_slicer_extensions = !slicer_cache_rids.is_empty();
        if workbook_needs_slicer_extensions {
            let raw = self.raw_workbook_xml.as_deref();
            let xml = serialize_workbook_with_slicer_extensions(
                &self.workbook_xml,
                raw,
                &slicer_cache_rids,
            )?;
            write_generated_xml_part(zip, "xl/workbook.xml", &xml, options, limits.xml_part_bytes)?;
        } else if let (Some(raw), Some(baseline)) =
            (&self.raw_workbook_xml, &self.workbook_xml_baseline)
        {
            if self.workbook_xml == *baseline {
                write_bytes_part(zip, "xl/workbook.xml", raw, options, limits.xml_part_bytes)?;
            } else {
                write_xml_part(
                    zip,
                    "xl/workbook.xml",
                    &self.workbook_xml,
                    options,
                    limits.xml_part_bytes,
                )?;
            }
        } else {
            write_xml_part(
                zip,
                "xl/workbook.xml",
                &self.workbook_xml,
                options,
                limits.xml_part_bytes,
            )?;
        }

        // xl/_rels/workbook.xml.rels
        write_xml_part(
            zip,
            "xl/_rels/workbook.xml.rels",
            &workbook_rels,
            options,
            limits.xml_part_bytes,
        )?;

        // xl/worksheets/sheet{N}.xml
        for (i, (_name, ws_lock)) in self.worksheets.iter().enumerate() {
            let entry_name = self.sheet_part_path(i);
            let dirty = self.sheet_dirty.get(i).copied().unwrap_or(true);

            // If the sheet has streamed data, write it directly from the temp file.
            if let Some(streamed) = self.streamed_sheets.get(&i) {
                crate::stream::write_streamed_sheet(
                    zip,
                    &entry_name,
                    streamed,
                    part_options(
                        options,
                        streamed_worksheet_xml_bytes(streamed),
                        limits.xml_part_bytes,
                    ),
                    limits.xml_part_bytes,
                )?;
                continue;
            }

            // Copy-on-write passthrough: if the sheet has not been modified
            // (not dirty) and raw XML bytes are available, write them directly.
            // This avoids deserialize-then-serialize overhead for untouched
            // sheets. Dirty sheets always take the serialization path even if
            // raw bytes happen to still be present.
            //
            // The passthrough is also disabled when auxiliary parts (comments,
            // tables, sparklines) require XML injection into the worksheet,
            // since the raw bytes would lack those references.
            let sheet_path_for_slicers = self.sheet_part_path(i);
            let slicer_rids: Vec<(&str, Option<bool>)> = worksheet_rels
                .get(&i)
                .map(|rels| {
                    rels.relationships
                        .iter()
                        .filter(|rel| rel.rel_type == rel_types::SLICER)
                        .map(|rel| {
                            let path =
                                resolve_relationship_target(&sheet_path_for_slicers, &rel.target);
                            (rel.id.as_str(), slicer_index.slicer_part_is_table(&path))
                        })
                        .collect()
                })
                .unwrap_or_default();
            let needs_aux_injection = legacy_drawing_rids.contains_key(&i)
                || table_parts_by_sheet.contains_key(&i)
                || !slicer_rids.is_empty()
                || self
                    .sheet_sparklines
                    .get(i)
                    .is_some_and(|sparklines| !sparklines.is_empty());
            let included = self.sheet_included.get(i).copied().unwrap_or(true);
            let package_backed = self.sheet_package_backed.get(i).copied().unwrap_or(false);
            if !dirty && (!included || !needs_aux_injection) {
                if let Some(Some(raw_bytes)) = self.raw_sheet_xml.get(i) {
                    write_bytes_part(zip, &entry_name, raw_bytes, options, limits.xml_part_bytes)?;
                    continue;
                }
                if package_backed {
                    let source = self.package_source.as_ref().ok_or_else(|| {
                        Error::Internal("package-backed sheet has no source".to_string())
                    })?;
                    source.raw_copy_part(&entry_name, zip)?;
                    continue;
                }
            }

            // For non-dirty sheets that need aux injection (comments/tables),
            // or lazy/deferred sheets whose OnceLock is uninitialized, hydrate
            // from raw bytes. We intentionally avoid worksheet_ref_by_index
            // here because it applies sheet_rows truncation, which would cause
            // data loss on save for sheets that were never read by the user.
            //
            // Filtered-out sheets (via OpenOptions::sheets) have their OnceLock
            // initialized with an empty placeholder while raw_sheet_xml holds
            // the real data. We must prefer raw bytes over the placeholder.
            let hydrated_for_save: WorksheetXml;
            let ws = if !dirty {
                if let Some(Some(raw_bytes)) = self.raw_sheet_xml.get(i) {
                    hydrated_for_save = deserialize_worksheet_xml(
                        raw_bytes,
                        &self.limits.open,
                        self.limits.event_buffer,
                    )?;
                    &hydrated_for_save
                } else if package_backed && self.package_source.is_some() && included {
                    hydrated_for_save = self.deserialize_package_sheet_for_save(i)?;
                    &hydrated_for_save
                } else {
                    match ws_lock.get() {
                        Some(ws) => ws,
                        None => continue,
                    }
                }
            } else if !included
                && !self.sheet_materialized.get(i).copied().unwrap_or(true)
                && package_backed
                && self.package_source.is_some()
            {
                // Auxiliary-only mutations can dirty an excluded sheet while
                // its typed worksheet is still the empty filter placeholder.
                // Merge those auxiliary changes into the complete pinned
                // package worksheet rather than serializing the placeholder.
                hydrated_for_save = self.deserialize_package_sheet_for_save(i)?;
                &hydrated_for_save
            } else {
                match ws_lock.get() {
                    Some(ws) => ws,
                    None => {
                        if let Some(Some(raw_bytes)) = self.raw_sheet_xml.get(i) {
                            hydrated_for_save = deserialize_worksheet_xml(
                                raw_bytes,
                                &self.limits.open,
                                self.limits.event_buffer,
                            )?;
                            &hydrated_for_save
                        } else if package_backed && self.package_source.is_some() && included {
                            hydrated_for_save = self.deserialize_package_sheet_for_save(i)?;
                            &hydrated_for_save
                        } else {
                            continue;
                        }
                    }
                }
            };

            let empty_sparklines: Vec<crate::sparkline::SparklineConfig> = vec![];
            let sparklines = self.sheet_sparklines.get(i).unwrap_or(&empty_sparklines);
            let legacy_rid = legacy_drawing_rids.get(&i).map(|s| s.as_str());
            let sheet_table_rids = table_parts_by_sheet.get(&i);
            let stale_table_parts =
                should_sync_tables && sheet_table_rids.is_none() && ws.table_parts.is_some();
            let has_extras = legacy_rid.is_some()
                || !sparklines.is_empty()
                || sheet_table_rids.is_some()
                || stale_table_parts
                || !slicer_rids.is_empty()
                || self.sheet_controls_dirty.get(i).copied().unwrap_or(false);

            if !has_extras {
                write_worksheet_part(zip, &entry_name, ws, options, limits.xml_part_bytes)?;
            } else {
                let ws_to_serialize;
                let ws_ref = if let Some(rids) = sheet_table_rids {
                    ws_to_serialize = {
                        let mut cloned = ws.clone();
                        use sheetkit_xml::worksheet::{TablePart, TableParts};
                        cloned.table_parts = Some(TableParts {
                            count: Some(rids.len() as u32),
                            table_parts: rids
                                .iter()
                                .map(|rid| TablePart { r_id: rid.clone() })
                                .collect(),
                        });
                        cloned
                    };
                    &ws_to_serialize
                } else if stale_table_parts {
                    ws_to_serialize = {
                        let mut cloned = ws.clone();
                        cloned.table_parts = None;
                        cloned
                    };
                    &ws_to_serialize
                } else {
                    ws
                };
                let retained_extension = self
                    .raw_sheet_xml
                    .get(i)
                    .and_then(|raw| raw.as_deref())
                    .or_else(|| {
                        self.raw_sheet_extensions
                            .get(i)
                            .and_then(|raw| raw.as_deref())
                    });
                let package_extension = if retained_extension.is_none() && package_backed {
                    self.package_source
                        .as_ref()
                        .map(|source| {
                            source.worksheet_extension_fragment(&entry_name, &self.limits.open)
                        })
                        .transpose()?
                        .flatten()
                } else {
                    None
                };
                let raw_sheet = retained_extension.or(package_extension.as_deref());
                let xml = serialize_worksheet_with_slicer_extras(
                    ws_ref,
                    sparklines,
                    legacy_rid,
                    raw_sheet,
                    &slicer_rids,
                    worksheet_controls.get(&i).map(Vec::as_slice).unwrap_or(&[]),
                    self.sheet_controls_dirty.get(i).copied().unwrap_or(false),
                )?;
                write_generated_xml_part(zip, &entry_name, &xml, options, limits.xml_part_bytes)?;
            }
        }

        // xl/styles.xml
        write_xml_part(
            zip,
            "xl/styles.xml",
            &self.stylesheet,
            options,
            limits.xml_part_bytes,
        )?;

        // xl/sharedStrings.xml -- write from the runtime SST
        write_shared_strings_part(
            zip,
            "xl/sharedStrings.xml",
            &self.sst_runtime,
            options,
            limits.xml_part_bytes,
        )?;

        // Write hydrated comments at their retained or newly allocated paths.
        for (sheet_idx, path) in &comment_parts_to_write {
            if let Some(comments) = self.sheet_comments[*sheet_idx].as_ref() {
                write_xml_part(zip, path, comments, options, limits.xml_part_bytes)?;
            }
        }

        // xl/drawings/vmlDrawing{N}.vml -- write VML drawing parts
        for (_sheet_idx, vml_path, vml_bytes) in &vml_parts_to_write {
            write_bytes_part(zip, vml_path, vml_bytes, options, limits.xml_part_bytes)?;
        }

        for (path, xml) in &control_parts_to_write {
            write_bytes_part(zip, path, xml.as_bytes(), options, limits.xml_part_bytes)?;
        }

        let mut emitted_graph_paths: HashSet<String> = HashSet::new();

        // xl/drawings/drawing{N}.xml -- write drawing parts
        for (path, drawing) in &self.drawings {
            if let Some(bytes) = self.clean_raw_graph_part(path) {
                write_bytes_part(zip, path, bytes, options, limits.xml_part_bytes)?;
            } else {
                write_xml_part(zip, path, drawing, options, limits.xml_part_bytes)?;
            }
            emitted_graph_paths.insert(path.clone());
        }

        // xl/charts/chart{N}.xml -- write chart parts
        for (path, chart) in &self.charts {
            if let Some(bytes) = self.clean_raw_graph_part(path) {
                write_bytes_part(zip, path, bytes, options, limits.xml_part_bytes)?;
            } else {
                write_xml_part(zip, path, chart, options, limits.xml_part_bytes)?;
            }
            emitted_graph_paths.insert(path.clone());
        }
        for (path, data) in &self.raw_charts {
            if self.charts.iter().any(|(p, _)| p == path) {
                continue;
            }
            write_bytes_part(
                zip,
                path,
                self.clean_raw_graph_part(path).unwrap_or(data),
                options,
                limits.xml_part_bytes,
            )?;
            emitted_graph_paths.insert(path.clone());
        }

        // xl/media/image{N}.{ext} -- write image data
        for (path, data) in &self.images {
            write_package_bytes_part(zip, path, data, options, limits.xml_part_bytes)?;
        }

        // xl/worksheets/_rels/sheet{N}.xml.rels -- write worksheet relationships
        for (sheet_idx, rels) in &worksheet_rels {
            let sheet_path = self.sheet_part_path(*sheet_idx);
            let path = relationship_part_path(&sheet_path);
            write_xml_part(zip, &path, rels, options, limits.xml_part_bytes)?;
        }

        // xl/drawings/_rels/drawing{N}.xml.rels -- write drawing relationships
        for (drawing_idx, rels) in &self.drawing_rels {
            if let Some((drawing_path, _)) = self.drawings.get(*drawing_idx) {
                let path = relationship_part_path(drawing_path);
                if let Some(bytes) = self.clean_raw_graph_part(&path) {
                    write_bytes_part(zip, &path, bytes, options, limits.xml_part_bytes)?;
                } else {
                    write_xml_part(zip, &path, rels, options, limits.xml_part_bytes)?;
                }
                emitted_graph_paths.insert(path);
            }
        }

        // Raw drawing or relationship parts that could not be parsed eagerly.
        for (path, data) in &self.raw_graph_parts {
            if self.dirty_graph_parts.contains(path) || emitted_graph_paths.contains(path) {
                continue;
            }
            write_bytes_part(zip, path, data, options, limits.xml_part_bytes)?;
        }

        // xl/pivotTables/pivotTable{N}.xml
        for (path, pt) in &self.pivot_tables {
            write_xml_part(zip, path, pt, options, limits.xml_part_bytes)?;
        }

        // xl/pivotCache/pivotCacheDefinition{N}.xml
        for (path, pcd) in &self.pivot_cache_defs {
            write_xml_part(zip, path, pcd, options, limits.xml_part_bytes)?;
        }

        // xl/pivotCache/pivotCacheRecords{N}.xml
        for (path, pcr) in &self.pivot_cache_records {
            let cache_definition =
                self.pivot_cache_defs
                    .iter()
                    .find_map(|(definition_path, definition)| {
                        let rels_path = relationship_part_path(definition_path);
                        let bytes = self
                            .raw_graph_parts
                            .get(&rels_path)
                            .map(Vec::as_slice)
                            .or_else(|| {
                                self.unknown_parts
                                    .iter()
                                    .find(|(unknown_path, _)| unknown_path == &rels_path)
                                    .map(|(_, bytes)| bytes.as_slice())
                            })?;
                        let relationships = xml_from_reader::<_, Relationships>(bytes).ok()?;
                        relationships
                            .relationships
                            .iter()
                            .any(|relationship| {
                                relationship.rel_type == rel_types::PIVOT_CACHE_RECORDS
                                    && resolve_relationship_target(
                                        definition_path,
                                        &relationship.target,
                                    ) == *path
                            })
                            .then_some(definition)
                    });
            let xml = if let Some(definition) = cache_definition {
                serialize_pivot_cache_records(pcr, definition)?
            } else {
                serialize_xml(pcr)?
            };
            write_generated_xml_part(zip, path, &xml, options, limits.xml_part_bytes)?;
        }

        // xl/tables/table{N}.xml
        for (path, table_xml, _sheet_idx) in &self.tables {
            if let Some(raw) = table_xml.unchanged_source() {
                write_bytes_part(zip, path, raw.as_bytes(), options, limits.xml_part_bytes)?;
            } else {
                write_xml_part(zip, path, table_xml, options, limits.xml_part_bytes)?;
            }
        }

        // xl/slicers/slicer{N}.xml
        for (path, sd) in &self.slicer_defs {
            write_xml_part(zip, path, sd, options, limits.xml_part_bytes)?;
        }

        // xl/slicerCaches/slicerCache{N}.xml (manual serialization)
        for (path, scd) in &self.slicer_caches {
            let xml_str = format!(
                "{}\n{}",
                XML_DECLARATION,
                sheetkit_xml::slicer::serialize_slicer_cache(scd),
            );
            write_generated_xml_part(zip, path, &xml_str, options, limits.xml_part_bytes)?;
        }

        // xl/theme/theme1.xml
        {
            let default_theme = crate::theme::default_theme_xml();
            let theme_bytes = self.theme_xml.as_deref().unwrap_or(&default_theme);
            write_bytes_part(
                zip,
                "xl/theme/theme1.xml",
                theme_bytes,
                options,
                limits.xml_part_bytes,
            )?;
        }

        // xl/vbaProject.bin -- write VBA blob if present
        if let Some(blob) = self.vba_blob.as_ref().filter(|_| emits_vba) {
            write_package_bytes_part(
                zip,
                "xl/vbaProject.bin",
                blob,
                options,
                limits.xml_part_bytes,
            )?;
        }

        // docProps/core.xml
        if let Some(raw) = self.clean_raw_doc_prop("docProps/core.xml") {
            write_bytes_part(
                zip,
                "docProps/core.xml",
                raw,
                options,
                limits.xml_part_bytes,
            )?;
        } else if let Some(ref props) = self.core_properties {
            let xml_str = sheetkit_xml::doc_props::serialize_core_properties(props);
            write_generated_xml_part(
                zip,
                "docProps/core.xml",
                &xml_str,
                options,
                limits.xml_part_bytes,
            )?;
        }

        // docProps/app.xml
        if let Some(raw) = self.clean_raw_doc_prop("docProps/app.xml") {
            write_bytes_part(zip, "docProps/app.xml", raw, options, limits.xml_part_bytes)?;
        } else if let Some(ref props) = self.app_properties {
            write_xml_part(
                zip,
                "docProps/app.xml",
                props,
                options,
                limits.xml_part_bytes,
            )?;
        }

        // docProps/custom.xml
        if let Some(raw) = self.clean_raw_doc_prop("docProps/custom.xml") {
            write_bytes_part(
                zip,
                "docProps/custom.xml",
                raw,
                options,
                limits.xml_part_bytes,
            )?;
        } else if let Some(ref props) = self.custom_properties {
            let xml_str = sheetkit_xml::doc_props::serialize_custom_properties(props);
            write_generated_xml_part(
                zip,
                "docProps/custom.xml",
                &xml_str,
                options,
                limits.xml_part_bytes,
            )?;
        }

        // xl/threadedComments/threadedComment{N}.xml
        if has_any_threaded {
            for (i, tc) in self.sheet_threaded_comments.iter().enumerate() {
                if let Some(ref tc_data) = tc {
                    let tc_path = format!("xl/threadedComments/threadedComment{}.xml", i + 1);
                    write_xml_part(zip, &tc_path, tc_data, options, limits.xml_part_bytes)?;
                }
            }
            write_xml_part(
                zip,
                "xl/persons/person.xml",
                &self.person_list,
                options,
                limits.xml_part_bytes,
            )?;
        }

        // Write back unknown parts preserved from the original file.
        for (path, data) in &self.unknown_parts {
            if removed_control_paths.contains(path) || is_vba_path(path) {
                continue;
            }
            write_package_bytes_part(zip, path, data, options, limits.xml_part_bytes)?;
        }

        // Write back deferred parts from Lazy open (raw bytes, unparsed).
        // Skip any path that was already written by the normal code above. This
        // prevents duplicate ZIP entries when an auxiliary part (comments, doc
        // properties, etc.) is mutated after a Lazy open.
        if self.deferred_parts.has_any() {
            let mut emitted_owned: HashSet<String> = HashSet::new();
            // Essential parts always written.
            emitted_owned.insert("[Content_Types].xml".to_string());
            emitted_owned.insert("_rels/.rels".to_string());
            emitted_owned.insert("xl/workbook.xml".to_string());
            emitted_owned.insert("xl/_rels/workbook.xml.rels".to_string());
            emitted_owned.insert("xl/styles.xml".to_string());
            emitted_owned.insert("xl/sharedStrings.xml".to_string());
            emitted_owned.insert("xl/theme/theme1.xml".to_string());
            // Per-sheet worksheet paths.
            for i in 0..self.worksheets.len() {
                emitted_owned.insert(self.sheet_part_path(i));
            }
            for (i, comments) in self.sheet_comments.iter().enumerate() {
                if comments.is_some() {
                    emitted_owned.insert(format!("xl/comments{}.xml", i + 1));
                }
            }
            for (_sheet_idx, vml_path, _) in &vml_parts_to_write {
                emitted_owned.insert(vml_path.clone());
            }
            for (path, _) in &control_parts_to_write {
                emitted_owned.insert(path.clone());
            }
            for (path, _) in &self.drawings {
                emitted_owned.insert(path.clone());
            }
            for (path, _) in &self.charts {
                emitted_owned.insert(path.clone());
            }
            for (path, _) in &self.raw_charts {
                emitted_owned.insert(path.clone());
            }
            emitted_owned.extend(self.raw_graph_parts.keys().cloned());
            for (path, _) in &self.images {
                emitted_owned.insert(path.clone());
            }
            for sheet_idx in worksheet_rels.keys() {
                let sheet_path = self.sheet_part_path(*sheet_idx);
                emitted_owned.insert(relationship_part_path(&sheet_path));
            }
            for drawing_idx in self.drawing_rels.keys() {
                if let Some((drawing_path, _)) = self.drawings.get(*drawing_idx) {
                    emitted_owned.insert(relationship_part_path(drawing_path));
                }
            }
            for (path, _) in &self.pivot_tables {
                emitted_owned.insert(path.clone());
            }
            for (path, _) in &self.pivot_cache_defs {
                emitted_owned.insert(path.clone());
            }
            for (path, _) in &self.pivot_cache_records {
                emitted_owned.insert(path.clone());
            }
            for (path, _, _) in &self.tables {
                emitted_owned.insert(path.clone());
            }
            for (path, _) in &self.slicer_defs {
                emitted_owned.insert(path.clone());
            }
            for (path, _) in &self.slicer_caches {
                emitted_owned.insert(path.clone());
            }
            if emits_vba || !preserves_vba {
                emitted_owned.insert("xl/vbaProject.bin".to_string());
            }
            if self.core_properties.is_some() {
                emitted_owned.insert("docProps/core.xml".to_string());
            }
            if self.app_properties.is_some() {
                emitted_owned.insert("docProps/app.xml".to_string());
            }
            if self.custom_properties.is_some() {
                emitted_owned.insert("docProps/custom.xml".to_string());
            }
            emitted_owned.extend(self.raw_doc_props.keys().cloned());
            if has_any_threaded {
                for (i, tc) in self.sheet_threaded_comments.iter().enumerate() {
                    if tc.is_some() {
                        emitted_owned
                            .insert(format!("xl/threadedComments/threadedComment{}.xml", i + 1));
                    }
                }
                emitted_owned.insert("xl/persons/person.xml".to_string());
            }
            for (path, _) in &self.unknown_parts {
                emitted_owned.insert(path.clone());
            }

            for (path, data) in self.deferred_parts.remaining_parts() {
                if emitted_owned.contains(path) || is_vba_path(path) {
                    continue;
                }
                write_package_bytes_part(zip, path, data, options, limits.xml_part_bytes)?;
            }
        }

        Ok(())
    }

    /// ASCII-folded names of parts that a save writes on behalf of an owner
    /// other than a sheet's comments or VML drawing. A comments or VML
    /// relationship target naming one of them must not be reused as that
    /// sheet's output path.
    fn foreign_comment_vml_part_paths(&self) -> HashSet<String> {
        let mut paths: HashSet<String> = [
            "[Content_Types].xml",
            "xl/workbook.xml",
            "xl/styles.xml",
            "xl/sharedStrings.xml",
            "xl/theme/theme1.xml",
            "xl/vbaProject.bin",
            "xl/persons/person.xml",
            "docProps/core.xml",
            "docProps/app.xml",
            "docProps/custom.xml",
        ]
        .into_iter()
        .map(str::to_string)
        .collect();
        paths.extend((0..self.worksheets.len()).map(|idx| self.sheet_part_path(idx)));
        paths.extend(
            self.sheet_threaded_comments
                .iter()
                .enumerate()
                .filter(|(_, threaded)| threaded.is_some())
                .map(|(idx, _)| format!("xl/threadedComments/threadedComment{}.xml", idx + 1)),
        );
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
        paths.extend(self.raw_doc_props.keys().cloned());
        paths.extend(self.unknown_parts.iter().map(|(path, _)| path.clone()));
        paths.extend(
            self.deferred_parts
                .remaining_parts()
                .map(|(path, _)| path.to_string()),
        );
        paths
            .into_iter()
            .map(|path| path.to_ascii_lowercase())
            .collect()
    }
}
