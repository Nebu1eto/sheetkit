//! Slicers: creation, listing and removal.

use super::*;

impl Workbook {
    /// Look up a table by name across all sheets. Returns a reference to the
    /// table XML, path, and sheet index from the main table storage.
    fn find_table_by_name(
        &self,
        name: &str,
    ) -> Option<(&String, &sheetkit_xml::table::TableXml, usize)> {
        self.tables
            .iter()
            .find(|(_, t, _)| t.name == name)
            .map(|(path, t, idx)| (path, t, *idx))
    }

    /// Add a slicer to a sheet targeting a table column.
    ///
    /// Creates the slicer definition, slicer cache, content type overrides,
    /// and worksheet relationships needed for Excel to render the slicer.
    /// The cache gets the workbook-scoped name `Slicer_` followed by the slicer
    /// name with `_` for each space. Returns `Error::InvalidArgument` when a
    /// defined name of the workbook or a table already has that name in any
    /// letter case.
    pub fn add_slicer(&mut self, sheet: &str, config: &crate::slicer::SlicerConfig) -> Result<()> {
        use sheetkit_xml::content_types::ContentTypeOverride;
        use sheetkit_xml::slicer::{
            SlicerCacheDefinition, SlicerDefinition, SlicerDefinitions, TableSlicerCache,
        };

        self.hydrate_slicers();
        self.hydrate_tables()?;
        crate::slicer::validate_slicer_config(config)?;

        let sheet_idx = self.sheet_index(sheet)?;

        // Check for duplicate name across all slicer definitions.
        for (_, sd) in &self.slicer_defs {
            for s in &sd.slicers {
                if s.name == config.name {
                    return Err(Error::SlicerAlreadyExists {
                        name: config.name.clone(),
                    });
                }
            }
        }

        let cache_name = crate::slicer::slicer_cache_name(&config.name);
        let cache_key = crate::defined_names::name_conflict_key(&cache_name);
        if self
            .workbook_xml
            .defined_names
            .as_ref()
            .is_some_and(|names| {
                names.defined_names.iter().any(|defined| {
                    defined.local_sheet_id.is_none()
                        && crate::defined_names::name_conflict_key(&defined.name) == cache_key
                })
            })
        {
            return Err(Error::InvalidArgument(format!(
                "slicer cache name already exists: {cache_name}"
            )));
        }
        // The cache gets a defined name, and those share one namespace with tables.
        if self.table_name_taken(&cache_name) {
            return Err(Error::InvalidArgument(format!(
                "slicer cache name conflicts with a table name: {cache_name}"
            )));
        }
        let caption = config
            .caption
            .clone()
            .unwrap_or_else(|| config.column_name.clone());

        // Allocate package paths from the complete occupied graph, not vector
        // lengths; reopened workbooks commonly have sparse part numbers.
        let slicer_path = self.next_available_part_path("xl/slicers/slicer", ".xml");
        let cache_path = self.next_available_part_path("xl/slicerCaches/slicerCache", ".xml");

        // Build the slicer definition.
        let slicer_def = SlicerDefinition {
            name: config.name.clone(),
            cache: cache_name.clone(),
            caption: Some(caption),
            start_item: None,
            column_count: config.column_count,
            show_caption: config.show_caption,
            style: config.style.clone(),
            locked_position: None,
            row_height: crate::slicer::DEFAULT_ROW_HEIGHT_EMU,
        };

        let slicer_defs = SlicerDefinitions {
            xmlns: sheetkit_xml::namespaces::SLICER_2009.to_string(),
            xmlns_mc: Some(sheetkit_xml::namespaces::MC.to_string()),
            slicers: vec![slicer_def],
            source: Default::default(),
        };

        // Look up the actual table by name and validate it exists on this sheet.
        let (_path, table_xml, table_sheet_idx) = self
            .find_table_by_name(&config.table_name)
            .ok_or_else(|| Error::TableNotFound {
                name: config.table_name.clone(),
            })?;

        // The placement sheet may differ from the table's owner sheet.
        let _ = table_sheet_idx;

        // CT_TableSlicerCache uses tableColumn@id, not its vector position.
        let column = table_xml
            .table_columns
            .columns
            .iter()
            .find(|c| c.name == config.column_name)
            .ok_or_else(|| Error::TableColumnNotFound {
                table: config.table_name.clone(),
                column: config.column_name.clone(),
            })?;

        let real_table_id = table_xml.id;
        let real_column = column.id;

        // Build the slicer cache definition with real table metadata.
        let slicer_cache = SlicerCacheDefinition {
            name: cache_name.clone(),
            source_name: config.column_name.clone(),
            table_slicer_cache: Some(TableSlicerCache {
                table_id: real_table_id,
                column: real_column,
            }),
            source: Default::default(),
        };

        // Prove the anchor can be allocated before committing package state.
        self.validate_slicer_anchor(sheet_idx, &config.cell)?;
        crate::defined_names::set_defined_name(
            &mut self.workbook_xml,
            &cache_name,
            "#N/A",
            crate::defined_names::DefinedNameScope::Workbook,
            None,
        )?;

        // Store parts after all fallible validation has completed.
        self.slicer_defs.push((slicer_path.clone(), slicer_defs));
        self.slicer_caches.push((cache_path.clone(), slicer_cache));

        // Add content type overrides.
        for (path, content_type) in [
            (&slicer_path, mime_types::SLICER),
            (&cache_path, mime_types::SLICER_CACHE),
        ] {
            if !self
                .content_types
                .overrides
                .iter()
                .any(|entry| entry.part_name == format!("/{path}"))
            {
                self.content_types.overrides.push(ContentTypeOverride {
                    part_name: format!("/{path}"),
                    content_type: content_type.to_string(),
                });
            }
        }

        // Add workbook relationship for slicer cache.
        let wb_rid = crate::sheet::next_rid(&self.workbook_rels.relationships);
        self.workbook_rels.relationships.push(Relationship {
            id: wb_rid,
            rel_type: rel_types::SLICER_CACHE.to_string(),
            target: crate::workbook_paths::relative_relationship_target(
                "xl/workbook.xml",
                &cache_path,
            ),
            target_mode: None,
        });

        // Add worksheet relationship for slicer part.
        let ws_rid = self.next_worksheet_rid(sheet_idx);
        let sheet_path = self.sheet_part_path(sheet_idx);
        let slicer_target =
            crate::workbook_paths::relative_relationship_target(&sheet_path, &slicer_path);
        let ws_rels = self
            .worksheet_rels
            .entry(sheet_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        ws_rels.relationships.push(Relationship {
            id: ws_rid,
            rel_type: rel_types::SLICER.to_string(),
            target: slicer_target,
            target_mode: None,
        });

        self.add_slicer_anchor(
            sheet_idx,
            &config.cell,
            config.width.unwrap_or(crate::slicer::DEFAULT_WIDTH_PX),
            config.height.unwrap_or(crate::slicer::DEFAULT_HEIGHT_PX),
            &config.name,
            &config
                .caption
                .clone()
                .unwrap_or_else(|| config.column_name.clone()),
        )?;

        Ok(())
    }

    /// Get information about all slicers on a sheet.
    pub fn get_slicers(&self, sheet: &str) -> Result<Vec<crate::slicer::SlicerInfo>> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let sheet_idx = self.sheet_index(sheet)?;
        let mut result = Vec::new();
        let mut slicer_defs = self.slicer_defs.clone();
        let mut slicer_caches = self.slicer_caches.clone();
        let mut tables = self.tables.clone();

        if let Some(entries) = self.deferred_parts.entries(AuxCategory::Slicers) {
            for (path, bytes) in entries {
                if slicer_defs.iter().any(|(existing, _)| existing == path) {
                    continue;
                }
                if let Ok(sd) = crate::workbook::aux::parse_aux_xml::<
                    sheetkit_xml::slicer::SlicerDefinitions,
                >(path, bytes)
                {
                    slicer_defs.push((path.clone(), sd));
                }
            }
        }

        if let Some(entries) = self.deferred_parts.entries(AuxCategory::SlicerCaches) {
            for (path, bytes) in entries {
                if slicer_caches.iter().any(|(existing, _)| existing == path) {
                    continue;
                }
                if let Some(cache) = std::str::from_utf8(bytes)
                    .ok()
                    .and_then(sheetkit_xml::slicer::parse_slicer_cache)
                {
                    slicer_caches.push((path.clone(), cache));
                }
            }
        }

        let resolve_table_sheet_idx = |table_path: &str| -> usize {
            for (idx, rels) in &self.worksheet_rels {
                for rel in &rels.relationships {
                    if rel.rel_type != rel_types::TABLE {
                        continue;
                    }
                    let resolved = crate::workbook_paths::resolve_relationship_target(
                        &self.sheet_part_path(*idx),
                        &rel.target,
                    );
                    if resolved == table_path {
                        return *idx;
                    }
                }
            }
            0
        };

        if let Some(entries) = self.deferred_parts.entries(AuxCategory::Tables) {
            for (path, bytes) in entries {
                if tables.iter().any(|(existing, _, _)| existing == path) {
                    continue;
                }
                if let Ok(table_xml) = crate::workbook::aux::parse_aux_xml::<
                    sheetkit_xml::table::TableXml,
                >(path, bytes)
                {
                    let table_sheet_idx = resolve_table_sheet_idx(path);
                    tables.push((path.clone(), table_xml, table_sheet_idx));
                }
            }
        }

        // Find slicer parts referenced by this sheet's relationships.
        let empty_rels = Relationships {
            xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
            relationships: vec![],
        };
        let rels = self.worksheet_rels.get(&sheet_idx).unwrap_or(&empty_rels);

        let slicer_targets: Vec<String> = rels
            .relationships
            .iter()
            .filter(|r| r.rel_type == rel_types::SLICER)
            .map(|r| {
                let sheet_path = self.sheet_part_path(sheet_idx);
                crate::workbook_paths::resolve_relationship_target(&sheet_path, &r.target)
            })
            .collect();

        for (path, sd) in &slicer_defs {
            if !slicer_targets.contains(path) {
                continue;
            }
            for slicer in &sd.slicers {
                // Find the matching cache to get source info.
                let cache = slicer_caches.iter().find(|(_, sc)| sc.name == slicer.cache);

                let (table_name, column_name) = if let Some((_, sc)) = cache {
                    let tname = sc
                        .table_slicer_cache
                        .as_ref()
                        .and_then(|tsc| {
                            tables
                                .iter()
                                .find(|(_, t, _)| t.id == tsc.table_id)
                                .map(|(_, t, _)| t.name.clone())
                        })
                        .unwrap_or_default();
                    let cname = sc
                        .table_slicer_cache
                        .as_ref()
                        .and_then(|tsc| {
                            tables
                                .iter()
                                .find(|(_, t, _)| t.id == tsc.table_id)
                                .and_then(|(_, t, _)| {
                                    t.table_columns
                                        .columns
                                        .iter()
                                        .find(|column| column.id == tsc.column)
                                })
                                .map(|c| c.name.clone())
                        })
                        .unwrap_or_else(|| sc.source_name.clone());
                    (tname, cname)
                } else {
                    (String::new(), String::new())
                };

                result.push(crate::slicer::SlicerInfo {
                    name: slicer.name.clone(),
                    caption: slicer
                        .caption
                        .clone()
                        .unwrap_or_else(|| slicer.name.clone()),
                    table_name,
                    column_name,
                    style: slicer.style.clone(),
                });
            }
        }

        Ok(result)
    }

    /// Delete a slicer by name from a sheet.
    ///
    /// Removes the slicer definition, cache, content types, and relationships.
    /// The defined name of the cache goes too, but no name of a sheet and none
    /// that was given another value than `#N/A`.
    pub fn delete_slicer(&mut self, sheet: &str, name: &str) -> Result<()> {
        self.hydrate_slicers();
        let sheet_idx = self.sheet_index(sheet)?;
        let sheet_path = self.sheet_part_path(sheet_idx);
        let slicer_targets: Vec<String> = self
            .worksheet_rels
            .get(&sheet_idx)
            .into_iter()
            .flat_map(|relationships| &relationships.relationships)
            .filter(|relationship| relationship.rel_type == rel_types::SLICER)
            .map(|relationship| {
                crate::workbook_paths::resolve_relationship_target(
                    &sheet_path,
                    &relationship.target,
                )
            })
            .collect();

        let sd_idx = self
            .slicer_defs
            .iter()
            .position(|(path, definitions)| {
                slicer_targets.contains(path)
                    && definitions.slicers.iter().any(|slicer| slicer.name == name)
            })
            .ok_or_else(|| Error::SlicerNotFound {
                name: name.to_string(),
            })?;

        self.ensure_owned_drawing_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        self.ensure_owned_drawing_parsed(sheet_idx)?;
        self.ensure_hydrated(sheet_idx)?;

        let (sd_path, sd) = &self.slicer_defs[sd_idx];

        // Find the cache name linked to this slicer.
        let cache_name = sd
            .slicers
            .iter()
            .find(|s| s.name == name)
            .map(|s| s.cache.clone())
            .unwrap_or_default();

        // If this is the only slicer in this definitions part, remove the whole part.
        let remove_whole_part = sd.slicers.len() == 1;

        if remove_whole_part {
            let sd_path_clone = sd_path.clone();
            self.slicer_defs.remove(sd_idx);

            // Remove content type override.
            let sd_part = format!("/{}", sd_path_clone);
            self.content_types
                .overrides
                .retain(|o| o.part_name != sd_part);

            // Remove worksheet relationship pointing to this slicer part.
            if let Some(rels) = self.worksheet_rels.get_mut(&sheet_idx) {
                rels.relationships.retain(|r| {
                    if r.rel_type != rel_types::SLICER {
                        return true;
                    }
                    let target =
                        crate::workbook_paths::resolve_relationship_target(&sheet_path, &r.target);
                    target != sd_path_clone
                });
            }
        } else {
            // Remove just this slicer from the definitions.
            self.slicer_defs[sd_idx]
                .1
                .slicers
                .retain(|s| s.name != name);
        }

        let cache_is_still_used = self.slicer_defs.iter().any(|(_, definitions)| {
            definitions
                .slicers
                .iter()
                .any(|slicer| slicer.cache == cache_name)
        });

        // Remove the matching slicer cache after its final view is removed.
        if !cache_name.is_empty() && !cache_is_still_used {
            if let Some(sc_idx) = self
                .slicer_caches
                .iter()
                .position(|(_, sc)| sc.name == cache_name)
            {
                let (sc_path, _) = self.slicer_caches.remove(sc_idx);
                let sc_part = format!("/{}", sc_path);
                self.content_types
                    .overrides
                    .retain(|o| o.part_name != sc_part);

                // Remove workbook relationship for this cache.
                self.workbook_rels.relationships.retain(|r| {
                    if r.rel_type != rel_types::SLICER_CACHE {
                        return true;
                    }
                    crate::workbook_paths::resolve_relationship_target("xl/workbook.xml", &r.target)
                        != sc_path
                });
            }
            if let Some(defined_names) = self.workbook_xml.defined_names.as_mut() {
                defined_names.defined_names.retain(|defined| {
                    defined.local_sheet_id.is_some()
                        || defined.value.trim() != "#N/A"
                        || !crate::defined_names::defined_names_equal(&defined.name, &cache_name)
                });
                if defined_names.defined_names.is_empty() {
                    self.workbook_xml.defined_names = None;
                }
            }
        }

        // Remove every frame that shows the slicer.
        while self.remove_drawing_anchor(sheet_idx, |anchor| anchor.slicer_name() == Some(name))? {}
        self.mark_sheet_dirty(sheet_idx);

        Ok(())
    }
}
