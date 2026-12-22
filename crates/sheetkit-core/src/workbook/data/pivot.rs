//! Pivot tables: creation, listing, removal and the source read budget.

use super::*;
use crate::traversal::{checked_output_add, CheckedRect, TraversalLimits};
use crate::workbook::io::serialize_xml;

struct PivotOutputBudget {
    limits: TraversalLimits,
    used: u64,
}

impl PivotOutputBudget {
    fn new(limits: TraversalLimits) -> Self {
        Self { limits, used: 0 }
    }

    fn charge(&mut self, bytes: u64) -> Result<()> {
        let remaining = self.limits.max_output_bytes().saturating_sub(self.used);
        let admitted = bytes.min(remaining.saturating_add(1));
        self.used = checked_output_add(self.used, admitted, self.limits)?;
        Ok(())
    }

    fn charge_usize(&mut self, bytes: usize) -> Result<()> {
        self.charge(u64::try_from(bytes).unwrap_or(u64::MAX))
    }

    fn charge_array<T>(&mut self, count: usize) -> Result<()> {
        let bytes = count.saturating_mul(std::mem::size_of::<T>());
        self.charge_usize(bytes)
    }
}

struct PivotXmlCounter<'a> {
    budget: &'a mut PivotOutputBudget,
    budget_error: Option<Error>,
}

impl std::fmt::Write for PivotXmlCounter<'_> {
    fn write_str(&mut self, value: &str) -> std::fmt::Result {
        if let Err(error) = self.budget.charge_usize(value.len()) {
            self.budget_error = Some(error);
            return Err(std::fmt::Error);
        }
        Ok(())
    }
}

fn charge_pivot_xml<T: serde::Serialize>(budget: &mut PivotOutputBudget, value: &T) -> Result<()> {
    budget.charge_usize(XML_DECLARATION.len() + 1)?;
    let mut counter = PivotXmlCounter {
        budget,
        budget_error: None,
    };
    let result = value.serialize(quick_xml::se::Serializer::new(&mut counter));
    if let Some(error) = counter.budget_error {
        return Err(error);
    }
    result
        .map(|_| ())
        .map_err(|error| Error::XmlParse(error.to_string()))
}

fn pivot_cache_string_bytes(value: &CellValue) -> usize {
    match value {
        CellValue::Empty => 0,
        CellValue::Bool(value) => {
            if *value {
                4
            } else {
                5
            }
        }
        CellValue::Number(value) | CellValue::Date(value) if value.is_finite() => 0,
        CellValue::String(value) | CellValue::Error(value) => value.len(),
        CellValue::RichString(runs) => runs.iter().map(|run| run.text.len()).sum(),
        CellValue::Formula {
            result: Some(result),
            ..
        } => pivot_cache_string_bytes(result),
        CellValue::Formula { expr, result: None } => expr.len().saturating_add(1),
        CellValue::Number(_) | CellValue::Date(_) => 32,
    }
}

impl Workbook {
    /// Add a pivot table to the workbook.
    ///
    /// The pivot table summarizes data from `config.source_sheet` /
    /// `config.source_range` and places its output on `config.target_sheet`
    /// starting at `config.target_cell`.
    pub fn add_pivot_table(&mut self, config: &PivotTableConfig) -> Result<()> {
        self.add_pivot_table_with_limits(config, self.default_traversal_limits())
    }

    /// Add a pivot table with explicit source traversal limits, validated for
    /// the workbook's trust level.
    pub fn add_pivot_table_with_limits(
        &mut self,
        config: &PivotTableConfig,
        limits: TraversalLimits,
    ) -> Result<()> {
        let limits = limits.validate_for(self.trust())?;
        let mut output_budget = PivotOutputBudget::new(limits);
        Self::charge_pivot_config(config, &mut output_budget)?;
        self.sheet_index(&config.source_sheet)?;
        let target_idx = self.sheet_index(&config.target_sheet)?;

        if self
            .get_pivot_tables()
            .iter()
            .any(|pivot| pivot.name == config.name)
        {
            return Err(Error::PivotTableAlreadyExists {
                name: config.name.clone(),
            });
        }

        // Admit the complete dense source before allocating rows or mutating
        // deferred/typed pivot state.
        let (field_names, source_rows) = self.read_pivot_source_with_limits(
            &config.source_sheet,
            &config.source_range,
            limits,
            &mut output_budget,
        )?;
        if field_names.is_empty() || field_names.iter().any(String::is_empty) {
            return Err(Error::InvalidSourceRange(
                "source range contains an empty header".to_string(),
            ));
        }

        // Lowest unused cache ID across pivot tables and workbook caches;
        // gaps are reused and parsed IDs near u32::MAX cannot overflow.
        let used_cache_ids: std::collections::HashSet<u32> = self
            .pivot_tables
            .iter()
            .map(|(_, pt)| pt.cache_id)
            .chain(
                self.workbook_xml
                    .pivot_caches
                    .iter()
                    .flat_map(|caches| caches.caches.iter().map(|cache| cache.cache_id)),
            )
            .collect();
        let cache_id = (0..=u32::MAX)
            .find(|id| !used_cache_ids.contains(id))
            .ok_or_else(|| Error::InvalidArgument("no unused pivot cache ID available".into()))?;

        let mut occupied_paths = self.occupied_part_paths();
        let allocate_part =
            |prefix: &str,
             has_relationship_part: bool,
             occupied: &mut std::collections::HashSet<String>| {
                let mut number = 1usize;
                loop {
                    let path = format!("{prefix}{number}.xml");
                    let rels_path = relationship_part_path(&path);
                    let taken = |candidate: &String| {
                        occupied.contains(candidate)
                            || occupied.contains(&candidate.to_ascii_lowercase())
                    };
                    if !taken(&path) && (!has_relationship_part || !taken(&rels_path)) {
                        occupied.insert(path.clone());
                        if has_relationship_part {
                            occupied.insert(rels_path);
                        }
                        break path;
                    }
                    number += 1;
                }
            };
        let pt_path = allocate_part("xl/pivotTables/pivotTable", true, &mut occupied_paths);
        let pcd_path = allocate_part(
            "xl/pivotCache/pivotCacheDefinition",
            true,
            &mut occupied_paths,
        );
        let pcr_path = allocate_part(
            "xl/pivotCache/pivotCacheRecords",
            false,
            &mut occupied_paths,
        );

        let cache_records_rid = "rId1".to_string();
        Self::charge_pivot_table_construction(
            config,
            &field_names,
            source_rows.len(),
            &mut output_budget,
        )?;
        self.charge_pivot_cache_construction(&field_names, &source_rows, &mut output_budget)?;
        let (pcd, pcr, item_counts) = crate::pivot::build_pivot_cache_parts(
            &config.source_sheet,
            &config.source_range,
            &field_names,
            &source_rows,
            cache_records_rid.clone(),
        );
        let pt_def = crate::pivot::build_pivot_table_xml_with_items(
            config,
            cache_id,
            &field_names,
            &item_counts,
        )?;

        let cache_rels = Relationships {
            xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
            relationships: vec![Relationship {
                id: cache_records_rid,
                rel_type: rel_types::PIVOT_CACHE_RECORDS.to_string(),
                target: relative_relationship_target(&pcd_path, &pcr_path),
                target_mode: None,
            }],
        };
        let table_rels = Relationships {
            xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
            relationships: vec![Relationship {
                id: "rId1".to_string(),
                rel_type: rel_types::PIVOT_CACHE_DEF.to_string(),
                target: relative_relationship_target(&pt_path, &pcd_path),
                target_mode: None,
            }],
        };
        let cache_rels_bytes = serialize_xml(&cache_rels)?.into_bytes();
        let table_rels_bytes = serialize_xml(&table_rels)?.into_bytes();

        charge_pivot_xml(&mut output_budget, &pcd)?;
        charge_pivot_xml(&mut output_budget, &pcr)?;
        charge_pivot_xml(&mut output_budget, &pt_def)?;
        output_budget.charge_usize(cache_rels_bytes.len())?;
        output_budget.charge_usize(table_rels_bytes.len())?;

        let wb_rid = crate::sheet::next_rid(&self.workbook_rels.relationships);
        let ws_rid = self.next_worksheet_rid(target_idx);
        let ws_target = relative_relationship_target(&self.sheet_part_path(target_idx), &pt_path);

        // All parsing, allocation, construction, and serialization has
        // succeeded. Hydrate and commit the staged graph in one final phase.
        self.hydrate_pivot_tables();
        self.pivot_tables.push((pt_path.clone(), pt_def));
        self.pivot_cache_defs.push((pcd_path.clone(), pcd));
        self.pivot_cache_records.push((pcr_path.clone(), pcr));
        self.raw_graph_parts
            .insert(relationship_part_path(&pt_path), table_rels_bytes);
        self.raw_graph_parts
            .insert(relationship_part_path(&pcd_path), cache_rels_bytes);

        self.content_types.overrides.push(ContentTypeOverride {
            part_name: format!("/{}", pt_path),
            content_type: mime_types::PIVOT_TABLE.to_string(),
        });
        self.content_types.overrides.push(ContentTypeOverride {
            part_name: format!("/{}", pcd_path),
            content_type: mime_types::PIVOT_CACHE_DEFINITION.to_string(),
        });
        self.content_types.overrides.push(ContentTypeOverride {
            part_name: format!("/{}", pcr_path),
            content_type: mime_types::PIVOT_CACHE_RECORDS.to_string(),
        });

        self.workbook_rels.relationships.push(Relationship {
            id: wb_rid.clone(),
            rel_type: rel_types::PIVOT_CACHE_DEF.to_string(),
            target: relative_relationship_target("xl/workbook.xml", &pcd_path),
            target_mode: None,
        });

        // Update workbook_xml.pivot_caches.
        let pivot_caches = self
            .workbook_xml
            .pivot_caches
            .get_or_insert_with(|| sheetkit_xml::workbook::PivotCaches { caches: vec![] });
        pivot_caches
            .caches
            .push(sheetkit_xml::workbook::PivotCacheEntry {
                cache_id,
                r_id: wb_rid,
            });

        let ws_rels = self
            .worksheet_rels
            .entry(target_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        ws_rels.relationships.push(Relationship {
            id: ws_rid,
            rel_type: rel_types::PIVOT_TABLE.to_string(),
            target: ws_target,
            target_mode: None,
        });

        Ok(())
    }

    /// Get information about all pivot tables in the workbook.
    pub fn get_pivot_tables(&self) -> Vec<PivotTableInfo> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let mut pivot_tables = self.pivot_tables.clone();
        if let Some(entries) = self.deferred_parts.entries(AuxCategory::PivotTables) {
            for (path, bytes) in entries {
                if pivot_tables.iter().any(|(existing, _)| existing == path) {
                    continue;
                }
                if let Ok(pt) = crate::workbook::aux::parse_aux_xml::<
                    sheetkit_xml::pivot_table::PivotTableDefinition,
                >(path, bytes)
                {
                    pivot_tables.push((path.clone(), pt));
                }
            }
        }

        let mut pivot_cache_defs = self.pivot_cache_defs.clone();
        if let Some(entries) = self.deferred_parts.entries(AuxCategory::PivotCaches) {
            for (path, bytes) in entries {
                if self.deferred_parts.is_pivot_cache_records(path)
                    || pivot_cache_defs
                        .iter()
                        .any(|(existing, _)| existing == path)
                {
                    continue;
                }
                if let Ok(pcd) = crate::workbook::aux::parse_aux_xml::<
                    sheetkit_xml::pivot_cache::PivotCacheDefinition,
                >(path, bytes)
                {
                    pivot_cache_defs.push((path.clone(), pcd));
                }
            }
        }

        pivot_tables
            .iter()
            .map(|(path, pt)| {
                let cache_path = self.workbook_xml.pivot_caches.as_ref().and_then(|caches| {
                    let entry = caches
                        .caches
                        .iter()
                        .find(|entry| entry.cache_id == pt.cache_id)?;
                    let relationship = self
                        .workbook_rels
                        .relationships
                        .iter()
                        .find(|relationship| relationship.id == entry.r_id)?;
                    Some(resolve_relationship_target(
                        "xl/workbook.xml",
                        &relationship.target,
                    ))
                });
                let (source_sheet, source_range) = cache_path
                    .as_ref()
                    .and_then(|cache_path| {
                        pivot_cache_defs.iter().find(|(path, _)| path == cache_path)
                    })
                    .and_then(|(_, pcd)| {
                        pcd.cache_source
                            .worksheet_source
                            .as_ref()
                            .map(|ws| (ws.sheet.clone(), ws.reference.clone()))
                    })
                    .unwrap_or_default();

                // Determine target sheet from the pivot table path.
                let target_sheet = self
                    .find_pivot_table_target_sheet_by_path(path)
                    .unwrap_or_default();

                PivotTableInfo {
                    name: pt.name.clone(),
                    source_sheet,
                    source_range,
                    target_sheet,
                    location: pt.location.reference.clone(),
                }
            })
            .collect()
    }

    /// Delete a pivot table by name.
    pub fn delete_pivot_table(&mut self, name: &str) -> Result<()> {
        use crate::workbook::aux::AuxCategory;

        self.hydrate_pivot_tables();
        // Find the pivot table.
        let pt_idx = self
            .pivot_tables
            .iter()
            .position(|(_, pt)| pt.name == name)
            .ok_or_else(|| Error::PivotTableNotFound {
                name: name.to_string(),
            })?;

        let (pt_path, pt_def) = self.pivot_tables.remove(pt_idx);
        let cache_id = pt_def.cache_id;
        let pt_rels_path = relationship_part_path(&pt_path);
        self.raw_graph_parts.remove(&pt_rels_path);
        self.dirty_graph_parts.remove(&pt_rels_path);
        self.unknown_parts.retain(|(path, _)| path != &pt_rels_path);

        let cache_still_used = self
            .pivot_tables
            .iter()
            .any(|(_, table)| table.cache_id == cache_id);

        let mut wb_cache_rid = None;
        if !cache_still_used {
            if let Some(ref mut pivot_caches) = self.workbook_xml.pivot_caches {
                if let Some(pos) = pivot_caches
                    .caches
                    .iter()
                    .position(|e| e.cache_id == cache_id)
                {
                    wb_cache_rid = Some(pivot_caches.caches[pos].r_id.clone());
                    pivot_caches.caches.remove(pos);
                }
                if pivot_caches.caches.is_empty() {
                    self.workbook_xml.pivot_caches = None;
                }
            }
        }

        if let Some(ref rid) = wb_cache_rid {
            let cache_path = self
                .workbook_rels
                .relationships
                .iter()
                .find(|r| r.id == *rid)
                .map(|relationship| {
                    resolve_relationship_target("xl/workbook.xml", &relationship.target)
                });
            if let Some(cache_path) = cache_path {
                let cache_rels_path = relationship_part_path(&cache_path);
                let relationship_bytes = self
                    .raw_graph_parts
                    .get(&cache_rels_path)
                    .map(Vec::as_slice)
                    .or_else(|| {
                        self.unknown_parts
                            .iter()
                            .find(|(path, _)| path == &cache_rels_path)
                            .map(|(_, bytes)| bytes.as_slice())
                    });
                let records_path = relationship_bytes
                    .and_then(|bytes| {
                        crate::workbook::io::xml_from_reader::<_, Relationships>(bytes).ok()
                    })
                    .and_then(|relationships| {
                        relationships
                            .relationships
                            .into_iter()
                            .find(|relationship| {
                                relationship.rel_type == rel_types::PIVOT_CACHE_RECORDS
                            })
                    })
                    .map(|relationship| {
                        resolve_relationship_target(&cache_path, &relationship.target)
                    });

                self.pivot_cache_defs
                    .retain(|(path, _)| path != &cache_path);
                // A definition that could not be read is still deferred.
                self.deferred_parts
                    .remove_path(AuxCategory::PivotCaches, &cache_path);
                if let Some(records_path) = records_path {
                    self.pivot_cache_records
                        .retain(|(path, _)| path != &records_path);
                    // Lazily opened records stay raw in the deferred index.
                    self.deferred_parts
                        .remove_path(AuxCategory::PivotCaches, &records_path);
                }
                self.raw_graph_parts.remove(&cache_rels_path);
                self.dirty_graph_parts.remove(&cache_rels_path);
                self.unknown_parts
                    .retain(|(path, _)| path != &cache_rels_path);
            }
            self.workbook_rels.relationships.retain(|r| r.id != *rid);
        }

        // Remove content type overrides for the removed parts.
        let pt_part = format!("/{}", pt_path);
        self.content_types
            .overrides
            .retain(|o| o.part_name != pt_part);

        // Also remove cache def and records content types if the paths were removed.
        self.content_types.overrides.retain(|o| {
            let p = o.part_name.trim_start_matches('/');
            // Keep if it is still in our live lists.
            if o.content_type == mime_types::PIVOT_CACHE_DEFINITION {
                return self.pivot_cache_defs.iter().any(|(path, _)| path == p);
            }
            if o.content_type == mime_types::PIVOT_CACHE_RECORDS {
                return self.pivot_cache_records.iter().any(|(path, _)| path == p)
                    || self
                        .deferred_parts
                        .get_path(AuxCategory::PivotCaches, p)
                        .is_some();
            }
            if o.content_type == mime_types::PIVOT_TABLE {
                return self.pivot_tables.iter().any(|(path, _)| path == p);
            }
            true
        });

        // Remove worksheet relationship for this pivot table.
        let sheet_paths: HashMap<usize, String> = self
            .worksheet_rels
            .iter()
            .filter(|(_, rels)| {
                rels.relationships
                    .iter()
                    .any(|r| r.rel_type == rel_types::PIVOT_TABLE)
            })
            .map(|(&sheet_idx, _)| (sheet_idx, self.sheet_part_path(sheet_idx)))
            .collect();
        for (sheet_idx, rels) in self.worksheet_rels.iter_mut() {
            let Some(sheet_path) = sheet_paths.get(sheet_idx) else {
                continue;
            };
            rels.relationships.retain(|r| {
                if r.rel_type != rel_types::PIVOT_TABLE {
                    return true;
                }
                // Check if the target matches the removed pivot table.
                resolve_relationship_target(sheet_path, &r.target) != pt_path
            });
        }

        Ok(())
    }

    fn charge_pivot_config(
        config: &PivotTableConfig,
        budget: &mut PivotOutputBudget,
    ) -> Result<()> {
        use sheetkit_xml::pivot_table::{DataFieldDef, FieldRef};

        for value in [
            config.name.as_str(),
            config.source_sheet.as_str(),
            config.source_range.as_str(),
            config.target_sheet.as_str(),
            config.target_cell.as_str(),
        ] {
            budget.charge_usize(value.len())?;
        }
        for field in config.rows.iter().chain(&config.columns) {
            budget.charge_usize(field.name.len())?;
        }
        for field in &config.data {
            budget.charge_usize(field.name.len())?;
            if let Some(display_name) = field.display_name.as_ref() {
                budget.charge_usize(display_name.len())?;
            } else {
                budget.charge_usize(
                    field
                        .function
                        .to_xml_str()
                        .len()
                        .saturating_add(" of ".len())
                        .saturating_add(field.name.len()),
                )?;
            }
            budget.charge_usize(field.function.to_xml_str().len())?;
        }

        budget.charge_array::<FieldRef>(config.rows.len().saturating_add(config.columns.len()))?;
        budget.charge_array::<DataFieldDef>(config.data.len())?;
        // The target is uppercased and then copied into the final location.
        budget.charge_usize(
            config
                .target_cell
                .len()
                .saturating_mul(2)
                .saturating_add(11),
        )?;
        Ok(())
    }

    fn charge_pivot_table_construction(
        config: &PivotTableConfig,
        field_names: &[String],
        source_row_count: usize,
        budget: &mut PivotOutputBudget,
    ) -> Result<()> {
        use sheetkit_xml::pivot_table::{FieldItem, PivotFieldDef};

        budget.charge_array::<PivotFieldDef>(field_names.len())?;
        for field_name in field_names {
            let row_field = config.rows.iter().any(|field| field.name == *field_name);
            let column_field = config.columns.iter().any(|field| field.name == *field_name);
            if row_field || column_field {
                budget.charge_array::<FieldItem>(source_row_count.saturating_add(1))?;
                budget.charge_usize("default".len())?;
                budget.charge_usize(if row_field {
                    "axisRow".len()
                } else {
                    "axisCol".len()
                })?;
            }
        }
        Ok(())
    }

    fn pivot_cell_retained_bytes(&self, cell: &sheetkit_xml::worksheet::Cell) -> Result<usize> {
        use sheetkit_xml::worksheet::CellTypeTag;

        if let Some(formula) = cell.f.as_ref() {
            let expression = formula.value.as_ref().map_or(0, String::len);
            let cached = match cell.t {
                CellTypeTag::Error | CellTypeTag::FormulaString => {
                    cell.v.as_ref().map_or(0, String::len)
                }
                _ => 0,
            };
            let cached_value = if cell.v.is_some() {
                std::mem::size_of::<CellValue>()
            } else {
                0
            };
            return Ok(expression
                .saturating_add(cached)
                .saturating_add(cached_value));
        }

        match cell.t {
            CellTypeTag::SharedString => {
                let Some(index) = cell.v.as_deref() else {
                    return Ok(0);
                };
                let index = index
                    .parse::<usize>()
                    .map_err(|_| Error::Internal(format!("invalid SST index: {index}")))?;
                self.sst_runtime
                    .get(index)
                    .map(str::len)
                    .ok_or_else(|| Error::Internal(format!("SST index {index} out of bounds")))
            }
            CellTypeTag::InlineString => Ok(cell.is.as_deref().map_or_else(
                || cell.v.as_ref().map_or(0, String::len),
                crate::row::inline_string_text_len,
            )),
            CellTypeTag::Error | CellTypeTag::FormulaString => {
                Ok(cell.v.as_ref().map_or(0, String::len))
            }
            _ => Ok(0),
        }
    }

    fn charge_pivot_cache_construction(
        &self,
        field_names: &[String],
        rows: &[Vec<CellValue>],
        budget: &mut PivotOutputBudget,
    ) -> Result<()> {
        use sheetkit_xml::pivot_cache::{CacheField, CacheRecord, IndexField, NumberField};

        let cell_count = rows.iter().try_fold(0usize, |total, row| {
            total.checked_add(row.len()).ok_or_else(|| {
                Error::Internal("pivot source cell count overflowed usize".to_string())
            })
        })?;
        budget.charge_array::<Vec<CellValue>>(rows.len())?;
        budget.charge_array::<CellValue>(cell_count)?;
        budget.charge_array::<CacheField>(field_names.len())?;
        budget.charge_array::<Vec<u32>>(field_names.len())?;
        budget.charge_array::<u32>(field_names.len())?;
        budget.charge_array::<bool>(field_names.len())?;
        budget.charge_array::<u32>(cell_count)?;
        budget.charge_array::<(&str, u32)>(cell_count)?;
        budget.charge_array::<(u64, u32)>(cell_count)?;
        budget.charge_array::<CacheRecord>(rows.len())?;
        budget.charge_array::<IndexField>(cell_count)?;
        budget.charge_array::<NumberField>(cell_count)?;

        for name in field_names {
            budget.charge_usize(name.len())?;
        }
        for value in rows.iter().flatten() {
            let string_bytes = pivot_cache_string_bytes(value);
            // CacheValue retains one copy. SharedItems may retain another;
            // charging every value is a conservative preflight that avoids
            // allocating an attacker-controlled deduplication set here.
            budget.charge_usize(string_bytes)?;
            budget.charge_usize(string_bytes)?;
        }
        Ok(())
    }

    fn read_pivot_row(
        &self,
        worksheet: &sheetkit_xml::worksheet::WorksheetXml,
        row_number: u32,
        start_col: u32,
        end_col: u32,
        width: usize,
        output_budget: &mut PivotOutputBudget,
    ) -> Result<Vec<CellValue>> {
        let xml_row = worksheet
            .sheet_data
            .rows
            .binary_search_by_key(&row_number, |row| row.r)
            .ok()
            .map(|index| &worksheet.sheet_data.rows[index]);
        output_budget.charge_array::<CellValue>(width)?;
        let mut values = Vec::new();
        values
            .try_reserve_exact(width)
            .map_err(|_| Error::Internal("failed to allocate admitted pivot row".to_string()))?;
        for col in start_col..=end_col {
            let xml_cell = xml_row.and_then(|row| {
                row.cells
                    .binary_search_by_key(&col, |cell| cell.col)
                    .ok()
                    .map(|index| &row.cells[index])
            });
            let value = match xml_cell {
                Some(cell) => {
                    output_budget.charge_usize(self.pivot_cell_retained_bytes(cell)?)?;
                    // A pivot cache holds the serials that the cells store.
                    self.stored_cell_value(cell)?
                }
                None => CellValue::Empty,
            };
            values.push(value);
        }
        Ok(values)
    }

    fn read_pivot_source_with_limits(
        &self,
        sheet: &str,
        range: &str,
        limits: TraversalLimits,
        output_budget: &mut PivotOutputBudget,
    ) -> Result<(Vec<String>, Vec<Vec<CellValue>>)> {
        let (start, end) = range
            .split_once(':')
            .ok_or_else(|| Error::InvalidSourceRange(range.to_string()))?;
        let (start_col, start_row) = cell_name_to_coordinates(start)
            .map_err(|_| Error::InvalidSourceRange(range.to_string()))?;
        let (end_col, end_row) = cell_name_to_coordinates(end)
            .map_err(|_| Error::InvalidSourceRange(range.to_string()))?;
        if start_col > end_col || start_row > end_row {
            return Err(Error::InvalidSourceRange(range.to_string()));
        }

        let rect = CheckedRect::new(start_row, end_row, start_col, end_col, limits)?;
        let width = usize::try_from(rect.column_count())
            .map_err(|_| Error::InvalidSourceRange(range.to_string()))?;
        let data_height = usize::try_from(rect.row_count().saturating_sub(1))
            .map_err(|_| Error::InvalidSourceRange(range.to_string()))?;
        let ws = self.worksheet_ref(sheet)?;

        output_budget.charge_array::<String>(width)?;
        output_budget.charge_array::<Vec<CellValue>>(data_height)?;

        let header_values =
            self.read_pivot_row(ws, start_row, start_col, end_col, width, output_budget)?;
        for value in &header_values {
            let allocated = match value {
                CellValue::Number(_) => 32,
                CellValue::Bool(value) => {
                    if *value {
                        4
                    } else {
                        5
                    }
                }
                CellValue::RichString(runs) => runs.iter().map(|run| run.text.len()).sum(),
                _ => 0,
            };
            output_budget.charge_usize(allocated)?;
        }
        let field_names = header_values
            .into_iter()
            .map(|value| match value {
                CellValue::String(value) => value,
                CellValue::Number(value) => value.to_string(),
                CellValue::Bool(value) => value.to_string(),
                CellValue::RichString(runs) => crate::rich_text::rich_text_to_plain(&runs),
                _ => String::new(),
            })
            .collect();

        let mut rows = Vec::new();
        rows.try_reserve_exact(data_height)
            .map_err(|_| Error::Internal("failed to allocate admitted pivot rows".to_string()))?;
        for row in start_row.saturating_add(1)..=end_row {
            rows.push(self.read_pivot_row(ws, row, start_col, end_col, width, output_budget)?);
        }
        Ok((field_names, rows))
    }

    /// Find the target sheet name for a pivot table by its part path.
    ///
    /// When several sheets reference the part, the lowest sheet index wins so
    /// the answer does not depend on map iteration order.
    pub(super) fn find_pivot_table_target_sheet_by_path(&self, pt_path: &str) -> Option<String> {
        let sheet_idx = self
            .worksheet_rels
            .iter()
            .filter(|(sheet_idx, rels)| {
                let mut sheet_path = None;
                rels.relationships.iter().any(|r| {
                    r.rel_type == rel_types::PIVOT_TABLE
                        && resolve_relationship_target(
                            sheet_path.get_or_insert_with(|| self.sheet_part_path(**sheet_idx)),
                            &r.target,
                        ) == pt_path
                })
            })
            .map(|(sheet_idx, _)| *sheet_idx)
            .min()?;
        self.worksheets.get(sheet_idx).map(|(name, _)| name.clone())
    }
}
