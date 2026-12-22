//! Pivot tables: creation, listing, removal and the source read budget.

use super::*;
use crate::traversal::{checked_output_add, CheckedRect, TraversalLimits};
use crate::vml::TextEdit;
use crate::workbook::aux::{decode_aux_xml, AuxCategory};
use crate::workbook::io::serialize_xml;
use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};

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
    ///
    /// Everything that refers to it goes with it: the selection of the pivot
    /// table in a sheet view, its entry in slicers and timelines that also filter
    /// another pivot table, its cache unless another pivot table uses it, and the
    /// link of a pivot chart, which becomes an ordinary chart. Returns
    /// `Error::InvalidArgument` without changing the workbook while a slicer or
    /// timeline filters only this pivot table; delete a slicer first.
    pub fn delete_pivot_table(&mut self, name: &str) -> Result<()> {
        self.hydrate_pivot_tables();
        // Find the pivot table.
        let pt_idx = self
            .pivot_tables
            .iter()
            .position(|(_, pt)| pt.name == name)
            .ok_or_else(|| Error::PivotTableNotFound {
                name: name.to_string(),
            })?;

        // Everything that can fail comes before the first change.
        let links = self.pivot_table_links(&self.pivot_tables[pt_idx].0);
        let sheets: Vec<usize> = links.iter().map(|(sheet_idx, _)| *sheet_idx).collect();
        let filters = self.filters_without_pivot(name, &sheets)?;
        let mut selections = Vec::new();
        for (sheet_idx, id) in &links {
            if self.selects_pivot(*sheet_idx, id)? {
                self.ensure_hydrated(*sheet_idx)?;
                selections.push((*sheet_idx, id.as_str()));
            }
        }
        for (sheet_idx, id) in selections {
            let views = &mut self.worksheet_mut_by_index(sheet_idx)?.sheet_views;
            for view in views.iter_mut().flat_map(|views| &mut views.sheet_views) {
                view.extra.retain(|child| !is_pivot_selection(child, id));
            }
        }
        self.replace_filters(filters);
        self.unlink_pivot_charts(name, &sheets);

        let (pt_path, pt_def) = self.pivot_tables.remove(pt_idx);
        let cache_id = pt_def.cache_id;
        let pt_rels_path = relationship_part_path(&pt_path);
        self.raw_graph_parts.remove(&pt_rels_path);
        self.dirty_graph_parts.remove(&pt_rels_path);
        self.unknown_parts.retain(|(path, _)| path != &pt_rels_path);

        let cache_still_used = self
            .pivot_tables
            .iter()
            .any(|(_, table)| table.cache_id == cache_id)
            || self.has_unread_pivot_table();

        let mut removed_parts = vec![pt_path.clone()];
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
                    removed_parts.push(records_path);
                }
                self.raw_graph_parts.remove(&cache_rels_path);
                self.dirty_graph_parts.remove(&cache_rels_path);
                self.unknown_parts
                    .retain(|(path, _)| path != &cache_rels_path);
                removed_parts.push(cache_path);
            }
            self.workbook_rels.relationships.retain(|r| r.id != *rid);
        }

        // Remove content type overrides for the removed parts.
        self.content_types.overrides.retain(|entry| {
            let path = entry.part_name.trim_start_matches('/');
            !removed_parts.iter().any(|removed| removed == path)
        });

        // A chart sheet can show a pivot table that only the workbook names.
        let removed: HashSet<String> = self
            .workbook_rels
            .relationships
            .extract_if(.., |r| {
                r.rel_type == rel_types::PIVOT_TABLE
                    && resolve_relationship_target("xl/workbook.xml", &r.target) == pt_path
            })
            .map(|relationship| relationship.id)
            .chain(wb_cache_rid)
            .collect();
        if let Some(extensions) = &mut self.workbook_xml.ext_lst {
            if !retain_references(extensions, &removed) {
                self.workbook_xml.ext_lst = None;
            }
        }

        // Remove worksheet relationships for this pivot table.
        for (sheet_idx, id) in &links {
            if let Some(rels) = self.worksheet_rels.get_mut(sheet_idx) {
                rels.relationships.retain(|r| r.id != *id);
            }
        }

        Ok(())
    }

    /// Whether the package has a pivot table part that could not be read. Any
    /// cache may belong to it.
    fn has_unread_pivot_table(&self) -> bool {
        let is_stored = |path: &str| {
            let mut unknown = self.unknown_parts.iter();
            unknown.any(|(stored, _)| stored == path)
        };
        self.deferred_parts.has_category(AuxCategory::PivotTables)
            || self.content_types.overrides.iter().any(|entry| {
                entry.content_type == mime_types::PIVOT_TABLE
                    && is_stored(entry.part_name.trim_start_matches('/'))
            })
    }

    /// Sheet index and relationship ID of every link to the pivot table part at
    /// `path`, by sheet.
    fn pivot_table_links(&self, path: &str) -> Vec<(usize, String)> {
        let mut links = Vec::new();
        for (&sheet_idx, rels) in &self.worksheet_rels {
            let mut relationships = rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::PIVOT_TABLE)
                .peekable();
            if relationships.peek().is_none() {
                continue;
            }
            let sheet_path = self.sheet_part_path(sheet_idx);
            links.extend(
                relationships
                    .filter(|relationship| {
                        resolve_relationship_target(&sheet_path, &relationship.target) == path
                    })
                    .map(|relationship| (sheet_idx, relationship.id.clone())),
            );
        }
        links.sort();
        links
    }

    /// Whether a view of the sheet selects a part of the pivot table with the
    /// relationship `id`. A sheet that is not loaded is read up to its rows.
    fn selects_pivot(&self, sheet_idx: usize, id: &str) -> Result<bool> {
        if self.streamed_sheets.contains_key(&sheet_idx) {
            return Ok(false);
        }
        if let Some(worksheet) = self.loaded_worksheet(sheet_idx) {
            let views = worksheet.sheet_views.iter();
            return Ok(views
                .flat_map(|views| &views.sheet_views)
                .flat_map(|view| &view.extra)
                .any(|child| is_pivot_selection(child, id)));
        }
        if let Some(Some(bytes)) = self.raw_sheet_xml.get(sheet_idx) {
            return has_pivot_selection(bytes.as_slice(), id);
        }
        match self.spool_source_sheet(sheet_idx)? {
            Some(spool) => has_pivot_selection(std::io::BufReader::new(spool), id),
            None => Ok(false),
        }
    }

    /// The slicer and timeline caches that filter the pivot table `name` on one
    /// of `sheets`, as path and new text without it. Fails when a cache filters
    /// no other pivot table.
    fn filters_without_pivot(&self, name: &str, sheets: &[usize]) -> Result<Vec<(String, String)>> {
        let listed = &self.workbook_xml.sheets.sheets;
        let sheet_ids: Vec<u32> = sheets
            .iter()
            .filter_map(|&sheet_idx| Some(listed.get(sheet_idx)?.sheet_id))
            .collect();
        let deferred = self.deferred_parts.entries(AuxCategory::SlicerCaches);
        let deferred = deferred
            .unwrap_or_default()
            .iter()
            .filter_map(|(path, bytes)| Some((path, decode_aux_xml(path, bytes).ok()?)));
        let slicers = self
            .slicer_caches
            .iter()
            .filter_map(|(path, cache)| Some((path, cache.unchanged_source()?)))
            .chain(deferred)
            .map(|(path, xml)| (path, xml, true));
        let timeline_paths: HashSet<String> = self
            .workbook_rels
            .relationships
            .iter()
            .filter(|relationship| relationship.rel_type.ends_with("/timelineCache"))
            .map(|relationship| {
                resolve_relationship_target("xl/workbook.xml", &relationship.target)
            })
            .collect();
        let timelines = self
            .unknown_parts
            .iter()
            .filter(|(path, _)| timeline_paths.contains(path))
            .filter_map(|(path, bytes)| Some((path, std::str::from_utf8(bytes).ok()?, false)));

        let mut edited = Vec::new();
        for (path, xml, is_slicer) in slicers.chain(timelines) {
            let Some(filter) = PivotFilter::of(xml) else {
                continue;
            };
            let is_deleted = |pivot: &FilteredPivot| {
                pivot.name == name && sheet_ids.iter().any(|id| pivot.tab_id == Some(*id))
            };
            let edits: Vec<TextEdit> = filter
                .pivots
                .iter()
                .filter(|pivot| is_deleted(pivot))
                .map(|pivot| (pivot.range.clone(), String::new()))
                .collect();
            if edits.is_empty() {
                continue;
            }
            if edits.len() == filter.pivots.len() {
                return Err(Error::InvalidArgument(if is_slicer {
                    let slicer = self.slicer_of_cache(&filter.name).unwrap_or(filter.name);
                    format!(
                        "pivot table '{name}' is used by slicer '{slicer}'; delete the slicer first"
                    )
                } else {
                    format!(
                        "pivot table '{name}' is used by timeline '{}', which SheetKit cannot delete",
                        filter.name
                    )
                }));
            }
            if let Some(xml) = crate::vml::splice(xml, edits) {
                edited.push((path.clone(), xml));
            }
        }
        Ok(edited)
    }

    /// The name of a slicer that shows the slicer cache `cache`.
    fn slicer_of_cache(&self, cache: &str) -> Option<String> {
        use sheetkit_xml::slicer::{parse_slicer_definitions_xml, SlicerDefinitions};

        let _scope = self.aux_parse_scope();
        let shown_by = |definitions: &SlicerDefinitions| {
            let mut slicers = definitions.slicers.iter();
            let slicer = slicers.find(|slicer| slicer.cache == cache)?;
            Some(slicer.name.clone())
        };
        let loaded = self.slicer_defs.iter().find_map(|(_, defs)| shown_by(defs));
        loaded.or_else(|| {
            let deferred = self.deferred_parts.entries(AuxCategory::Slicers);
            deferred
                .unwrap_or_default()
                .iter()
                .find_map(|(path, bytes)| {
                    let parse = parse_slicer_definitions_xml;
                    shown_by(&crate::workbook::aux::parse_aux_part(path, bytes, parse).ok()?)
                })
        })
    }

    /// Store the new texts of slicer and timeline caches.
    fn replace_filters(&mut self, filters: Vec<(String, String)>) {
        for (path, xml) in filters {
            let mut slicer_caches = self.slicer_caches.iter_mut();
            if let Some((_, cache)) = slicer_caches.find(|(stored, _)| *stored == path) {
                if let Some(edited) = sheetkit_xml::slicer::parse_slicer_cache(&xml) {
                    *cache = edited;
                }
                continue;
            }
            let category = AuxCategory::SlicerCaches;
            if self.deferred_parts.remove_path(category, &path).is_some() {
                self.deferred_parts.insert(path, xml.into_bytes());
                continue;
            }
            let mut unknown_parts = self.unknown_parts.iter_mut();
            if let Some((_, bytes)) = unknown_parts.find(|(stored, _)| *stored == path) {
                *bytes = xml.into_bytes();
            }
        }
    }

    /// Turn the charts that show the pivot table `name` on one of `sheets` into
    /// ordinary charts, which keep their cell references. A sheet that was
    /// renamed since the chart was written counts as one of `sheets`.
    fn unlink_pivot_charts(&mut self, name: &str, sheets: &[usize]) {
        let is_deleted = |source: &str| {
            let sheet = source
                .strip_suffix(name)
                .and_then(|rest| rest.strip_suffix('!'));
            let Some(sheet) = sheet else {
                return false;
            };
            let sheet = sheet.rsplit_once(']').map_or(sheet, |(_, sheet)| sheet);
            let sheet = sheet.trim_matches('\'').replace("''", "'");
            let mut worksheets = self.worksheets.iter();
            worksheets
                .position(|(title, _)| title.to_lowercase() == sheet.to_lowercase())
                .is_none_or(|position| sheets.contains(&position))
        };
        let unlinked = |bytes: &[u8]| {
            let xml = std::str::from_utf8(bytes).ok()?;
            without_pivot_source(xml, is_deleted).map(String::into_bytes)
        };

        let deferred = self.deferred_parts.entries(AuxCategory::Charts);
        let deferred: Vec<(String, Vec<u8>)> = deferred
            .unwrap_or_default()
            .iter()
            .filter_map(|(path, bytes)| Some((path.clone(), unlinked(bytes)?)))
            .collect();
        let raw: Vec<Option<Vec<u8>>> = self
            .raw_charts
            .iter()
            .map(|(_, bytes)| unlinked(bytes))
            .collect();
        for (path, xml) in deferred {
            self.deferred_parts.remove_path(AuxCategory::Charts, &path);
            self.deferred_parts.insert(path, xml);
        }
        for ((_, bytes), xml) in self.raw_charts.iter_mut().zip(raw) {
            if let Some(xml) = xml {
                *bytes = xml;
            }
        }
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

/// Whether `element` is the selection of the pivot table with the relationship
/// `id`.
fn is_pivot_selection(element: &XmlFragment, id: &str) -> bool {
    element.local_name() == "pivotSelection" && crate::control::relationship_id(element) == Some(id)
}

/// Remove the elements at or below `element` that name a relationship in
/// `removed`, and those that this leaves empty. Returns whether `element` stays.
fn retain_references(element: &mut XmlFragment, removed: &HashSet<String>) -> bool {
    if crate::control::relationship_id(element).is_some_and(|id| removed.contains(id)) {
        return false;
    }
    let is_element = |child: &XmlFragmentChild| matches!(child, XmlFragmentChild::Element(_));
    let was_empty = !element.children.iter().any(is_element);
    element.children.retain_mut(|child| match child {
        XmlFragmentChild::Element(child) => retain_references(child, removed),
        XmlFragmentChild::Text(_) => true,
    });
    was_empty || element.children.iter().any(is_element)
}

/// [`is_pivot_selection`] for the sheet views of a worksheet part.
fn has_pivot_selection(source: impl std::io::BufRead, id: &str) -> Result<bool> {
    use quick_xml::events::Event;

    let xml_error = |error: &dyn std::fmt::Display| Error::XmlParse(error.to_string());
    let mut reader = quick_xml::Reader::from_reader(source);
    // Text is not decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    let mut buffer = Vec::with_capacity(4096);
    loop {
        buffer.clear();
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| xml_error(&error))?;
        let element = match event {
            Event::Start(element) | Event::Empty(element) => element,
            Event::Eof => return Ok(false),
            _ => continue,
        };
        match element.local_name().as_ref() {
            "sheetData" => return Ok(false),
            "pivotSelection" => {
                for attribute in element.attributes() {
                    let attribute = attribute.map_err(|error| xml_error(&error))?;
                    let value = quick_xml::escape::unescape(&attribute.value)
                        .map_err(|error| xml_error(&error))?;
                    if attribute.key.as_ref().ends_with(":id") && value == id {
                        return Ok(true);
                    }
                }
            }
            _ => {}
        }
    }
}

/// A slicer or timeline cache and the pivot tables that it filters.
struct PivotFilter {
    name: String,
    pivots: Vec<FilteredPivot>,
}

struct FilteredPivot {
    name: String,
    /// The `sheetId` of its sheet.
    tab_id: Option<u32>,
    /// Its element in the cache part.
    range: std::ops::Range<usize>,
}

impl PivotFilter {
    /// Read a cache part. `None` when it is not one or cannot be parsed.
    fn of(xml: &str) -> Option<Self> {
        let mut cache_name = None;
        let mut pivots = Vec::new();
        walk_elements(xml, |path, element, range| {
            let attribute = |name: &str| {
                let mut attributes = element.attributes().flatten();
                let attribute = attributes.find(|attribute| attribute.key.as_ref() == name)?;
                let value = quick_xml::escape::unescape(&attribute.value).ok()?;
                Some(value.into_owned())
            };
            match path {
                [_] => cache_name = attribute("name"),
                [_, list, pivot] if list == "pivotTables" && pivot == "pivotTable" => {
                    pivots.push(FilteredPivot {
                        name: attribute("name").unwrap_or_default(),
                        tab_id: attribute("tabId").and_then(|id| id.trim().parse().ok()),
                        range,
                    });
                }
                _ => {}
            }
        })?;
        Some(Self {
            name: cache_name?,
            pivots,
        })
    }
}

/// The chart part `xml` without its link to a pivot table when `is_deleted` says
/// so for the name in that link. `None` when nothing changes.
fn without_pivot_source(xml: &str, is_deleted: impl Fn(&str) -> bool) -> Option<String> {
    if !xml.contains("pivotSource") {
        return None;
    }
    let mut link = None;
    walk_elements(xml, |path, _, range| {
        if matches!(path, [_, element] if element == "pivotSource") {
            link = Some(range);
        }
    })?;
    let link = link?;
    let element = xml.get(link.clone())?;
    let start = element.find("name")?;
    let text = element.get(start..)?.split_once('>')?.1;
    let name = quick_xml::escape::unescape(text.split_once('<')?.0).ok()?;
    is_deleted(name.trim())
        .then(|| crate::vml::splice(xml, vec![(link, String::new())]))
        .flatten()
}

/// Call `visit` for every element of `xml` at its end, with the local names from
/// the root down to it, its start tag, and its range in the text. Returns `None`
/// when the text is not well-formed.
fn walk_elements(
    xml: &str,
    mut visit: impl FnMut(&[String], &quick_xml::events::BytesStart<'_>, std::ops::Range<usize>),
) -> Option<()> {
    use quick_xml::events::Event;

    let mark = crate::vml::byte_order_mark_len(xml);
    let mut reader = quick_xml::Reader::from_str(xml.get(mark..)?);
    let mut path: Vec<String> = Vec::new();
    let mut open = Vec::new();
    loop {
        let start = mark + usize::try_from(reader.buffer_position()).ok()?;
        let event = reader.read_event().ok()?;
        let end = mark + usize::try_from(reader.buffer_position()).ok()?;
        match event {
            Event::Start(element) => {
                path.push(element.local_name().as_ref().to_string());
                open.push((element, start));
            }
            Event::Empty(element) => {
                path.push(element.local_name().as_ref().to_string());
                visit(&path, &element, start..end);
                path.pop();
            }
            Event::End(_) => {
                let (element, start) = open.pop()?;
                visit(&path, &element, start..end);
                path.pop();
            }
            Event::Eof => return open.is_empty().then_some(()),
            _ => {}
        }
    }
}
