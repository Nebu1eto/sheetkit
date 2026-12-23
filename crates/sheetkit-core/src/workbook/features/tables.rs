//! Auto filters and tables.

use super::*;

impl Workbook {
    /// Set an auto-filter on a sheet for the given cell range.
    pub fn set_auto_filter(&mut self, sheet: &str, range: &str) -> Result<()> {
        self.edit_worksheet(sheet, |ws| crate::table::set_auto_filter(ws, range))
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
    /// content type entries. The table name must be unique within the workbook,
    /// column names must be non-empty and unique ignoring case, and the range
    /// must not overlap another table on the sheet.
    /// Header names are written into the header row; when a column defines a
    /// totals label or function, the label or `SUBTOTAL` formula is written into
    /// the last row of `config.range`, which is the totals row.
    pub fn add_table(&mut self, sheet: &str, config: &crate::table::TableConfig) -> Result<()> {
        use crate::defined_names::name_conflict_key;
        use crate::workbook::aux::AuxCategory;

        crate::table::validate_table_config(config)?;
        let header_cells = crate::table::table_header_cells(config)?;
        let totals_cells = crate::table::table_totals_cells(config)?;
        let sheet_idx = self.sheet_index(sheet)?;
        self.hydrate_tables()?;

        // Table names share one case-insensitive namespace with every other
        // table name, table display name, and defined name in the workbook.
        let display_name = crate::table::effective_display_name(config);
        let new_names = [config.name.as_str(), display_name].map(name_conflict_key);
        let collides = |existing: &str| new_names.contains(&name_conflict_key(existing));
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

        if let Some((_, other, _)) = self.tables.iter().find(|(_, table, idx)| {
            *idx == sheet_idx && crate::table::table_ranges_overlap(&config.range, &table.reference)
        }) {
            return Err(Error::InvalidArgument(format!(
                "table range {} overlaps table '{}' ({})",
                config.range, other.name, other.reference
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

        let header = header_cells
            .into_iter()
            .map(|(cell, name)| (cell, CellValue::String(name)));
        let totals = totals_cells.into_iter().map(|(cell, content)| {
            let value = match content {
                crate::table::TotalsCell::Label(label) => CellValue::String(label),
                crate::table::TotalsCell::Formula(expr) => {
                    CellValue::Formula { expr, result: None }
                }
            };
            (cell, value)
        });
        // One call, because either all of these cells change or none.
        let cells: Vec<(String, CellValue)> = header.chain(totals).collect();
        if !cells.is_empty() {
            self.set_cell_values(sheet, cells)?;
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
        let sheet_idx = self.sheet_index(sheet)?;
        let tables = self.all_tables()?;
        let infos = tables
            .iter()
            .filter(|(_, idx)| *idx == sheet_idx)
            .map(|(table_xml, _)| crate::table::table_xml_to_info(table_xml))
            .collect();
        Ok(infos)
    }

    /// Every table of the workbook with the index of its sheet. Parts that a
    /// deferred open has not read yet are parsed.
    pub(crate) fn all_tables(
        &self,
    ) -> Result<Vec<(std::borrow::Cow<'_, sheetkit_xml::table::TableXml>, usize)>> {
        use crate::workbook::aux::AuxCategory;
        use std::borrow::Cow;

        let _scope = self.aux_parse_scope();
        let tables = self.tables.iter();
        let mut tables: Vec<_> = tables
            .map(|(_, table_xml, idx)| (Cow::Borrowed(table_xml), *idx))
            .collect();
        let Some(entries) = self.deferred_parts.entries(AuxCategory::Tables) else {
            return Ok(tables);
        };

        let read: HashSet<&str> = self
            .tables
            .iter()
            .map(|(path, _, _)| path.as_str())
            .collect();
        let mut sheet_by_path: HashMap<String, usize> = HashMap::new();
        for (idx, rels) in &self.worksheet_rels {
            for rel in &rels.relationships {
                if rel.rel_type == rel_types::TABLE {
                    let path =
                        resolve_relationship_target(&self.sheet_part_path(*idx), &rel.target);
                    sheet_by_path.entry(path).or_insert(*idx);
                }
            }
        }
        for (path, bytes) in entries {
            if read.contains(path.as_str()) {
                continue;
            }
            let parse = sheetkit_xml::table::parse_table_xml;
            let table_xml = crate::workbook::aux::parse_aux_part(path, bytes, parse)?;
            if let Some(&idx) = sheet_by_path.get(path.as_str()) {
                tables.push((Cow::Owned(table_xml), idx));
            }
        }
        Ok(tables)
    }

    /// Delete a table from a sheet by name.
    ///
    /// Removes the table part, relationship, and content type entries. Fails
    /// without changing the workbook while a slicer on any sheet filters the
    /// table; delete the slicer first.
    pub fn delete_table(&mut self, sheet: &str, table_name: &str) -> Result<()> {
        use crate::workbook::aux::AuxCategory;

        self.hydrate_tables()?;
        let sheet_idx = self.sheet_index(sheet)?;

        let pos = self
            .tables
            .iter()
            .position(|(_, t, idx)| t.name == table_name && *idx == sheet_idx);
        let Some(pos) = pos else {
            return Err(Error::TableNotFound {
                name: table_name.to_string(),
            });
        };
        if let Some(slicer) = self.slicer_of_table(self.tables[pos].1.id) {
            return Err(Error::InvalidArgument(format!(
                "table '{table_name}' is used by slicer '{slicer}'; delete the slicer first"
            )));
        }
        let (path, _, _) = self.tables.remove(pos);
        // The query that filled the table.
        self.remove_relationships_of(&path);
        self.deferred_parts.mark_dirty(AuxCategory::Tables);
        self.mark_sheet_dirty(sheet_idx);
        Ok(())
    }

    /// The name of a slicer that filters the table with the ID `table_id`, or
    /// `None` when no slicer cache of the workbook references the table. A cache
    /// that no slicer shows is reported by its own name. Parts that are not
    /// loaded yet are read but stay deferred.
    fn slicer_of_table(&self, table_id: u32) -> Option<String> {
        use crate::workbook::aux::{decode_aux_xml, parse_aux_part, AuxCategory};
        use sheetkit_xml::slicer::{
            parse_slicer_cache, parse_slicer_definitions_xml, SlicerCacheDefinition,
            SlicerDefinitions,
        };

        let _scope = self.aux_parse_scope();
        let filters_table = |cache: &SlicerCacheDefinition| {
            let source = cache.table_slicer_cache.as_ref();
            source.is_some_and(|source| source.table_id == table_id)
        };
        let deferred = |category| self.deferred_parts.entries(category).unwrap_or_default();
        let loaded_cache = self.slicer_caches.iter().map(|(_, cache)| cache);
        let cache_name = loaded_cache
            .filter(|cache| filters_table(cache))
            .map(|cache| cache.name.clone())
            .next()
            .or_else(|| {
                deferred(AuxCategory::SlicerCaches)
                    .iter()
                    .filter_map(|(path, bytes)| {
                        parse_slicer_cache(decode_aux_xml(path, bytes).ok()?)
                    })
                    .find(|cache| filters_table(cache))
                    .map(|cache| cache.name)
            })?;

        let shown_by = |definitions: &SlicerDefinitions| {
            let mut slicers = definitions.slicers.iter();
            let slicer = slicers.find(|slicer| slicer.cache == cache_name)?;
            Some(slicer.name.clone())
        };
        let loaded = self.slicer_defs.iter().find_map(|(_, defs)| shown_by(defs));
        let slicer = loaded.or_else(|| {
            let parts = deferred(AuxCategory::Slicers).iter();
            parts
                .filter_map(|(path, bytes)| {
                    parse_aux_part(path, bytes, parse_slicer_definitions_xml).ok()
                })
                .find_map(|definitions| shown_by(&definitions))
        });
        Some(slicer.unwrap_or(cache_name))
    }
}
