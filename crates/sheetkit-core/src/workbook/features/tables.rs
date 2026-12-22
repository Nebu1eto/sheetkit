//! Auto filters and tables.

use super::*;

impl Workbook {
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
}
