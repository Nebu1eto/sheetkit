//! Sparklines: adding, listing, removal and hydration from the package.

use super::*;

impl Workbook {
    /// Add a sparkline to a worksheet.
    pub fn add_sparkline(
        &mut self,
        sheet: &str,
        config: &crate::sparkline::SparklineConfig,
    ) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        crate::sparkline::validate_sparkline_config(config)?;
        self.hydrate_sparklines_for_sheet(idx);
        while self.sheet_sparklines.len() <= idx {
            self.sheet_sparklines.push(vec![]);
            self.sheet_sparklines_hydrated.push(true);
        }
        self.sheet_sparklines[idx].push(config.clone());
        self.mark_sheet_dirty(idx);
        Ok(())
    }

    /// Get all sparklines for a worksheet.
    pub fn get_sparklines(&self, sheet: &str) -> Result<Vec<crate::sparkline::SparklineConfig>> {
        let idx = self.sheet_index(sheet)?;
        Ok(self.sparklines_for_sheet(idx))
    }

    /// Remove a sparkline by its location cell reference.
    pub fn remove_sparkline(&mut self, sheet: &str, location: &str) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        self.hydrate_sparklines_for_sheet(idx);
        let sparklines = self
            .sheet_sparklines
            .get_mut(idx)
            .ok_or_else(|| Error::Internal(format!("no sparkline data for sheet '{sheet}'")))?;
        let pos = sparklines
            .iter()
            .position(|s| s.location == location)
            .ok_or_else(|| {
                Error::Internal(format!(
                    "sparkline at location '{location}' not found on sheet '{sheet}'"
                ))
            })?;
        sparklines.remove(pos);
        self.mark_sheet_dirty(idx);
        Ok(())
    }

    /// Return sparklines from typed data or a read-only parse of lazy sheet XML.
    fn sparklines_for_sheet(&self, sheet_idx: usize) -> Vec<crate::sparkline::SparklineConfig> {
        if self
            .sheet_sparklines_hydrated
            .get(sheet_idx)
            .copied()
            .unwrap_or(false)
        {
            return self
                .sheet_sparklines
                .get(sheet_idx)
                .cloned()
                .unwrap_or_default();
        }
        if let Some(bytes) = self.raw_sheet_xml.get(sheet_idx).and_then(Option::as_deref) {
            return crate::workbook::io::parse_sparklines_from_xml(&String::from_utf8_lossy(bytes));
        }
        if let Some(bytes) = self
            .raw_sheet_extensions
            .get(sheet_idx)
            .and_then(Option::as_deref)
        {
            return crate::workbook::io::parse_sparklines_from_xml(&String::from_utf8_lossy(bytes));
        }
        if self
            .sheet_package_backed
            .get(sheet_idx)
            .copied()
            .unwrap_or(false)
        {
            self.package_source
                .as_ref()
                .and_then(|source| {
                    source
                        .worksheet_extension_fragment(
                            &self.sheet_part_path(sheet_idx),
                            &self.limits().open,
                        )
                        .ok()
                        .flatten()
                })
                .map(|bytes| {
                    crate::workbook::io::parse_sparklines_from_xml(&String::from_utf8_lossy(&bytes))
                })
                .unwrap_or_default()
        } else {
            Vec::new()
        }
    }

    /// Materialize lazy sparkline data before mutating it.
    pub(in crate::workbook) fn hydrate_sparklines_for_sheet(&mut self, sheet_idx: usize) {
        if self
            .sheet_sparklines_hydrated
            .get(sheet_idx)
            .copied()
            .unwrap_or(false)
        {
            return;
        }
        while self.raw_sheet_extensions.len() <= sheet_idx {
            self.raw_sheet_extensions.push(None);
        }
        if self
            .raw_sheet_xml
            .get(sheet_idx)
            .and_then(Option::as_ref)
            .is_none()
            && self.raw_sheet_extensions[sheet_idx].is_none()
        {
            let extension = if self
                .sheet_package_backed
                .get(sheet_idx)
                .copied()
                .unwrap_or(false)
            {
                self.package_source.as_ref().and_then(|source| {
                    source
                        .worksheet_extension_fragment(
                            &self.sheet_part_path(sheet_idx),
                            &self.limits().open,
                        )
                        .ok()
                        .flatten()
                })
            } else {
                None
            };
            self.raw_sheet_extensions[sheet_idx] = extension;
        }
        let sparklines = self.sparklines_for_sheet(sheet_idx);
        while self.sheet_sparklines.len() <= sheet_idx {
            self.sheet_sparklines.push(vec![]);
            self.sheet_sparklines_hydrated.push(false);
        }
        self.sheet_sparklines[sheet_idx] = sparklines;
        self.sheet_sparklines_hydrated[sheet_idx] = true;
    }
}
