//! Sparklines: adding, listing, removal and hydration from the package.

use super::*;

impl Workbook {
    /// Add a sparkline to a worksheet, in a group of its own. The sparkline
    /// groups that the sheet has already are not changed.
    pub fn add_sparkline(
        &mut self,
        sheet: &str,
        config: &crate::sparkline::SparklineConfig,
    ) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        crate::sparkline::validate_sparkline_config(config)?;
        self.worksheet_mut_by_index(idx)?;
        self.hydrate_sparklines_for_sheet(idx);
        while self.sheet_sparklines.len() <= idx {
            self.sheet_sparklines.push(vec![]);
            self.sheet_sparklines_hydrated.push(true);
        }
        self.sheet_sparklines[idx].push(config.clone());
        Ok(())
    }

    /// Get all sparklines for a worksheet.
    pub fn get_sparklines(&self, sheet: &str) -> Result<Vec<crate::sparkline::SparklineConfig>> {
        let idx = self.sheet_index(sheet)?;
        Ok(self.sparklines_for_sheet(idx))
    }

    /// Remove a sparkline by its location cell reference. The other sparklines
    /// of its group keep their settings, and other groups are not changed.
    pub fn remove_sparkline(&mut self, sheet: &str, location: &str) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        self.reject_streamed_mutation(idx)?;
        self.ensure_hydrated(idx)?;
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
        let removed = sparklines.remove(pos);
        let equal_before = sparklines[..pos].iter().filter(|s| **s == removed);
        let position = equal_before.count();
        // Taken out of the original text now, so that an equal sparkline added
        // later is a new one instead of this one with its settings.
        self.remove_captured_sparkline(idx, &removed, position)
    }

    /// The sparklines of a sheet, read from its extension list while no
    /// operation has loaded them.
    fn sparklines_for_sheet(&self, sheet_idx: usize) -> Vec<crate::sparkline::SparklineConfig> {
        if let Some(sparklines) = self.loaded_sparklines(sheet_idx) {
            return sparklines.to_vec();
        }
        if let Some(worksheet) = self.loaded_worksheet(sheet_idx) {
            return crate::workbook::io::captured_sparklines(&worksheet.ext_lst);
        }
        if let Some(bytes) = self.raw_sheet_xml.get(sheet_idx).and_then(Option::as_deref) {
            return crate::workbook::io::parse_sparklines_from_xml(&String::from_utf8_lossy(bytes));
        }
        let fragment = self.source_extension_list(sheet_idx).ok().flatten();
        fragment
            .map(|bytes| {
                crate::workbook::io::parse_sparklines_from_xml(&String::from_utf8_lossy(&bytes))
            })
            .unwrap_or_default()
    }

    /// The sparklines that an operation has loaded or changed; `None` while
    /// only the sheet's extension list holds them.
    pub(in crate::workbook) fn loaded_sparklines(
        &self,
        sheet_idx: usize,
    ) -> Option<&[crate::sparkline::SparklineConfig]> {
        let is_loaded = self.sheet_sparklines_hydrated.get(sheet_idx).copied();
        if !is_loaded.unwrap_or(false) {
            return None;
        }
        self.sheet_sparklines.get(sheet_idx).map(Vec::as_slice)
    }

    /// Materialize lazy sparkline data before mutating it.
    pub(in crate::workbook) fn hydrate_sparklines_for_sheet(&mut self, sheet_idx: usize) {
        if self.loaded_sparklines(sheet_idx).is_some() {
            return;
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
