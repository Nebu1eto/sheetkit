//! Data validation and conditional formatting.

use super::*;

impl Workbook {
    /// Add a data validation rule to a sheet.
    ///
    /// `config.sqref` accepts the same references as
    /// [`Self::set_conditional_format`] and is stored the same way. See
    /// [`crate::validation::add_validation`] for the errors.
    pub fn add_data_validation(
        &mut self,
        sheet: &str,
        config: &DataValidationConfig,
    ) -> Result<()> {
        self.edit_worksheet(sheet, |ws| crate::validation::add_validation(ws, config))
    }

    /// Get all data validation rules for a sheet.
    pub fn get_data_validations(&self, sheet: &str) -> Result<Vec<DataValidationConfig>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::validation::get_validations(ws))
    }

    /// Remove a data validation rule matching the given cell range from a sheet.
    ///
    /// Matches stored ranges exactly or in their normalized form, so
    /// `"A:A"` removes rules stored as `A1:A1048576`.
    pub fn remove_data_validation(&mut self, sheet: &str, sqref: &str) -> Result<()> {
        self.edit_worksheet(sheet, |ws| crate::validation::remove_validation(ws, sqref))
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
        crate::conditional::normalize_sqref(sqref)?;
        self.reject_streamed_mutation(idx)?;
        self.ensure_hydrated(idx)?;
        let ws = self.worksheets[idx].1.get_mut().unwrap();
        let (stylesheet, index) = self.stylesheet.indexed();
        crate::conditional::set_conditional_format_with_scan_limit(
            ws,
            stylesheet,
            index,
            sqref,
            rules,
            self.limits.style_scan_entries,
        )?;
        self.mark_sheet_dirty(idx);
        Ok(())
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
        self.edit_worksheet(sheet, |ws| {
            crate::conditional::delete_conditional_format(ws, sqref)
        })
    }
}
