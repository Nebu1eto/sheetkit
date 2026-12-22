//! Cell hyperlinks.

use super::*;

impl Workbook {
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
}
