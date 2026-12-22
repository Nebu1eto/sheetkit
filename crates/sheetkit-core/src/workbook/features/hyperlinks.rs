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
        let link = crate::hyperlink::validate_hyperlink(cell, &link, display, tooltip)?;
        let (ws, rels) = self.hyperlink_parts_mut(sheet_idx)?;
        crate::hyperlink::write_hyperlinks(ws, rels, vec![link]);
        Ok(())
    }

    /// Set several hyperlinks on a sheet.
    ///
    /// Each entry is the cell or range, the target, the optional display text,
    /// and the optional tooltip. The result is the same as calling
    /// [`Self::set_cell_hyperlink`] for each entry in order, but the existing
    /// links are read only once, so prefer this method for many links. An
    /// invalid entry returns its error and leaves the sheet unchanged.
    pub fn set_cell_hyperlinks(
        &mut self,
        sheet: &str,
        links: &[crate::hyperlink::CellHyperlink<'_>],
    ) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let links = crate::hyperlink::validate_hyperlinks(links)?;
        let (ws, rels) = self.hyperlink_parts_mut(sheet_idx)?;
        crate::hyperlink::write_hyperlinks(ws, rels, links);
        Ok(())
    }

    /// The worksheet at `sheet_idx`, marked as changed, and its relationships.
    fn hyperlink_parts_mut(
        &mut self,
        sheet_idx: usize,
    ) -> Result<(&mut WorksheetXml, &mut Relationships)> {
        self.worksheet_mut_by_index(sheet_idx)?;
        let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();
        let rels = self
            .worksheet_rels
            .entry(sheet_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        Ok((ws, rels))
    }

    /// Get hyperlink information for a cell.
    ///
    /// Returns `None` if the cell has no hyperlink. `cell` matches the
    /// stored reference in any A1 spelling. See
    /// [`crate::hyperlink::get_cell_hyperlink`] for how the target is read.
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
        let (ws, rels) = self.hyperlink_parts_mut(sheet_idx)?;
        crate::hyperlink::delete_cell_hyperlink(ws, rels, cell)
    }
}
