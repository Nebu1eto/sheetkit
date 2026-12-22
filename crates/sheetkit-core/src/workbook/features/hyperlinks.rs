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
        self.write_hyperlinks(sheet_idx, vec![link])
    }

    /// Set several hyperlinks on a sheet.
    ///
    /// Each entry is the cell or range, the target, the optional display text,
    /// and the optional tooltip. The result is the same as calling
    /// [`Self::set_cell_hyperlink`] for each entry in order, at a lower cost
    /// when many links are replaced. An invalid entry returns its error and
    /// leaves the sheet unchanged.
    pub fn set_cell_hyperlinks(
        &mut self,
        sheet: &str,
        links: &[crate::hyperlink::CellHyperlink<'_>],
    ) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let links = crate::hyperlink::validate_hyperlinks(links)?;
        self.write_hyperlinks(sheet_idx, links)
    }

    fn write_hyperlinks(
        &mut self,
        sheet_idx: usize,
        links: Vec<crate::hyperlink::ValidHyperlink<'_>>,
    ) -> Result<()> {
        self.worksheet_mut_keeping_groups(sheet_idx)?;
        let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();
        let keys: Vec<_> = links.iter().map(|link| Some(link.key)).collect();
        let keys = keys.into_iter();
        self.worksheet_rels
            .edit_links(sheet_idx, ws, keys, |index, ws, rels| {
                index.write(ws, rels, links);
            });
        Ok(())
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
        if ws.hyperlinks.is_none() {
            return Ok(None);
        }
        let key = crate::hyperlink::hyperlink_ref_key(cell).ok();
        let links = &self.worksheet_rels;
        Ok(links.read_links(sheet_idx, ws, key, |index, rels| index.get(ws, rels, cell)))
    }

    /// Delete a hyperlink from a cell.
    ///
    /// Removes both the hyperlink element from the worksheet XML and any
    /// associated relationship entry. `cell` matches the stored reference
    /// in any A1 spelling.
    pub fn delete_cell_hyperlink(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        self.worksheet_mut_keeping_groups(sheet_idx)?;
        let ws = self.worksheets[sheet_idx].1.get_mut().unwrap();
        let key = std::iter::once(crate::hyperlink::hyperlink_ref_key(cell).ok());
        self.worksheet_rels
            .edit_links(sheet_idx, ws, key, |index, ws, rels| {
                index.delete(ws, rels, cell);
            });
        Ok(())
    }
}
