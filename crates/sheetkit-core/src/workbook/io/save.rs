//! Saving: validation of the model, then a plan of every package part, then
//! writing the planned parts.
//!
//! [`plan`] defines the plan and the order of the parts. Each part family adds
//! its parts in its own module, and [`emit`] writes them.

use super::*;

mod comments_vml;
mod core_parts;
mod doc_props;
mod drawings;
mod emit;
mod package_meta;
mod pivots;
mod plan;
mod tables;
mod worksheets;

impl Workbook {
    pub(super) fn validate_save_model(&self, limits: crate::save::SaveLimits) -> Result<()> {
        let limits = limits.validate_for(self.trust())?;
        self.validate_streamed_style_ids()?;
        let mut rows = 0u64;
        let mut cells = 0u64;

        for (index, (_, worksheet)) in self.worksheets.iter().enumerate() {
            if let Some(streamed) = self.streamed_sheets.get(&index) {
                rows = rows.saturating_add(streamed.row_count);
                cells = cells.saturating_add(streamed.cell_count);
                let xml_bytes = streamed_worksheet_xml_bytes(streamed);
                reject_save_metric(
                    crate::resource::ResourceDimension::XmlBytes,
                    xml_bytes,
                    limits.xml_part_bytes,
                )?;
            } else if self
                .sheet_package_backed
                .get(index)
                .copied()
                .unwrap_or(false)
                && (!self.sheet_dirty.get(index).copied().unwrap_or(true)
                    || (!self.sheet_included.get(index).copied().unwrap_or(true)
                        && !self.sheet_materialized.get(index).copied().unwrap_or(true)))
            {
                let source = self.package_source.as_ref().ok_or_else(|| {
                    Error::Internal("package-backed sheet has no source".to_string())
                })?;
                let (_, raw_rows, raw_cells) = source
                    .worksheet_save_metrics(&self.sheet_part_path(index), limits.xml_part_bytes)?;
                rows = rows.saturating_add(raw_rows);
                cells = cells.saturating_add(raw_cells);
            } else if !self.sheet_dirty.get(index).copied().unwrap_or(true) {
                if let Some(Some(raw)) = self.raw_sheet_xml.get(index) {
                    let (raw_rows, raw_cells) = worksheet_xml_metrics(raw, limits.xml_part_bytes)?;
                    rows = rows.saturating_add(raw_rows);
                    cells = cells.saturating_add(raw_cells);
                } else if let Some(worksheet) = worksheet.get() {
                    rows = rows.saturating_add(
                        u64::try_from(worksheet.sheet_data.rows.len()).unwrap_or(u64::MAX),
                    );
                    for row in &worksheet.sheet_data.rows {
                        cells = cells
                            .saturating_add(u64::try_from(row.cells.len()).unwrap_or(u64::MAX));
                    }
                }
            } else if let Some(worksheet) = worksheet.get() {
                rows = rows.saturating_add(
                    u64::try_from(worksheet.sheet_data.rows.len()).unwrap_or(u64::MAX),
                );
                for row in &worksheet.sheet_data.rows {
                    cells =
                        cells.saturating_add(u64::try_from(row.cells.len()).unwrap_or(u64::MAX));
                }
            }

            reject_save_metric(
                crate::resource::ResourceDimension::RowCount,
                rows,
                limits.row_count,
            )?;
            reject_save_metric(
                crate::resource::ResourceDimension::CellCount,
                cells,
                limits.cell_count,
            )?;
        }
        Ok(())
    }

    /// Require every style ID referenced by a streamed sheet to exist in the
    /// stylesheet. Stream writers have no stylesheet, so their IDs are
    /// checked when the workbook is saved. Returns
    /// [`Error::StyleNotFound`] with the largest missing ID. Cells of
    /// loaded worksheets keep their style indexes unchecked.
    pub(super) fn validate_streamed_style_ids(&self) -> Result<()> {
        let registered = self.stylesheet.cell_xfs.xfs.len();
        let missing = self
            .streamed_sheets
            .values()
            .filter_map(|streamed| streamed.max_style_id)
            .filter(|id| usize::try_from(*id).map_or(true, |id| id >= registered))
            .max();
        match missing {
            Some(id) => Err(Error::StyleNotFound { id }),
            None => Ok(()),
        }
    }

    /// Write all workbook parts into the given ZIP writer.
    ///
    /// When `format_override` is `Some`, that format is used for the workbook
    /// content type instead of the stored `self.format`. This allows `save()`
    /// to infer the format from the file extension without mutating `self`.
    pub(super) fn write_zip_contents<W: std::io::Write + std::io::Seek>(
        &self,
        zip: &mut zip::ZipWriter<W>,
        options: SimpleFileOptions,
        format_override: Option<WorkbookFormat>,
        limits: crate::save::SaveLimits,
    ) -> Result<()> {
        let parts = self.plan_save(format_override.unwrap_or(self.format))?;
        self.emit_parts(&parts, zip, options, limits)
    }
}
