//! Worksheet parts and their relationship parts.

use std::borrow::Cow;

use super::plan::{
    ClaimedPath, PartBody, PartOrder, SavePlan, SheetLinks, WorksheetEntry, XmlModel,
};
use super::worksheet_emit::{
    controls_xml, lists_slicers, merged_extensions, parse_extension_list, TableSlicerIndex,
};
use super::*;
use sheetkit_xml::worksheet::{TablePart, TableParts};

/// A worksheet that is serialized from its model when it is written.
pub(super) struct WorksheetModel {
    index: usize,
    links: SheetLinks,
    /// Relationship ID of each slicer part, and whether it filters a table.
    slicers: Vec<(String, Option<bool>)>,
}

impl Workbook {
    /// Claim the path of every worksheet, in sheet order.
    pub(super) fn claim_worksheets(&self, plan: &mut SavePlan<'_>) -> Result<Vec<ClaimedPath>> {
        (0..self.worksheets.len())
            .map(|index| plan.claim(self.sheet_part_path(index)))
            .collect()
    }

    /// Plan the worksheets and their relationship parts. Runs after the
    /// families that link parts to a worksheet.
    ///
    /// A clean sheet is copied from its original bytes, unless a relationship
    /// that its XML names was replaced. A dirty sheet is always serialized,
    /// even when original bytes are present.
    pub(super) fn plan_worksheets<'a>(
        &'a self,
        plan: &mut SavePlan<'a>,
        paths: Vec<ClaimedPath>,
        slicer_index: &TableSlicerIndex,
    ) -> Result<()> {
        let sheet_links = std::mem::take(&mut plan.sheet_links);
        for (index, (path, links)) in paths.into_iter().zip(sheet_links).enumerate() {
            let sheet_path = path.as_str().to_string();
            let slicers: Vec<(String, Option<bool>)> = plan
                .worksheet_rels
                .get(&index)
                .into_iter()
                .flat_map(|relationships| &relationships.relationships)
                .filter(|relationship| relationship.rel_type == rel_types::SLICER)
                .map(|relationship| {
                    let part = resolve_relationship_target(&sheet_path, &relationship.target);
                    let is_table = slicer_index.slicer_part_is_table(&part);
                    (relationship.id.clone(), is_table)
                })
                .collect();
            let order = PartOrder::Worksheet(index, WorksheetEntry::Part);
            let body = self
                .source_worksheet_body(index, &links, &slicers)?
                .unwrap_or_else(|| {
                    PartBody::Worksheet(Box::new(WorksheetModel {
                        index,
                        links,
                        slicers,
                    }))
                });
            plan.add(path, order, None, body);

            if let Some(relationships) = plan.worksheet_rels.remove(&index) {
                let model = XmlModel::Relationships(Cow::Owned(relationships));
                plan.add_new(
                    relationship_part_path(&sheet_path),
                    PartOrder::Worksheet(index, WorksheetEntry::Relationships),
                    None,
                    PartBody::Xml(model),
                )?;
            }
        }
        Ok(())
    }

    /// The body of a worksheet that needs no serialization: streamed rows, or
    /// the original bytes of a clean sheet whose links stay as they are.
    fn source_worksheet_body(
        &self,
        index: usize,
        links: &SheetLinks,
        slicers: &[(String, Option<bool>)],
    ) -> Result<Option<PartBody<'_>>> {
        if let Some(streamed) = self.streamed_sheets.get(&index) {
            return Ok(Some(PartBody::StreamedWorksheet(streamed)));
        }
        if self.sheet_dirty.get(index).copied().unwrap_or(true) {
            return Ok(None);
        }
        let is_worksheet = self.sheet_kind(index) == SheetKind::Worksheet;
        if is_worksheet && (links.is_changed() || !self.source_lists_slicers(index, slicers)?) {
            return Ok(None);
        }
        if let Some(Some(bytes)) = self.raw_sheet_xml.get(index) {
            return Ok(Some(PartBody::XmlBytes(bytes.into())));
        }
        Ok(self
            .sheet_package_backed
            .get(index)
            .copied()
            .unwrap_or(false)
            .then_some(PartBody::SourceEntry))
    }

    /// Whether the original XML of a clean sheet lists exactly `slicers`. A
    /// slicer can be added without a change to the worksheet model.
    fn source_lists_slicers(
        &self,
        index: usize,
        slicers: &[(String, Option<bool>)],
    ) -> Result<bool> {
        if slicers.is_empty() {
            return Ok(true);
        }
        if let Some(worksheet) = self.loaded_worksheet(index) {
            return Ok(lists_slicers(&worksheet.ext_lst, slicers));
        }
        let Some(list) = self.source_extension_list(index)? else {
            return Ok(false);
        };
        let list = std::str::from_utf8(&list).map_err(|e| Error::XmlParse(e.to_string()))?;
        Ok(lists_slicers(&parse_extension_list(list)?, slicers))
    }

    /// The complete worksheet to serialize at `index`.
    ///
    /// This deliberately avoids `worksheet_ref_by_index`, which applies the
    /// `sheet_rows` limit and would lose rows of a sheet the caller never read.
    /// The typed worksheet of a sheet excluded by `OpenOptions::sheets` is an
    /// empty placeholder, so its original XML is preferred.
    fn worksheet_for_save(&self, index: usize) -> Result<Cow<'_, WorksheetXml>> {
        let flag = |flags: &[bool], default| flags.get(index).copied().unwrap_or(default);
        let is_dirty = flag(&self.sheet_dirty, true);
        let is_included = flag(&self.sheet_included, true);
        let has_source = flag(&self.sheet_package_backed, false) && self.package_source.is_some();
        let is_placeholder = !is_included && !flag(&self.sheet_materialized, true);
        let typed = self
            .worksheets
            .get(index)
            .and_then(|(_, worksheet)| worksheet.get());

        if is_placeholder && has_source {
            return self
                .deserialize_package_sheet_for_save(index)
                .map(Cow::Owned);
        }
        if is_dirty {
            if let Some(worksheet) = typed {
                return Ok(Cow::Borrowed(worksheet));
            }
        }
        if let Some(Some(bytes)) = self.raw_sheet_xml.get(index) {
            return deserialize_worksheet_xml(bytes, &self.limits.open, self.limits.event_buffer)
                .map(Cow::Owned);
        }
        if has_source && is_included {
            return self
                .deserialize_package_sheet_for_save(index)
                .map(Cow::Owned);
        }
        typed.map(Cow::Borrowed).ok_or_else(|| {
            Error::Internal(format!("worksheet at index {index} has no content to save"))
        })
    }

    /// Serialize one planned worksheet into the archive.
    pub(super) fn write_worksheet_model<W: std::io::Write + std::io::Seek>(
        &self,
        zip: &mut zip::ZipWriter<W>,
        path: &str,
        model: &WorksheetModel,
        options: SimpleFileOptions,
        limit: u64,
    ) -> Result<()> {
        use sheetkit_xml::worksheet::LegacyDrawingRef;

        let WorksheetModel {
            index,
            links,
            slicers,
        } = model;
        let worksheet = self.worksheet_for_save(*index)?;
        let legacy_drawing = links
            .legacy_drawing
            .clone()
            .map(|id| id.map(|r_id| LegacyDrawingRef { r_id }));
        let table_parts = links
            .table_parts
            .as_ref()
            .map(|ids| listed_table_parts(worksheet.table_parts.as_ref(), ids));
        let controls = links
            .controls
            .as_ref()
            .map(|controls| controls_xml(controls));
        let extensions = merged_extensions(&worksheet, self.loaded_sparklines(*index), slicers);
        let overlay = WorksheetOverlay {
            legacy_drawing: legacy_drawing.as_ref().map(Option::as_ref),
            table_parts: table_parts.as_ref().map(Option::as_ref),
            controls: controls.as_ref().map(Option::as_deref),
            ext_lst: extensions.as_deref(),
        };
        write_worksheet_part(zip, path, &worksheet, &overlay, options, limit)
    }
}

impl SheetLinks {
    /// Whether the worksheet has to be written with another link than the one
    /// it has.
    fn is_changed(&self) -> bool {
        self.legacy_drawing.is_some() || self.table_parts.is_some() || self.controls.is_some()
    }
}

/// The `tableParts` element for the relationships `ids`: those that `current`
/// lists in their order, then the others. `None` when there are none.
fn listed_table_parts(current: Option<&TableParts>, ids: &[String]) -> Option<TableParts> {
    let mut unlisted: HashSet<&str> = ids.iter().map(String::as_str).collect();
    let mut listed: Vec<TablePart> = current
        .into_iter()
        .flat_map(|current| &current.table_parts)
        .filter(|part| unlisted.remove(part.r_id.as_str()))
        .cloned()
        .collect();
    let new_ids = ids.iter().filter(|id| unlisted.contains(id.as_str()));
    listed.extend(new_ids.map(|id| TablePart { r_id: id.clone() }));
    (!listed.is_empty()).then(|| TableParts {
        count: u32::try_from(listed.len()).ok(),
        table_parts: listed,
    })
}
