//! Worksheet parts and their relationship parts.

use std::borrow::Cow;

use super::plan::{
    ClaimedPath, PartBody, PartOrder, SavePlan, SheetLinks, WorksheetEntry, XmlModel,
};
use super::worksheet_emit::{serialize_worksheet_with_slicer_extras, TableSlicerIndex};
use super::*;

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
    /// A clean sheet is copied from its original bytes, unless comments,
    /// tables, slicers or sparklines have to be written into its XML. A dirty
    /// sheet is always serialized, even when original bytes are present.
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
                .source_worksheet_body(index, &links, &slicers)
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
    /// the original bytes of a clean sheet that gets no new links.
    fn source_worksheet_body(
        &self,
        index: usize,
        links: &SheetLinks,
        slicers: &[(String, Option<bool>)],
    ) -> Option<PartBody<'_>> {
        if let Some(streamed) = self.streamed_sheets.get(&index) {
            return Some(PartBody::StreamedWorksheet(streamed));
        }
        let gets_links = matches!(links.legacy_drawing, Some(Some(_)))
            || links
                .table_parts
                .as_ref()
                .is_some_and(|ids| !ids.is_empty())
            || !slicers.is_empty()
            || self
                .sheet_sparklines
                .get(index)
                .is_some_and(|sparklines| !sparklines.is_empty());
        let is_included = self.sheet_included.get(index).copied().unwrap_or(true);
        if self.sheet_dirty.get(index).copied().unwrap_or(true) || (is_included && gets_links) {
            return None;
        }
        if let Some(Some(bytes)) = self.raw_sheet_xml.get(index) {
            return Some(PartBody::XmlBytes(bytes.into()));
        }
        self.sheet_package_backed
            .get(index)
            .copied()
            .unwrap_or(false)
            .then_some(PartBody::SourceEntry)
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

        if is_dirty {
            if is_placeholder && has_source {
                return self
                    .deserialize_package_sheet_for_save(index)
                    .map(Cow::Owned);
            }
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
        use sheetkit_xml::worksheet::{TablePart, TableParts};

        let WorksheetModel {
            index,
            links,
            slicers,
        } = model;
        let index = *index;
        let mut worksheet = self.worksheet_for_save(index)?;
        let mut is_patched = false;
        if let Some(ids) = &links.table_parts {
            if !ids.is_empty() || worksheet.table_parts.is_some() {
                worksheet.to_mut().table_parts = (!ids.is_empty()).then(|| TableParts {
                    count: u32::try_from(ids.len()).ok(),
                    table_parts: ids
                        .iter()
                        .map(|id| TablePart { r_id: id.clone() })
                        .collect(),
                });
                is_patched = true;
            }
        }
        if matches!(links.legacy_drawing, Some(None)) && worksheet.legacy_drawing.is_some() {
            worksheet.to_mut().legacy_drawing = None;
            is_patched = true;
        }

        let legacy_drawing = links.legacy_drawing.as_ref().and_then(Option::as_deref);
        let sparklines = self
            .sheet_sparklines
            .get(index)
            .map(Vec::as_slice)
            .unwrap_or_default();
        if !is_patched
            && legacy_drawing.is_none()
            && sparklines.is_empty()
            && slicers.is_empty()
            && links.controls.is_none()
        {
            return write_worksheet_part(zip, path, &worksheet, options, limit);
        }

        let mut source_xml = [&self.raw_sheet_xml, &self.raw_sheet_extensions]
            .into_iter()
            .find_map(|sources| sources.get(index)?.as_deref())
            .map(Cow::Borrowed);
        let is_package_backed = self
            .sheet_package_backed
            .get(index)
            .copied()
            .unwrap_or(false);
        if source_xml.is_none() && is_package_backed {
            if let Some(source) = &self.package_source {
                source_xml = source
                    .worksheet_extension_fragment(path, &self.limits.open)?
                    .map(Cow::Owned);
            }
        }
        let slicer_ids: Vec<(&str, Option<bool>)> = slicers
            .iter()
            .map(|(id, is_table)| (id.as_str(), *is_table))
            .collect();
        let xml = serialize_worksheet_with_slicer_extras(
            &worksheet,
            sparklines,
            legacy_drawing,
            source_xml.as_deref(),
            &slicer_ids,
            links.controls.as_deref().unwrap_or_default(),
            links.controls.is_some(),
        )?;
        write_generated_xml_part(zip, path, &xml, options, limit)
    }
}
