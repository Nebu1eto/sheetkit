//! Workbook, styles, shared strings, theme, calculation chain and VBA parts.

use super::plan::{internal_target, push_relationship, PartBody, PartOrder, SavePlan, XmlModel};
use super::worksheet_emit::{
    extension_relationship_ids, find_extension_list, partition_slicer_rids, retained_extensions,
    TableSlicerIndex, PIVOT_SLICER_CACHES_EXT_URI, TABLE_SLICER_CACHES_EXT_URI,
};
use super::*;

const WORKBOOK_PATH: &str = "xl/workbook.xml";
const STYLES_PATH: &str = "xl/styles.xml";
const SHARED_STRINGS_PATH: &str = "xl/sharedStrings.xml";
const THEME_PATH: &str = "xl/theme/theme1.xml";
const VBA_PATH: &str = "xl/vbaProject.bin";
const CALC_CHAIN_PATH: &str = "xl/calcChain.xml";

impl Workbook {
    /// Plan the parts that belong to the workbook as a whole, and decide which
    /// source parts of these families the save leaves out.
    pub(super) fn plan_core_parts<'a>(
        &'a self,
        plan: &mut SavePlan<'a>,
        format: WorkbookFormat,
        slicers: &TableSlicerIndex,
    ) -> Result<()> {
        if let Some(entry) = plan
            .content_types
            .overrides
            .iter_mut()
            .find(|entry| entry.part_name == "/xl/workbook.xml")
        {
            entry.content_type = format.content_type().to_string();
        }
        let body = self.workbook_part_body(plan, slicers)?;
        plan.add_new(WORKBOOK_PATH, PartOrder::Workbook, None, body)?;

        let styles = PartBody::Xml(XmlModel::Styles(&self.stylesheet));
        plan.add_new(STYLES_PATH, PartOrder::Styles, None, styles)?;
        link_workbook_part(plan, STYLES_PATH, rel_types::STYLES, mime_types::STYLES);

        self.plan_shared_strings(plan)?;
        self.plan_vba(plan, format)?;
        self.plan_theme(plan)?;
        self.omit_stale_calc_chain(plan);
        Ok(())
    }

    /// The original workbook XML while the model is unchanged, otherwise the
    /// serialized model. Slicer caches are listed from their relationships.
    fn workbook_part_body(
        &self,
        plan: &SavePlan<'_>,
        slicers: &TableSlicerIndex,
    ) -> Result<PartBody<'_>> {
        let slicer_cache_rids: Vec<(&str, Option<bool>)> = plan
            .workbook_rels
            .relationships
            .iter()
            .filter(|relationship| relationship.rel_type == rel_types::SLICER_CACHE)
            .map(|relationship| {
                let path = resolve_relationship_target(WORKBOOK_PATH, &relationship.target);
                (relationship.id.as_str(), slicers.cache_is_table(&path))
            })
            .collect();
        let raw = self.raw_workbook_xml.as_deref();
        if !slicer_cache_rids.is_empty() {
            return serialize_workbook_with_slicer_extensions(
                &self.workbook_xml,
                raw,
                &slicer_cache_rids,
            )
            .map(PartBody::GeneratedXml);
        }
        Ok(match (raw, &self.workbook_xml_baseline) {
            (Some(raw), Some(baseline)) if self.workbook_xml == *baseline => {
                PartBody::XmlBytes(raw.into())
            }
            _ => PartBody::Xml(XmlModel::Workbook(&self.workbook_xml)),
        })
    }

    /// The shared string table is always written, so it is always linked. No
    /// other relationship may stand for it or name another table.
    fn plan_shared_strings<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        plan.add_new(
            SHARED_STRINGS_PATH,
            PartOrder::SharedStrings,
            Some(mime_types::SHARED_STRINGS),
            PartBody::SharedStrings(&self.sst_runtime),
        )?;
        plan.workbook_rels.relationships.retain(|relationship| {
            let names_table = internal_target(WORKBOOK_PATH, relationship)
                .is_some_and(|target| target.eq_ignore_ascii_case(SHARED_STRINGS_PATH));
            names_table == (relationship.rel_type == rel_types::SHARED_STRINGS)
        });
        link_workbook_part(
            plan,
            SHARED_STRINGS_PATH,
            rel_types::SHARED_STRINGS,
            mime_types::SHARED_STRINGS,
        );
        Ok(())
    }

    /// Write the VBA project when the workbook has one and `format` can hold
    /// it. In other formats every VBA part is left out: the project, its
    /// relationships and its signatures.
    fn plan_vba<'a>(&'a self, plan: &mut SavePlan<'a>, format: WorkbookFormat) -> Result<()> {
        let keeps_vba = matches!(
            format,
            WorkbookFormat::Xlsm | WorkbookFormat::Xltm | WorkbookFormat::Xlam
        );
        let mut project_paths = vec![VBA_PATH.to_string()];
        project_paths.extend(
            plan.workbook_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == VBA_PROJECT_REL_TYPE)
                .filter_map(|relationship| internal_target(WORKBOOK_PATH, relationship)),
        );
        if !keeps_vba {
            project_paths.extend(
                plan.content_types
                    .overrides
                    .iter()
                    .filter(|entry| entry.content_type == VBA_PROJECT_CONTENT_TYPE)
                    .map(|entry| entry.part_name.trim_start_matches('/').to_string()),
            );
            for project in &project_paths {
                plan.omit(&relationship_part_path(project));
            }
            let unknown = self.unknown_parts.iter().map(|(path, _)| path.as_str());
            let deferred = self.deferred_parts.remaining_parts().map(|(path, _)| path);
            for path in unknown
                .chain(deferred)
                .filter(|path| is_vba_signature(path))
            {
                plan.omit(path);
            }
        }
        plan.content_types.overrides.retain(|entry| {
            let path = entry.part_name.trim_start_matches('/');
            entry.content_type != VBA_PROJECT_CONTENT_TYPE
                && !project_paths
                    .iter()
                    .any(|project| project.eq_ignore_ascii_case(path))
        });
        plan.workbook_rels
            .relationships
            .retain(|relationship| relationship.rel_type != VBA_PROJECT_REL_TYPE);
        for project in &project_paths {
            plan.omit(project);
        }

        let Some(blob) = self.vba_blob.as_ref().filter(|_| keeps_vba) else {
            plan.content_types
                .defaults
                .retain(|entry| entry.content_type != VBA_PROJECT_CONTENT_TYPE);
            return Ok(());
        };
        plan.add_new(
            VBA_PATH,
            PartOrder::Vba,
            Some(VBA_PROJECT_CONTENT_TYPE),
            PartBody::PackageBytes(blob),
        )?;
        let defaults = &mut plan.content_types.defaults;
        if !defaults.iter().any(|entry| entry.extension == "bin") {
            defaults.push(ContentTypeDefault {
                extension: "bin".to_string(),
                content_type: VBA_PROJECT_CONTENT_TYPE.to_string(),
            });
        }
        push_relationship(
            &mut plan.workbook_rels,
            VBA_PROJECT_REL_TYPE,
            "vbaProject.bin".to_string(),
        );
        Ok(())
    }

    /// Write the theme of the source. A default theme is written only for a
    /// workbook created in memory, or when the source refers to a theme part
    /// that it does not contain.
    fn plan_theme<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        let is_new = self.raw_workbook_xml.is_none();
        let is_referenced = plan.workbook_rels.relationships.iter().any(|relationship| {
            relationship.rel_type == rel_types::THEME
                && internal_target(WORKBOOK_PATH, relationship)
                    .is_some_and(|target| target.eq_ignore_ascii_case(THEME_PATH))
        });
        let bytes = match &self.theme_xml {
            Some(bytes) => bytes.as_slice().into(),
            None if is_new || is_referenced => crate::theme::default_theme_xml().into(),
            None => return Ok(()),
        };
        plan.add_new(
            THEME_PATH,
            PartOrder::Theme,
            None,
            PartBody::XmlBytes(bytes),
        )?;
        if is_new || is_referenced {
            link_workbook_part(plan, THEME_PATH, rel_types::THEME, mime_types::THEME);
        }
        Ok(())
    }

    /// Leave the calculation chain out once a sheet was edited, streamed or
    /// deleted, because it may then list cells that hold no formula. The part
    /// is optional; Excel rebuilds it.
    fn omit_stale_calc_chain(&self, plan: &mut SavePlan<'_>) {
        let sheet_ids = |workbook: &WorkbookXml| -> Vec<u32> {
            let sheets = &workbook.sheets.sheets;
            sheets.iter().map(|sheet| sheet.sheet_id).collect()
        };
        let sheets_changed = self
            .workbook_xml_baseline
            .as_ref()
            .is_some_and(|baseline| sheet_ids(baseline) != sheet_ids(&self.workbook_xml));
        if !sheets_changed
            && self.streamed_sheets.is_empty()
            && !self.sheet_dirty.iter().any(|dirty| *dirty)
        {
            return;
        }
        plan.omit(CALC_CHAIN_PATH);
        let targets: Vec<String> = plan
            .workbook_rels
            .relationships
            .iter()
            .filter(|relationship| relationship.rel_type == rel_types::CALC_CHAIN)
            .filter_map(|relationship| internal_target(WORKBOOK_PATH, relationship))
            .collect();
        for target in targets {
            plan.omit(&target);
        }
    }
}

/// Whether `path` is a signature of the VBA project, such as
/// `xl/vbaProjectSignature.bin` or `xl/vbaProjectSignatureAgile.bin`.
fn is_vba_signature(path: &str) -> bool {
    let path = path.to_ascii_lowercase();
    path.starts_with("xl/vbaprojectsignature") && path.ends_with(".bin")
}

/// Make sure that the planned part `path` in `xl/` has a content type and that
/// the workbook has a relationship of `rel_type` to it. Existing ones are kept.
fn link_workbook_part(plan: &mut SavePlan<'_>, path: &str, rel_type: &str, content_type: &str) {
    let part_name = format!("/{path}");
    let overrides = &mut plan.content_types.overrides;
    if !overrides
        .iter()
        .any(|entry| entry.part_name.eq_ignore_ascii_case(&part_name))
    {
        overrides.push(ContentTypeOverride {
            part_name,
            content_type: content_type.to_string(),
        });
    }
    let linked = plan.workbook_rels.relationships.iter().any(|relationship| {
        relationship.rel_type == rel_type
            && internal_target(WORKBOOK_PATH, relationship)
                .is_some_and(|target| target.eq_ignore_ascii_case(path))
    });
    if !linked {
        let target = relative_relationship_target(WORKBOOK_PATH, path);
        push_relationship(&mut plan.workbook_rels, rel_type, target);
    }
}

fn serialize_workbook_with_slicer_extensions(
    workbook: &WorkbookXml,
    raw_workbook: Option<&[u8]>,
    slicer_cache_rids: &[(&str, Option<bool>)],
) -> Result<String> {
    let mut body =
        quick_xml::se::to_string(workbook).map_err(|error| Error::XmlParse(error.to_string()))?;
    let raw_layout = raw_workbook
        .and_then(|bytes| std::str::from_utf8(bytes).ok())
        .and_then(|raw| find_extension_list(raw).map(|layout| (raw, layout)));
    let table_listed = raw_layout
        .as_ref()
        .map(|(raw, layout)| extension_relationship_ids(raw, layout, TABLE_SLICER_CACHES_EXT_URI))
        .unwrap_or_default();
    let (table_rids, pivot_rids) = partition_slicer_rids(slicer_cache_rids, &table_listed);
    let entries = raw_layout
        .map(|(raw, layout)| {
            retained_extensions(
                raw,
                &layout,
                &[PIVOT_SLICER_CACHES_EXT_URI, TABLE_SLICER_CACHES_EXT_URI],
            )
        })
        .unwrap_or_default();
    let caches = |rids: &[&str]| {
        rids.iter()
            .map(|rid| {
                format!(
                    "<x14:slicerCache r:id=\"{}\" xmlns:r=\"{}\"/>",
                    quick_xml::escape::escape(*rid),
                    sheetkit_xml::namespaces::RELATIONSHIPS,
                )
            })
            .collect::<String>()
    };
    let x14 = sheetkit_xml::namespaces::SLICER_2009;
    let x15 = sheetkit_xml::namespaces::SLICER_2010;
    let mut slicer_entries = String::new();
    if !pivot_rids.is_empty() {
        slicer_entries.push_str(&format!(
            "<ext uri=\"{{{PIVOT_SLICER_CACHES_EXT_URI}}}\"><x14:slicerCaches xmlns:x14=\"{x14}\">{}</x14:slicerCaches></ext>",
            caches(&pivot_rids)
        ));
    }
    if !table_rids.is_empty() {
        slicer_entries.push_str(&format!(
            "<ext uri=\"{{{TABLE_SLICER_CACHES_EXT_URI}}}\" xmlns:x15=\"{x15}\"><x15:slicerCaches xmlns:x14=\"{x14}\">{}</x15:slicerCaches></ext>",
            caches(&table_rids)
        ));
    }
    let closing = "</workbook>";
    let position = body
        .rfind(closing)
        .ok_or_else(|| Error::XmlParse("workbook closing tag missing".to_string()))?;
    body.insert_str(
        position,
        &format!("<extLst>{entries}{slicer_entries}</extLst>"),
    );
    Ok(format!("{XML_DECLARATION}\n{body}"))
}
