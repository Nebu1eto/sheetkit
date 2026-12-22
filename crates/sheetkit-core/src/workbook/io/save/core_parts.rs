//! Workbook, styles, shared strings, theme, calculation chain and VBA parts.

use std::borrow::Cow;

use super::plan::{internal_target, push_relationship, PartBody, PartOrder, SavePlan, XmlModel};
use super::worksheet_emit::{
    partition_slicer_rids, TableSlicerIndex, PIVOT_SLICER_CACHES_EXT_URI,
    TABLE_SLICER_CACHES_EXT_URI,
};
use super::*;
use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};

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

        let styles = source_or_model(
            self.stylesheet.unchanged_source(),
            XmlModel::Styles(&self.stylesheet),
        );
        plan.add_new(STYLES_PATH, PartOrder::Styles, None, styles)?;
        link_workbook_part(plan, STYLES_PATH, rel_types::STYLES, mime_types::STYLES);

        self.plan_shared_strings(plan)?;
        self.plan_vba(plan, format)?;
        self.plan_theme(plan)?;
        self.omit_stale_calc_chain(plan);
        Ok(())
    }

    /// The original workbook XML while the model is unchanged and lists the
    /// current slicer caches, otherwise the serialized model with the slicer
    /// caches that its relationships name.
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
        let workbook = list_slicer_caches(&self.workbook_xml, &slicer_cache_rids);
        if let (Some(raw), Some(baseline)) = (&self.raw_workbook_xml, &self.workbook_xml_baseline) {
            if *workbook == *baseline {
                return Ok(PartBody::XmlBytes(raw.into()));
            }
        }
        Ok(match workbook {
            Cow::Borrowed(model) => PartBody::Xml(XmlModel::Workbook(model)),
            Cow::Owned(model) => PartBody::GeneratedXml(serialize_xml(&model)?),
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

    /// Copy the shared string part of the source package to `zip` when no item
    /// was added since it was loaded. Items are only ever appended, so every
    /// index in the worksheets then still names the item it was written for.
    ///
    /// The size and checksum of the source part are verified under `limit`
    /// before anything is written. Returns `false`, with `zip` unchanged, when
    /// the table has to be serialized: it was changed or built in memory, or
    /// the package has no such part, holds it under another letter case, or
    /// fails the verification. As for unchanged worksheets, a source file that
    /// changes during the copy itself is an error.
    pub(super) fn copy_unchanged_shared_strings<W: std::io::Write + std::io::Seek>(
        &self,
        zip: &mut zip::ZipWriter<W>,
        path: &str,
        limit: u64,
    ) -> Result<bool> {
        let Some(source) = &self.package_source else {
            return Ok(false);
        };
        if !self.sst_runtime.is_as_loaded() || source.worksheet_save_metrics(path, limit).is_err() {
            return Ok(false);
        }
        source.raw_copy_part(path, zip)?;
        Ok(true)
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

/// The text a part was read from when its model is unchanged, otherwise the
/// model to serialize.
pub(super) fn source_or_model<'a>(source: Option<&'a str>, model: XmlModel<'a>) -> PartBody<'a> {
    match source {
        Some(xml) => PartBody::XmlBytes(xml.as_bytes().into()),
        None => PartBody::Xml(model),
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

/// The workbook model with its slicer cache extensions naming exactly the
/// relationships in `slicer_cache_rids`, each with its backing (see
/// [`partition_slicer_rids`]). Borrows the model when it already does.
fn list_slicer_caches<'a>(
    workbook: &'a WorkbookXml,
    slicer_cache_rids: &[(&str, Option<bool>)],
) -> Cow<'a, WorkbookXml> {
    let extensions = |uri: &'static str| {
        let children = workbook.ext_lst().map(|list| list.children.as_slice());
        let children = children.unwrap_or_default().iter();
        children.filter_map(move |child| extension_with_uri(child, uri))
    };
    let table_listed = extensions(TABLE_SLICER_CACHES_EXT_URI)
        .next()
        .map(relationship_ids)
        .unwrap_or_default();
    let (table_rids, pivot_rids) = partition_slicer_rids(slicer_cache_rids, &table_listed);

    let lists = [
        (PIVOT_SLICER_CACHES_EXT_URI, "x14", pivot_rids),
        (TABLE_SLICER_CACHES_EXT_URI, "x15", table_rids),
    ];
    let mut result = Cow::Borrowed(workbook);
    for (uri, prefix, rids) in lists {
        let mut current = extensions(uri);
        let is_current = match (current.next(), current.next()) {
            (None, _) => rids.is_empty(),
            (Some(extension), None) => {
                let wanted: HashSet<String> = rids.iter().map(|rid| rid.to_string()).collect();
                !rids.is_empty() && relationship_ids(extension) == wanted
            }
            _ => false,
        };
        if is_current {
            continue;
        }

        let ext_lst = &mut result.to_mut().ext_lst;
        let list = ext_lst.get_or_insert_with(|| fragment("extLst", &[], Vec::new()));
        // The new extension takes the place of the first one it replaces.
        let is_old = |child: &XmlFragmentChild| extension_with_uri(child, uri).is_some();
        let position = list.children.iter().position(is_old);
        list.children.retain(|child| !is_old(child));
        if !rids.is_empty() {
            let extension = slicer_caches_extension(uri, prefix, &rids);
            let position = position.unwrap_or(list.children.len());
            list.children
                .insert(position, XmlFragmentChild::Element(extension));
        }
        if list.children.is_empty() {
            *ext_lst = None;
        }
    }
    result
}

/// `child` when it is an `ext` whose `uri` contains `uri` in any letter case.
fn extension_with_uri<'a>(child: &'a XmlFragmentChild, uri: &str) -> Option<&'a XmlFragment> {
    let XmlFragmentChild::Element(element) = child else {
        return None;
    };
    let has_uri = |value: &str| {
        let (value, uri) = (value.as_bytes(), uri.as_bytes());
        value
            .windows(uri.len())
            .any(|window| window.eq_ignore_ascii_case(uri))
    };
    (element.local_name() == "ext" && element.attr("uri").is_some_and(has_uri)).then_some(element)
}

/// The values of all prefixed `id` attributes, such as `r:id`, below `extension`.
fn relationship_ids(extension: &XmlFragment) -> HashSet<String> {
    let mut ids = HashSet::new();
    let mut open = vec![extension];
    while let Some(element) = open.pop() {
        for (name, value) in &element.attributes {
            if name.ends_with(":id") {
                ids.insert(value.clone());
            }
        }
        open.extend(element.children.iter().filter_map(|child| match child {
            XmlFragmentChild::Element(element) => Some(element),
            XmlFragmentChild::Text(_) => None,
        }));
    }
    ids
}

/// The `ext` that lists the slicer caches `rids` in a `slicerCaches` element
/// with this namespace prefix.
fn slicer_caches_extension(uri: &str, prefix: &str, rids: &[&str]) -> XmlFragment {
    let caches = rids
        .iter()
        .map(|rid| fragment("x14:slicerCache", &[("r:id", rid)], Vec::new()))
        .map(XmlFragmentChild::Element)
        .collect();
    let list = fragment(&format!("{prefix}:slicerCaches"), &[], caches);
    let braced_uri = format!("{{{uri}}}");
    let mut attributes = vec![
        ("uri", braced_uri.as_str()),
        ("xmlns:x14", sheetkit_xml::namespaces::SLICER_2009),
        ("xmlns:r", sheetkit_xml::namespaces::RELATIONSHIPS),
    ];
    if prefix == "x15" {
        attributes.push(("xmlns:x15", sheetkit_xml::namespaces::SLICER_2010));
    }
    fragment("ext", &attributes, vec![XmlFragmentChild::Element(list)])
}

/// An element with these attributes and children.
fn fragment(
    name: &str,
    attributes: &[(&str, &str)],
    children: Vec<XmlFragmentChild>,
) -> XmlFragment {
    XmlFragment {
        name: name.to_string(),
        attributes: attributes
            .iter()
            .map(|(name, value)| (name.to_string(), value.to_string()))
            .collect(),
        children,
    }
}
