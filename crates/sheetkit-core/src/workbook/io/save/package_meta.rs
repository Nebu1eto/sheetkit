//! `[Content_Types].xml` and the package and workbook relationships.

use std::borrow::Cow;

use super::plan::{internal_target, PartBody, PartOrder, SavePlan, XmlModel};
use super::*;

const PACKAGE_RELS_PATH: &str = "_rels/.rels";
const WORKBOOK_RELS_PATH: &str = "xl/_rels/workbook.xml.rels";

impl Workbook {
    /// Plan the parts that describe the package. Runs after every other
    /// family, so that they describe exactly the parts this save writes.
    pub(super) fn plan_package_meta(&self, plan: &mut SavePlan<'_>) -> Result<()> {
        let mut workbook_rels = std::mem::replace(&mut plan.workbook_rels, default_relationships());
        workbook_rels.relationships.retain(|relationship| {
            internal_target("xl/workbook.xml", relationship)
                .is_none_or(|target| !plan.is_omitted(&target) || plan.claims(&target))
        });
        self.link_doc_props(plan);
        let package_rels = std::mem::replace(&mut plan.package_rels, default_relationships());
        for (path, order, relationships) in [
            (PACKAGE_RELS_PATH, PartOrder::PackageRels, package_rels),
            (WORKBOOK_RELS_PATH, PartOrder::WorkbookRels, workbook_rels),
        ] {
            let model = XmlModel::Relationships(Cow::Owned(relationships));
            plan.add_new(path, order, None, PartBody::Xml(model))?;
        }

        let path = plan.claim("[Content_Types].xml")?;
        let mut content_types = std::mem::take(&mut plan.content_types);
        content_types
            .overrides
            .retain(|entry| !plan.lacks(entry.part_name.trim_start_matches('/')));
        drop_conflicting_content_types(&mut content_types, |path| plan.writes_exactly(path));
        let model = XmlModel::ContentTypes(content_types);
        plan.add(path, PartOrder::ContentTypes, None, PartBody::Xml(model));
        Ok(())
    }
}

/// Register `content_type` for a part that SheetKit writes. Every other
/// Override whose part name matches `part_name` under ASCII case folding is
/// removed, so an entry read from the file can neither decide nor duplicate
/// the type of the part. An existing exact entry keeps its position.
pub(super) fn register_owned_override(
    content_types: &mut ContentTypes,
    part_name: &str,
    content_type: &str,
) {
    let mut present = false;
    content_types.overrides.retain(|entry| {
        if !entry.part_name.eq_ignore_ascii_case(part_name) {
            return true;
        }
        let keep = !present && entry.part_name == part_name && entry.content_type == content_type;
        present |= keep;
        keep
    });
    if !present {
        content_types.overrides.push(ContentTypeOverride {
            part_name: part_name.to_string(),
            content_type: content_type.to_string(),
        });
    }
}

/// Keep one content-type entry per part name and per extension, compared
/// ASCII case-insensitively as OPC requires; duplicates are forbidden.
///
/// In each group of Overrides the last entry whose part name is exactly a
/// part written by this save (`is_written`) wins, otherwise the last entry.
/// SheetKit appends its own registrations after the entries read from the
/// file, so the type of a part SheetKit adds is not decided by a template
/// entry. In each group of Defaults the last entry wins. Input without
/// duplicates is left unchanged.
fn drop_conflicting_content_types(
    content_types: &mut ContentTypes,
    is_written: impl Fn(&str) -> bool,
) {
    let override_keys: Vec<String> = content_types
        .overrides
        .iter()
        .map(|entry| entry.part_name.trim_start_matches('/').to_ascii_lowercase())
        .collect();
    let mut winners: HashMap<&str, (usize, bool)> = HashMap::with_capacity(override_keys.len());
    for (index, (entry, key)) in content_types
        .overrides
        .iter()
        .zip(&override_keys)
        .enumerate()
    {
        let written = is_written(entry.part_name.trim_start_matches('/'));
        let winner = winners.entry(key).or_insert((index, written));
        if written || !winner.1 {
            *winner = (index, written);
        }
    }
    if winners.len() != override_keys.len() {
        let mut keep = override_keys
            .iter()
            .enumerate()
            .map(|(index, key)| winners[key.as_str()].0 == index);
        content_types
            .overrides
            .retain(|_| keep.next().unwrap_or(true));
    }

    let default_keys: Vec<String> = content_types
        .defaults
        .iter()
        .map(|entry| entry.extension.to_ascii_lowercase())
        .collect();
    let mut last: HashMap<&str, usize> = HashMap::with_capacity(default_keys.len());
    for (index, key) in default_keys.iter().enumerate() {
        last.insert(key, index);
    }
    if last.len() != default_keys.len() {
        let mut keep = default_keys
            .iter()
            .enumerate()
            .map(|(index, key)| last[key.as_str()] == index);
        content_types
            .defaults
            .retain(|_| keep.next().unwrap_or(true));
    }
}
