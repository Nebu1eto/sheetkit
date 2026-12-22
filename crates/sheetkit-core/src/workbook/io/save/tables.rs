//! Table parts and their worksheet links.

use super::plan::{internal_target, push_relationship, PartBody, PartOrder, SavePlan, XmlModel};
use super::*;

impl Workbook {
    /// Plan the table parts and synchronize their relationships.
    ///
    /// A relationship to a table that is written, or that is copied from the
    /// source because it could not be parsed, keeps its ID, so that the
    /// worksheet can stay as it is. While every table is still deferred,
    /// nothing is planned here.
    pub(super) fn plan_tables<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        let deferred_unchanged = self.deferred_parts.has_any()
            && !self
                .deferred_parts
                .is_dirty(crate::workbook::aux::AuxCategory::Tables)
            && self.tables.is_empty();
        if deferred_unchanged {
            return Ok(());
        }

        let mut written = vec![HashSet::new(); self.worksheets.len()];
        for (path, table, sheet_index) in &self.tables {
            let body = match table.unchanged_source() {
                Some(source) => PartBody::XmlBytes(source.as_bytes().into()),
                None => PartBody::Xml(XmlModel::Table(table)),
            };
            plan.add_new(
                path.as_str(),
                PartOrder::Tables,
                Some(mime_types::TABLE),
                body,
            )?;
            if let Some(paths) = written.get_mut(*sheet_index) {
                paths.insert(path.as_str());
            }
        }

        let preserved = self.preserved_part_paths();
        let mut is_changed = vec![false; self.worksheets.len()];
        let mut linked: HashSet<String> = HashSet::new();
        for (index, relationships) in &mut plan.worksheet_rels {
            let sheet_path = self.sheet_part_path(*index);
            let before = relationships.relationships.len();
            relationships.relationships.retain(|relationship| {
                if relationship.rel_type != rel_types::TABLE {
                    return true;
                }
                let Some(target) = internal_target(&sheet_path, relationship) else {
                    return false;
                };
                let is_written = written
                    .get(*index)
                    .is_some_and(|paths| paths.contains(target.as_str()));
                let is_kept = is_written || preserved.contains(&target.to_ascii_lowercase());
                if is_kept {
                    linked.insert(target);
                }
                is_kept
            });
            if let Some(is_changed) = is_changed.get_mut(*index) {
                *is_changed = relationships.relationships.len() != before;
            }
        }
        for (path, _, sheet_index) in &self.tables {
            if linked.contains(path) {
                continue;
            }
            let target = relative_relationship_target(&self.sheet_part_path(*sheet_index), path);
            push_relationship(plan.sheet_rels_mut(*sheet_index), rel_types::TABLE, target);
            if let Some(is_changed) = is_changed.get_mut(*sheet_index) {
                *is_changed = true;
            }
        }

        for (index, is_changed) in is_changed.into_iter().enumerate() {
            if !is_changed && !self.sheet_dirty.get(index).copied().unwrap_or(true) {
                continue;
            }
            let ids = plan
                .worksheet_rels
                .get(&index)
                .into_iter()
                .flat_map(|relationships| &relationships.relationships)
                .filter(|relationship| relationship.rel_type == rel_types::TABLE)
                .map(|relationship| relationship.id.clone())
                .collect();
            plan.sheet_links[index].table_parts = Some(ids);
        }
        Ok(())
    }
}
