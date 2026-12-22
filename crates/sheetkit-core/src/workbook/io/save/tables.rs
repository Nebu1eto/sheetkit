//! Table parts and their worksheet links.

use super::plan::{push_relationship, PartBody, PartOrder, SavePlan, XmlModel};
use super::*;

impl Workbook {
    /// Plan the table parts and rebuild their relationships.
    ///
    /// While every table is still deferred, the source relationships and
    /// `tableParts` elements stay as they are and nothing is planned here.
    pub(super) fn plan_tables<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        let deferred_unchanged = self.deferred_parts.has_any()
            && !self
                .deferred_parts
                .is_dirty(crate::workbook::aux::AuxCategory::Tables)
            && self.tables.is_empty();
        if deferred_unchanged {
            return Ok(());
        }

        for relationships in plan.worksheet_rels.values_mut() {
            relationships
                .relationships
                .retain(|relationship| relationship.rel_type != rel_types::TABLE);
        }
        let mut table_parts = vec![Vec::new(); self.worksheets.len()];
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
            let target = relative_relationship_target(&self.sheet_part_path(*sheet_index), path);
            let id = push_relationship(plan.sheet_rels_mut(*sheet_index), rel_types::TABLE, target);
            if let Some(ids) = table_parts.get_mut(*sheet_index) {
                ids.push(id);
            }
        }
        for (links, ids) in plan.sheet_links.iter_mut().zip(table_parts) {
            links.table_parts = Some(ids);
        }
        Ok(())
    }
}
