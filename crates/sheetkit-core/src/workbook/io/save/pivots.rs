//! Pivot tables, pivot caches, slicers and slicer caches.

use super::plan::{PartBody, PartOrder, SavePlan, XmlModel};
use super::*;

impl Workbook {
    /// Plan the parsed pivot and slicer parts. Their relationships and content
    /// types are maintained when the parts are edited.
    pub(super) fn plan_pivots<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        let mut add = |path: &str, body| plan.add_new(path, PartOrder::Pivots, None, body);
        for (path, table) in &self.pivot_tables {
            add(path, PartBody::Xml(XmlModel::PivotTable(table)))?;
        }
        for (path, definition) in &self.pivot_cache_defs {
            let model = XmlModel::PivotCacheDefinition(definition);
            add(path, PartBody::Xml(model))?;
        }
        for (path, records) in &self.pivot_cache_records {
            let definition = self.definition_of_records(path);
            add(
                path,
                PartBody::PivotCacheRecords {
                    records,
                    definition,
                },
            )?;
        }
        for (path, slicers) in &self.slicer_defs {
            add(path, PartBody::Xml(XmlModel::Slicers(slicers)))?;
        }
        for (path, cache) in &self.slicer_caches {
            let xml = format!(
                "{XML_DECLARATION}\n{}",
                sheetkit_xml::slicer::serialize_slicer_cache(cache),
            );
            add(path, PartBody::GeneratedXml(xml))?;
        }
        Ok(())
    }

    /// The cache definition whose relationships name the records at `path`.
    fn definition_of_records(
        &self,
        path: &str,
    ) -> Option<&sheetkit_xml::pivot_cache::PivotCacheDefinition> {
        self.pivot_cache_defs
            .iter()
            .find_map(|(definition_path, definition)| {
                let rels_path = relationship_part_path(definition_path);
                let bytes = self
                    .raw_graph_parts
                    .get(&rels_path)
                    .map(Vec::as_slice)
                    .or_else(|| {
                        self.unknown_parts
                            .iter()
                            .find(|(unknown_path, _)| unknown_path == &rels_path)
                            .map(|(_, bytes)| bytes.as_slice())
                    })?;
                let relationships = xml_from_reader::<_, Relationships>(bytes).ok()?;
                relationships
                    .relationships
                    .iter()
                    .any(|relationship| {
                        relationship.rel_type == rel_types::PIVOT_CACHE_RECORDS
                            && resolve_relationship_target(definition_path, &relationship.target)
                                == path
                    })
                    .then_some(definition)
            })
    }
}
