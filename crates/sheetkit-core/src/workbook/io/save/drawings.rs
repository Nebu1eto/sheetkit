//! Drawings, their relationships, charts and images.

use std::borrow::Cow;

use super::plan::{PartBody, PartOrder, SavePlan, XmlModel};
use super::*;

impl Workbook {
    /// Plan the drawing graph. Drawings are written from their text; another
    /// part whose owner was not edited is written from its original bytes.
    pub(super) fn plan_drawings<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        for (path, drawing) in &self.drawings {
            let body = PartBody::XmlBytes(drawing.as_bytes().into());
            plan.add_new(path.as_str(), PartOrder::Drawings, None, body)?;
        }
        let mut models: Vec<(Cow<'a, str>, XmlModel<'a>)> = Vec::new();
        for (path, chart) in &self.charts {
            models.push((path.into(), XmlModel::Chart(chart)));
        }
        for (index, relationships) in &self.drawing_rels {
            if let Some((path, _)) = self.drawings.get(*index) {
                models.push((
                    relationship_part_path(path).into(),
                    XmlModel::Relationships(Cow::Borrowed(relationships)),
                ));
            }
        }
        let mut graph_paths: HashSet<Cow<'a, str>> = HashSet::with_capacity(models.len());
        for (path, model) in models {
            let body = match self.clean_raw_graph_part(&path) {
                Some(bytes) => PartBody::XmlBytes(bytes.into()),
                None => PartBody::Xml(model),
            };
            plan.add_new(path.as_ref(), PartOrder::Drawings, None, body)?;
            graph_paths.insert(path);
        }

        // Charts and relationship parts that have no typed model.
        for (path, bytes) in &self.raw_charts {
            if graph_paths.insert(path.into()) {
                let bytes = self.clean_raw_graph_part(path).unwrap_or(bytes);
                let body = PartBody::XmlBytes(bytes.into());
                plan.add_new(path.as_str(), PartOrder::Drawings, None, body)?;
            }
        }
        for (path, bytes) in &self.raw_graph_parts {
            if !self.dirty_graph_parts.contains(path) && graph_paths.insert(path.into()) {
                let body = PartBody::XmlBytes(bytes.into());
                plan.add_new(path.as_str(), PartOrder::Drawings, None, body)?;
            }
        }

        for (path, bytes) in &self.images {
            let body = PartBody::PackageBytes(bytes);
            plan.add_new(path.as_str(), PartOrder::Drawings, None, body)?;
        }
        Ok(())
    }
}
