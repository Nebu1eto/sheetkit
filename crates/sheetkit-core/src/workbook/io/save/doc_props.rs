//! Document properties and their package relationships.

use super::plan::{internal_target, push_relationship, PartBody, PartOrder, SavePlan, XmlModel};
use super::*;

const CORE_PATH: &str = "docProps/core.xml";
const APP_PATH: &str = "docProps/app.xml";
const CUSTOM_PATH: &str = "docProps/custom.xml";

/// Path, relationship type and content type of each document-property part.
const DOC_PROPS: [(&str, &str, &str); 3] = [
    (
        CORE_PATH,
        rel_types::CORE_PROPERTIES,
        mime_types::CORE_PROPERTIES,
    ),
    (
        APP_PATH,
        rel_types::EXTENDED_PROPERTIES,
        mime_types::EXTENDED_PROPERTIES,
    ),
    (
        CUSTOM_PATH,
        rel_types::CUSTOM_PROPERTIES,
        mime_types::CUSTOM_PROPERTIES,
    ),
];

impl Workbook {
    /// Plan the loaded document-property parts, from their original bytes
    /// while they are unchanged.
    pub(super) fn plan_doc_props<'a>(&'a self, plan: &mut SavePlan<'a>) -> Result<()> {
        let models = [
            (
                CORE_PATH,
                self.core_properties.as_ref().map(|properties| {
                    let xml = sheetkit_xml::doc_props::serialize_core_properties(properties);
                    PartBody::GeneratedXml(xml)
                }),
            ),
            (
                APP_PATH,
                self.app_properties
                    .as_ref()
                    .map(|properties| PartBody::Xml(XmlModel::AppProperties(properties))),
            ),
            (
                CUSTOM_PATH,
                self.custom_properties.as_ref().map(|properties| {
                    let xml = sheetkit_xml::doc_props::serialize_custom_properties(properties);
                    PartBody::GeneratedXml(xml)
                }),
            ),
        ];
        for (path, model) in models {
            let source = self
                .clean_raw_doc_prop(path)
                .map(|bytes| PartBody::XmlBytes(bytes.into()));
            if let Some(body) = source.or(model) {
                plan.add_new(path, PartOrder::DocProps, None, body)?;
            }
        }
        Ok(())
    }

    /// Give every planned document-property part a content type and a package
    /// relationship, and drop the relationships whose part is not written.
    ///
    /// A package has at most one part of each kind. When the source keeps its
    /// properties under another name and the caller set new ones, the existing
    /// relationship moves to the new part.
    pub(super) fn link_doc_props(&self, plan: &mut SavePlan<'_>) {
        for (path, rel_type, content_type) in DOC_PROPS {
            let mut relationships = std::mem::take(&mut plan.package_rels.relationships);
            relationships.retain(|relationship| {
                relationship.rel_type != rel_type
                    || internal_target("", relationship).is_none_or(|target| !plan.lacks(&target))
            });
            plan.package_rels.relationships = relationships;
            if !plan.claims(path) {
                continue;
            }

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

            let relationships = &mut plan.package_rels.relationships;
            let linked = relationships.iter().any(|relationship| {
                internal_target("", relationship)
                    .is_some_and(|target| target.eq_ignore_ascii_case(path))
            });
            if linked {
                continue;
            }
            match relationships
                .iter_mut()
                .find(|relationship| relationship.rel_type == rel_type)
            {
                Some(other) if self.dirty_doc_props.contains(path) => {
                    other.target = path.to_string();
                    other.target_mode = None;
                }
                Some(_) => {}
                None => {
                    push_relationship(&mut plan.package_rels, rel_type, path.to_string());
                }
            }
        }
    }
}
