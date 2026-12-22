//! Core, application and custom document properties.

use super::*;

impl Workbook {
    /// Set the core document properties (title, author, etc.).
    pub fn set_doc_props(&mut self, props: crate::doc_props::DocProperties) {
        self.hydrate_doc_props();
        self.core_properties = Some(props.to_core_properties());
        self.mark_doc_prop_dirty("docProps/core.xml");
        self.ensure_doc_props_content_types();
    }

    /// Get the core document properties.
    pub fn get_doc_props(&self) -> crate::doc_props::DocProperties {
        use crate::workbook::aux::AuxCategory;

        if let Some(props) = self.core_properties.as_ref() {
            return crate::doc_props::DocProperties::from(props);
        }

        self.deferred_parts
            .get_path(AuxCategory::DocProperties, "docProps/core.xml")
            .and_then(|bytes| std::str::from_utf8(bytes).ok())
            .and_then(|xml| sheetkit_xml::doc_props::deserialize_core_properties(xml).ok())
            .as_ref()
            .map(crate::doc_props::DocProperties::from)
            .unwrap_or_default()
    }

    /// Set the application properties (company, app version, etc.).
    pub fn set_app_props(&mut self, props: crate::doc_props::AppProperties) {
        self.hydrate_doc_props();
        self.app_properties = Some(props.to_extended_properties());
        self.mark_doc_prop_dirty("docProps/app.xml");
        self.ensure_doc_props_content_types();
    }

    /// Get the application properties.
    pub fn get_app_props(&self) -> crate::doc_props::AppProperties {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        if let Some(props) = self.app_properties.as_ref() {
            return crate::doc_props::AppProperties::from(props);
        }

        self.deferred_parts
            .get_path(AuxCategory::DocProperties, "docProps/app.xml")
            .and_then(|bytes| {
                crate::workbook::aux::parse_aux_xml::<sheetkit_xml::doc_props::ExtendedProperties>(
                    "docProps/app.xml",
                    bytes,
                )
                .ok()
            })
            .as_ref()
            .map(crate::doc_props::AppProperties::from)
            .unwrap_or_default()
    }

    /// Set a custom property by name. If a property with the same name already
    /// exists, its value is replaced.
    ///
    /// A new property gets the lowest unused pid (>= 2). In the unreachable
    /// case that every pid is taken, the workbook is left unchanged.
    pub fn set_custom_property(
        &mut self,
        name: &str,
        value: crate::doc_props::CustomPropertyValue,
    ) {
        self.hydrate_doc_props();
        let props = self
            .custom_properties
            .get_or_insert_with(sheetkit_xml::doc_props::CustomProperties::default);
        // Exhaustion needs more than four billion properties; the signature
        // has no error channel, so skip the write rather than panic.
        if crate::doc_props::set_custom_property(props, name, value).is_err() {
            return;
        }
        self.mark_doc_prop_dirty("docProps/custom.xml");
        self.ensure_custom_props_content_types();
    }

    /// Get a custom property value by name, or `None` if it does not exist.
    pub fn get_custom_property(&self, name: &str) -> Option<crate::doc_props::CustomPropertyValue> {
        use crate::workbook::aux::AuxCategory;

        if let Some(props) = self.custom_properties.as_ref() {
            return crate::doc_props::find_custom_property(props, name);
        }

        self.deferred_parts
            .get_path(AuxCategory::DocProperties, "docProps/custom.xml")
            .and_then(|bytes| std::str::from_utf8(bytes).ok())
            .and_then(|xml| sheetkit_xml::doc_props::deserialize_custom_properties(xml).ok())
            .as_ref()
            .and_then(|props| crate::doc_props::find_custom_property(props, name))
    }

    /// Remove a custom property by name. Returns `true` if a property was
    /// found and removed.
    pub fn delete_custom_property(&mut self, name: &str) -> bool {
        self.hydrate_doc_props();
        if let Some(ref mut props) = self.custom_properties {
            let deleted = crate::doc_props::delete_custom_property(props, name);
            if deleted {
                self.mark_doc_prop_dirty("docProps/custom.xml");
            }
            deleted
        } else {
            false
        }
    }

    /// Ensure content types contains entries for core and extended properties.
    fn ensure_doc_props_content_types(&mut self) {
        let core_part = "/docProps/core.xml";
        let app_part = "/docProps/app.xml";

        let has_core = self
            .content_types
            .overrides
            .iter()
            .any(|o| o.part_name == core_part);
        if !has_core {
            self.content_types.overrides.push(ContentTypeOverride {
                part_name: core_part.to_string(),
                content_type: mime_types::CORE_PROPERTIES.to_string(),
            });
        }

        let has_app = self
            .content_types
            .overrides
            .iter()
            .any(|o| o.part_name == app_part);
        if !has_app {
            self.content_types.overrides.push(ContentTypeOverride {
                part_name: app_part.to_string(),
                content_type: mime_types::EXTENDED_PROPERTIES.to_string(),
            });
        }
    }

    /// Ensure content types and package rels contain entries for custom properties.
    fn ensure_custom_props_content_types(&mut self) {
        self.ensure_doc_props_content_types();

        let custom_part = "/docProps/custom.xml";
        let has_custom = self
            .content_types
            .overrides
            .iter()
            .any(|o| o.part_name == custom_part);
        if !has_custom {
            self.content_types.overrides.push(ContentTypeOverride {
                part_name: custom_part.to_string(),
                content_type: mime_types::CUSTOM_PROPERTIES.to_string(),
            });
        }

        let has_custom_rel = self
            .package_rels
            .relationships
            .iter()
            .any(|r| r.rel_type == rel_types::CUSTOM_PROPERTIES);
        if !has_custom_rel {
            let rid = crate::sheet::next_rid(&self.package_rels.relationships);
            self.package_rels.relationships.push(Relationship {
                id: rid,
                rel_type: rel_types::CUSTOM_PROPERTIES.to_string(),
                target: "docProps/custom.xml".to_string(),
                target_mode: None,
            });
        }
    }
}
