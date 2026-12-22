//! Core, application and custom document properties.

use super::*;

const CORE_PART: &str = "docProps/core.xml";
const APP_PART: &str = "docProps/app.xml";
const CUSTOM_PART: &str = "docProps/custom.xml";

/// Relationship types that name a core properties part.
const CORE_LINKS: &[&str] = &[rel_types::CORE_PROPERTIES];
/// Relationship types that name an application properties part, Transitional
/// and Strict.
const APP_LINKS: &[&str] = &[
    rel_types::EXTENDED_PROPERTIES,
    "http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties",
];
/// Relationship types that name a custom properties part, Transitional and
/// Strict.
const CUSTOM_LINKS: &[&str] = &[
    rel_types::CUSTOM_PROPERTIES,
    "http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties",
];

impl Workbook {
    /// Set the core document properties (title, author, etc.).
    ///
    /// Replaces every property that [`DocProperties`](crate::doc_props::DocProperties)
    /// has; the others of an opened file, such as the time of the last print,
    /// stay. They are saved in `docProps/core.xml`; a core properties part that
    /// the opened package keeps elsewhere is removed.
    pub fn set_doc_props(&mut self, props: crate::doc_props::DocProperties) {
        self.hydrate_doc_props();
        let previous = match self.core_properties.take() {
            Some(previous) => Some(previous),
            None => self.relocated_core_properties(),
        };
        self.core_properties = Some(sheetkit_xml::doc_props::CoreProperties {
            other: previous.map_or_else(Vec::new, |previous| previous.other),
            ..props.to_core_properties()
        });
        self.mark_doc_prop_dirty(CORE_PART);
        self.remove_relocated_part(CORE_LINKS, CORE_PART);
        self.register_doc_prop_part(
            CORE_PART,
            mime_types::CORE_PROPERTIES,
            rel_types::CORE_PROPERTIES,
        );
    }

    /// Get the core document properties.
    pub fn get_doc_props(&self) -> crate::doc_props::DocProperties {
        use crate::workbook::aux::AuxCategory;

        if let Some(props) = self.core_properties.as_ref() {
            return crate::doc_props::DocProperties::from(props);
        }

        self.deferred_parts
            .get_path(AuxCategory::DocProperties, CORE_PART)
            .and_then(read_core_properties)
            .or_else(|| self.relocated_core_properties())
            .as_ref()
            .map(crate::doc_props::DocProperties::from)
            .unwrap_or_default()
    }

    /// The core properties that the opened package keeps at another path than
    /// `docProps/core.xml`, or `None` when there are none or they are unreadable.
    fn relocated_core_properties(&self) -> Option<sheetkit_xml::doc_props::CoreProperties> {
        let (_, bytes) = self.relocated_part(CORE_LINKS, CORE_PART)?;
        read_core_properties(bytes)
    }

    /// Set the application properties (company, app version, etc.).
    ///
    /// Replaces every property that [`AppProperties`](crate::doc_props::AppProperties)
    /// has; the others of an opened file, such as the hyperlink base, stay as
    /// they were read. That includes the lists of sheet and range names
    /// (`HeadingPairs`, `TitlesOfParts`), which SheetKit never updates. They are
    /// saved in `docProps/app.xml`; an application properties part that the
    /// opened package keeps elsewhere is removed.
    pub fn set_app_props(&mut self, props: crate::doc_props::AppProperties) {
        self.hydrate_doc_props();
        let previous = self.kept_app_properties();
        self.app_properties = Some(sheetkit_xml::doc_props::ExtendedProperties {
            scale_crop: previous.scale_crop,
            links_up_to_date: previous.links_up_to_date,
            shared_doc: previous.shared_doc,
            hyperlinks_changed: previous.hyperlinks_changed,
            other: previous.other,
            ..props.to_extended_properties()
        });
        self.mark_doc_prop_dirty(APP_PART);
        self.remove_relocated_part(APP_LINKS, APP_PART);
        self.register_doc_prop_part(
            APP_PART,
            mime_types::EXTENDED_PROPERTIES,
            rel_types::EXTENDED_PROPERTIES,
        );
    }

    /// The current application properties with the elements that have no type;
    /// empty when there are none or they are unreadable.
    fn kept_app_properties(&mut self) -> sheetkit_xml::doc_props::ExtendedProperties {
        let _scope = self.aux_parse_scope();
        // The loaded model of an unchanged part lacks the untyped elements.
        let source = self
            .clean_raw_doc_prop(APP_PART)
            .and_then(|bytes| std::str::from_utf8(bytes).ok())
            .and_then(|xml| sheetkit_xml::doc_props::parse_extended_properties(xml).ok());
        source
            .or_else(|| self.app_properties.take())
            .or_else(|| self.relocated_app_properties())
            .unwrap_or_default()
    }

    /// The application properties that the opened package keeps at another path
    /// than `docProps/app.xml`, or `None` when there are none or they are
    /// unreadable.
    fn relocated_app_properties(&self) -> Option<sheetkit_xml::doc_props::ExtendedProperties> {
        let (_, bytes) = self.relocated_part(APP_LINKS, APP_PART)?;
        let xml = std::str::from_utf8(bytes).ok()?;
        sheetkit_xml::doc_props::parse_extended_properties(xml).ok()
    }

    /// Get the application properties.
    pub fn get_app_props(&self) -> crate::doc_props::AppProperties {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        if let Some(props) = self.app_properties.as_ref() {
            return crate::doc_props::AppProperties::from(props);
        }

        self.deferred_parts
            .get_path(AuxCategory::DocProperties, APP_PART)
            .and_then(|bytes| {
                crate::workbook::aux::parse_aux_xml::<sheetkit_xml::doc_props::ExtendedProperties>(
                    APP_PART, bytes,
                )
                .ok()
            })
            .or_else(|| self.relocated_app_properties())
            .as_ref()
            .map(crate::doc_props::AppProperties::from)
            .unwrap_or_default()
    }

    /// Set a custom property by name, like [`Self::try_set_custom_property`],
    /// but leave the workbook unchanged where that method returns an error.
    pub fn set_custom_property(
        &mut self,
        name: &str,
        value: crate::doc_props::CustomPropertyValue,
    ) {
        // The signature has no error channel, and a rejected value must not
        // panic. Callers that need the reason use the fallible method.
        let _ = self.try_set_custom_property(name, value);
    }

    /// Set a custom property by name. If a property with the same name already
    /// exists, its value is replaced and a link to a defined name is removed.
    /// Every other property is kept, including those of types that
    /// [`CustomPropertyValue`](crate::doc_props::CustomPropertyValue) cannot
    /// represent.
    ///
    /// The properties are saved in `docProps/custom.xml`; those of a custom
    /// properties part that the opened package keeps elsewhere move there.
    ///
    /// A new property gets the lowest unused pid (>= 2). Returns
    /// `Error::InvalidArgument` and leaves the workbook unchanged when `value`
    /// is a NaN or infinite number, or when every pid is taken.
    pub fn try_set_custom_property(
        &mut self,
        name: &str,
        value: crate::doc_props::CustomPropertyValue,
    ) -> Result<()> {
        crate::doc_props::check_custom_property_value(name, &value)?;
        self.hydrate_doc_props();
        if let Some(mut props) = self.relocated_custom_properties() {
            crate::doc_props::set_custom_property(&mut props, name, value)?;
            self.custom_properties = Some(props);
        } else {
            let props = self
                .custom_properties
                .get_or_insert_with(sheetkit_xml::doc_props::CustomProperties::default);
            crate::doc_props::set_custom_property(props, name, value)?;
        }
        self.commit_custom_properties();
        Ok(())
    }

    /// Make `docProps/custom.xml` the only custom properties part, to be saved
    /// from the edited model.
    fn commit_custom_properties(&mut self) {
        self.mark_doc_prop_dirty(CUSTOM_PART);
        self.remove_relocated_part(CUSTOM_LINKS, CUSTOM_PART);
        self.register_doc_prop_part(
            CUSTOM_PART,
            mime_types::CUSTOM_PROPERTIES,
            rel_types::CUSTOM_PROPERTIES,
        );
    }

    /// Get a custom property value by name, or `None` if it does not exist or
    /// its type has no [`CustomPropertyValue`](crate::doc_props::CustomPropertyValue)
    /// variant.
    pub fn get_custom_property(&self, name: &str) -> Option<crate::doc_props::CustomPropertyValue> {
        use crate::workbook::aux::AuxCategory;

        // The part that the package links wins over an unlinked custom.xml.
        if let Some(props) = self.relocated_custom_properties() {
            return crate::doc_props::find_custom_property(&props, name);
        }
        if let Some(props) = self.custom_properties.as_ref() {
            return crate::doc_props::find_custom_property(props, name);
        }

        self.deferred_parts
            .get_path(AuxCategory::DocProperties, CUSTOM_PART)
            .and_then(|bytes| std::str::from_utf8(bytes).ok())
            .and_then(|xml| sheetkit_xml::doc_props::deserialize_custom_properties(xml).ok())
            .as_ref()
            .and_then(|props| crate::doc_props::find_custom_property(props, name))
    }

    /// Remove a custom property by name. Returns `true` if a property was
    /// found and removed.
    pub fn delete_custom_property(&mut self, name: &str) -> bool {
        self.hydrate_doc_props();
        if let Some(mut props) = self.relocated_custom_properties() {
            let deleted = crate::doc_props::delete_custom_property(&mut props, name);
            if deleted {
                self.custom_properties = Some(props);
                self.commit_custom_properties();
            }
            return deleted;
        }
        if let Some(ref mut props) = self.custom_properties {
            let deleted = crate::doc_props::delete_custom_property(props, name);
            if deleted {
                self.mark_doc_prop_dirty(CUSTOM_PART);
            }
            deleted
        } else {
            false
        }
    }

    /// The properties of a custom properties part at another path than
    /// `docProps/custom.xml`, or `None` when there is no such part or it cannot
    /// be read. An edit moves them to `custom_properties` and drops the part.
    fn relocated_custom_properties(&self) -> Option<sheetkit_xml::doc_props::CustomProperties> {
        let (_, bytes) = self.relocated_part(CUSTOM_LINKS, CUSTOM_PART)?;
        let _scope = self.aux_parse_scope();
        let xml = std::str::from_utf8(bytes).ok()?;
        sheetkit_xml::doc_props::deserialize_custom_properties(xml).ok()
    }

    /// Declare the content type of the document property part `path` and link
    /// the part from the package root, unless that is already the case.
    fn register_doc_prop_part(&mut self, path: &str, content_type: &str, rel_type: &str) {
        let overrides = &mut self.content_types.overrides;
        if !overrides
            .iter()
            .any(|entry| entry.part_name.strip_prefix('/') == Some(path))
        {
            overrides.push(ContentTypeOverride {
                part_name: format!("/{path}"),
                content_type: content_type.to_string(),
            });
        }

        // The target is compared too: Strict packages use other type names.
        let relationships = &mut self.package_rels.relationships;
        if !relationships
            .iter()
            .any(|rel| rel.rel_type == rel_type || internal_target(rel).as_deref() == Some(path))
        {
            let id = crate::sheet::next_rid(relationships);
            relationships.push(Relationship {
                id,
                rel_type: rel_type.to_string(),
                target: path.to_string(),
                target_mode: None,
            });
        }
    }

    /// Path and bytes of the property part that a package relationship of one of
    /// the types `links` names at another path than `standard`. Packages written
    /// through .NET's `System.IO.Packaging` keep core properties in such a part.
    fn relocated_part(&self, links: &[&str], standard: &str) -> Option<(&str, &[u8])> {
        let target = self
            .package_rels
            .relationships
            .iter()
            .filter(|rel| links.contains(&rel.rel_type.as_str()))
            .find_map(internal_target)
            .filter(|target| target != standard)?;
        self.unknown_parts
            .iter()
            .find(|(path, _)| *path == target)
            .map(|(path, bytes)| (path.as_str(), bytes.as_slice()))
    }

    /// Drop the part that [`Self::relocated_part`] finds together with its
    /// relationship and content type. A package may hold only one property part
    /// of each kind.
    fn remove_relocated_part(&mut self, links: &[&str], standard: &str) {
        let Some((path, _)) = self.relocated_part(links, standard) else {
            return;
        };
        let relocated = path.to_string();
        self.unknown_parts.retain(|(path, _)| *path != relocated);
        self.package_rels
            .relationships
            .retain(|rel| internal_target(rel).as_ref() != Some(&relocated));
        self.content_types
            .overrides
            .retain(|entry| entry.part_name.strip_prefix('/') != Some(relocated.as_str()));
    }
}

/// The core properties in `bytes`, or `None` when they are unreadable.
fn read_core_properties(bytes: &[u8]) -> Option<sheetkit_xml::doc_props::CoreProperties> {
    let xml = std::str::from_utf8(bytes).ok()?;
    sheetkit_xml::doc_props::deserialize_core_properties(xml).ok()
}

/// The part that the package relationship `rel` names, or `None` for an
/// external target.
fn internal_target(rel: &Relationship) -> Option<String> {
    (rel.target_mode.as_deref() != Some("External"))
        .then(|| resolve_relationship_target("", &rel.target))
}
