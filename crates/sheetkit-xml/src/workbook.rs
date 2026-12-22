//! Workbook XML schema structures.
//!
//! Represents `xl/workbook.xml` in the OOXML package. Read the part with
//! [`parse_workbook_xml`]: plain serde ignores the root attributes and the
//! children that the model keeps as raw fragments.

use quick_xml::events::Event;
use quick_xml::DeError;
use serde::ser::SerializeMap;
use serde::{Deserialize, Deserializer, Serialize, Serializer};

use crate::namespaces;
use crate::raw::{
    capture_by_rules, local_name, name_prefix, read_attributes, CaptureOptions, CaptureRule,
    NameMatch, XmlFragment, MAX_FRAGMENT_DEPTH,
};
use crate::styles::lenient_u32;

/// Read an optional boolean attribute; an unknown spelling reads as absent.
fn lenient_bool<'de, D: Deserializer<'de>>(deserializer: D) -> Result<Option<bool>, D::Error> {
    Ok(crate::boolean::parse(&String::deserialize(deserializer)?))
}

/// Workbook root element (`xl/workbook.xml`).
///
/// It is written with its children in the order of `CT_Workbook`. The fields
/// without a serde name are filled by [`parse_workbook_xml`] only.
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct WorkbookXml {
    #[serde(rename = "@xmlns", default = "crate::default_spreadsheet_ml_ns")]
    pub xmlns: String,

    #[serde(rename = "@xmlns:r", default = "crate::default_relationships_ns")]
    pub xmlns_r: String,

    /// Root attributes other than the two declarations above, as qualified
    /// names and values: `mc:Ignorable`, further `xmlns:*` and the like. The
    /// parser keeps only those whose prefixes are declared.
    #[serde(skip_deserializing)]
    pub extra_attributes: Vec<(String, String)>,

    #[serde(rename = "fileVersion")]
    pub file_version: Option<FileVersion>,

    #[serde(rename = "fileSharing")]
    pub file_sharing: Option<FileSharing>,

    #[serde(rename = "workbookPr")]
    pub workbook_pr: Option<WorkbookPr>,

    #[serde(rename = "workbookProtection")]
    pub workbook_protection: Option<WorkbookProtection>,

    #[serde(rename = "bookViews")]
    pub book_views: Option<BookViews>,

    #[serde(rename = "sheets")]
    pub sheets: Sheets,

    /// User-defined function categories (`functionGroups`).
    #[serde(skip_deserializing)]
    pub function_groups: Option<XmlFragment>,

    #[serde(rename = "externalReferences")]
    pub external_references: Option<ExternalReferences>,

    #[serde(rename = "definedNames")]
    pub defined_names: Option<DefinedNames>,

    #[serde(rename = "calcPr")]
    pub calc_pr: Option<CalcPr>,

    #[serde(rename = "oleSize")]
    pub ole_size: Option<OleSize>,

    /// Saved per-user views (`customWorkbookViews`).
    #[serde(skip_deserializing)]
    pub custom_workbook_views: Option<XmlFragment>,

    #[serde(rename = "pivotCaches")]
    pub pivot_caches: Option<PivotCaches>,

    /// Smart tag properties (`smartTagPr`).
    #[serde(skip_deserializing)]
    pub smart_tag_pr: Option<XmlFragment>,

    /// Smart tag types (`smartTagTypes`).
    #[serde(skip_deserializing)]
    pub smart_tag_types: Option<XmlFragment>,

    /// Web publishing properties (`webPublishing`).
    #[serde(skip_deserializing)]
    pub web_publishing: Option<XmlFragment>,

    /// File recovery properties (`fileRecoveryPr`, repeatable).
    #[serde(skip_deserializing)]
    pub file_recovery_pr: Vec<XmlFragment>,

    /// Web publishing objects (`webPublishObjects`).
    #[serde(skip_deserializing)]
    pub web_publish_objects: Option<XmlFragment>,

    /// Extension list (`extLst`).
    #[serde(skip_deserializing)]
    pub ext_lst: Option<XmlFragment>,

    /// Children that `CT_Workbook` does not define, such as
    /// `mc:AlternateContent` and `xr:revisionPtr`, in source order. Each is
    /// paired with the local name of the closest `CT_Workbook` child before it
    /// (empty when there is none) and is written after that child's position.
    #[serde(skip_deserializing)]
    pub foreign_children: Vec<(String, XmlFragment)>,
}

/// Local names of the `CT_Workbook` children, in schema order.
const WORKBOOK_CHILDREN: [&str; 19] = [
    "fileVersion",
    "fileSharing",
    "workbookPr",
    "workbookProtection",
    "bookViews",
    "sheets",
    "functionGroups",
    "externalReferences",
    "definedNames",
    "calcPr",
    "oleSize",
    "customWorkbookViews",
    "pivotCaches",
    "smartTagPr",
    "smartTagTypes",
    "webPublishing",
    "fileRecoveryPr",
    "webPublishObjects",
    "extLst",
];

const RULE_CHILD: u16 = 0;
const RULE_FOREIGN_CHILD: u16 = 1;
const RULE_VIEW_EXT_LST: u16 = 2;

/// Rule that captures one `CT_Workbook` child without a typed model.
const fn child_rule(name: &'static str) -> CaptureRule {
    CaptureRule {
        id: RULE_CHILD,
        parents: &["workbook"],
        name: NameMatch::Exact(name),
    }
}

static WORKBOOK_RULES: [CaptureRule; 10] = [
    child_rule("functionGroups"),
    child_rule("customWorkbookViews"),
    child_rule("smartTagPr"),
    child_rule("smartTagTypes"),
    child_rule("webPublishing"),
    child_rule("fileRecoveryPr"),
    child_rule("webPublishObjects"),
    child_rule("extLst"),
    CaptureRule {
        id: RULE_FOREIGN_CHILD,
        parents: &["workbook"],
        name: NameMatch::AnyExcept(&WORKBOOK_CHILDREN),
    },
    CaptureRule {
        id: RULE_VIEW_EXT_LST,
        parents: &["workbook", "bookViews", "workbookView"],
        name: NameMatch::Exact("extLst"),
    },
];

/// Parse `xl/workbook.xml`, including the root attributes and the children that
/// have no typed model.
///
/// Fails only when the serde reader does. When the content without a typed
/// model nests deeper than [`MAX_FRAGMENT_DEPTH`] or does not fit the active
/// [element budget](crate::element_budget), none of it is kept and the budget
/// is not charged for it.
pub fn parse_workbook_xml(xml: &str) -> Result<WorkbookXml, DeError> {
    let mut deserializer = quick_xml::de::Deserializer::from_str(xml);
    deserializer.event_buffer_size(crate::element_budget::event_buffer_limit());
    let mut workbook = WorkbookXml::deserialize(&mut deserializer)?;
    let checkpoint = crate::element_budget::checkpoint();
    if capture_untyped_content(xml, &mut workbook).is_err() {
        crate::element_budget::rollback(checkpoint);
    }
    Ok(workbook)
}

/// Add the root attributes and the children without a typed model to
/// `workbook`. No child is added when one of them cannot be captured.
fn capture_untyped_content(xml: &str, workbook: &mut WorkbookXml) -> Result<(), DeError> {
    read_root_attributes(xml, workbook)?;

    let options = CaptureOptions {
        max_depth: MAX_FRAGMENT_DEPTH,
        keep_whitespace_text: false,
    };
    let captured = capture_by_rules(
        xml.as_bytes(),
        &WORKBOOK_RULES,
        &[],
        options,
        &workbook.xmlns,
    )?;
    for item in captured {
        let fragment = item.fragment;
        match item.rule {
            RULE_CHILD => {
                let slot = match fragment.local_name() {
                    "functionGroups" => &mut workbook.function_groups,
                    "customWorkbookViews" => &mut workbook.custom_workbook_views,
                    "smartTagPr" => &mut workbook.smart_tag_pr,
                    "smartTagTypes" => &mut workbook.smart_tag_types,
                    "webPublishing" => &mut workbook.web_publishing,
                    "webPublishObjects" => &mut workbook.web_publish_objects,
                    "extLst" => &mut workbook.ext_lst,
                    _ => {
                        workbook.file_recovery_pr.push(fragment);
                        continue;
                    }
                };
                slot.get_or_insert(fragment);
            }
            RULE_FOREIGN_CHILD => {
                let preceding = item.preceding.unwrap_or_default();
                let anchor = if WORKBOOK_CHILDREN.contains(&preceding.as_str()) {
                    preceding
                } else {
                    // The sibling before it is foreign too: share its position.
                    workbook
                        .foreign_children
                        .last()
                        .map_or_else(String::new, |(anchor, _)| anchor.clone())
                };
                workbook.foreign_children.push((anchor, fragment));
            }
            _ => {
                let view = item
                    .ordinals
                    .last()
                    .and_then(|&index| usize::try_from(index).ok())
                    .and_then(|index| workbook.book_views.as_mut()?.workbook_views.get_mut(index));
                if let Some(view) = view {
                    view.ext_lst.get_or_insert(fragment);
                }
            }
        }
    }
    Ok(())
}

/// Fill `extra_attributes` from the root element of `xml`, and take the main
/// namespace from the root's own prefix when it has one, because the model is
/// written without prefixes.
fn read_root_attributes(xml: &str, workbook: &mut WorkbookXml) -> Result<(), DeError> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let (prefix, attributes) = loop {
        match reader.read_event()? {
            Event::Start(root) | Event::Empty(root) => {
                let prefix = name_prefix(root.name().as_ref()).map(str::to_string);
                break (prefix, read_attributes(&root, false)?);
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    };
    let namespace_of = |prefix: &str| {
        attributes
            .iter()
            .find(|(name, _)| name.strip_prefix("xmlns:") == Some(prefix))
            .map(|(_, uri)| uri)
    };
    if let Some(uri) = prefix.as_deref().and_then(namespace_of) {
        workbook.xmlns.clone_from(uri);
    }
    workbook.extra_attributes = attributes
        .iter()
        .filter(|(name, _)| name != "xmlns" && name != "xmlns:r")
        .filter_map(|(name, value)| {
            let Some(prefix) = name_prefix(name) else {
                return Some((name.clone(), value.clone()));
            };
            namespace_of(prefix)?;
            // The lists of ignorable and required namespaces name prefixes.
            if !matches!(local_name(name), "Ignorable" | "MustUnderstand") {
                return Some((name.clone(), value.clone()));
            }
            let declared: Vec<&str> = value
                .split_whitespace()
                .filter(|listed| namespace_of(listed).is_some())
                .collect();
            (!declared.is_empty()).then(|| (name.clone(), declared.join(" ")))
        })
        .collect();
    Ok(())
}

impl WorkbookXml {
    /// The workbook's extension list. Its `ext` children are told apart by their
    /// `uri` attribute.
    pub fn ext_lst(&self) -> Option<&XmlFragment> {
        self.ext_lst.as_ref()
    }

    /// Write the foreign children that follow the child named `anchor`.
    fn serialize_foreign<M: SerializeMap>(
        &self,
        map: &mut M,
        anchor: &str,
    ) -> Result<(), M::Error> {
        for (_, fragment) in self.foreign_children.iter().filter(|(a, _)| a == anchor) {
            map.serialize_entry(&fragment.name, fragment)?;
        }
        Ok(())
    }

    /// Write one optional child and the foreign children that follow it. These
    /// are written also when the child itself is absent.
    fn serialize_child<M: SerializeMap, T: Serialize>(
        &self,
        map: &mut M,
        name: &str,
        child: Option<&T>,
    ) -> Result<(), M::Error> {
        if let Some(child) = child {
            map.serialize_entry(name, child)?;
        }
        self.serialize_foreign(map, name)
    }
}

impl Serialize for WorkbookXml {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        // Attribute and element names that come from the source need a map; the
        // newtype supplies the root element's name.
        serializer.serialize_newtype_struct("workbook", &WorkbookContent(self))
    }
}

/// Attributes and children of the root element.
struct WorkbookContent<'a>(&'a WorkbookXml);

impl Serialize for WorkbookContent<'_> {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let wb = self.0;
        let recovery = (!wb.file_recovery_pr.is_empty()).then_some(&wb.file_recovery_pr);
        let mut state = serializer.serialize_map(None)?;
        let map = &mut state;
        map.serialize_entry("@xmlns", &wb.xmlns)?;
        map.serialize_entry("@xmlns:r", &wb.xmlns_r)?;
        for (name, value) in &wb.extra_attributes {
            map.serialize_entry(&format!("@{name}"), value)?;
        }
        wb.serialize_foreign(map, "")?;
        wb.serialize_child(map, "fileVersion", wb.file_version.as_ref())?;
        wb.serialize_child(map, "fileSharing", wb.file_sharing.as_ref())?;
        wb.serialize_child(map, "workbookPr", wb.workbook_pr.as_ref())?;
        wb.serialize_child(map, "workbookProtection", wb.workbook_protection.as_ref())?;
        wb.serialize_child(map, "bookViews", wb.book_views.as_ref())?;
        wb.serialize_child(map, "sheets", Some(&wb.sheets))?;
        wb.serialize_child(map, "functionGroups", wb.function_groups.as_ref())?;
        wb.serialize_child(map, "externalReferences", wb.external_references.as_ref())?;
        wb.serialize_child(map, "definedNames", wb.defined_names.as_ref())?;
        wb.serialize_child(map, "calcPr", wb.calc_pr.as_ref())?;
        wb.serialize_child(map, "oleSize", wb.ole_size.as_ref())?;
        wb.serialize_child(
            map,
            "customWorkbookViews",
            wb.custom_workbook_views.as_ref(),
        )?;
        wb.serialize_child(map, "pivotCaches", wb.pivot_caches.as_ref())?;
        wb.serialize_child(map, "smartTagPr", wb.smart_tag_pr.as_ref())?;
        wb.serialize_child(map, "smartTagTypes", wb.smart_tag_types.as_ref())?;
        wb.serialize_child(map, "webPublishing", wb.web_publishing.as_ref())?;
        wb.serialize_child(map, "fileRecoveryPr", recovery)?;
        wb.serialize_child(map, "webPublishObjects", wb.web_publish_objects.as_ref())?;
        wb.serialize_child(map, "extLst", wb.ext_lst.as_ref())?;
        state.end()
    }
}

/// File version information.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct FileVersion {
    #[serde(rename = "@appName", skip_serializing_if = "Option::is_none")]
    pub app_name: Option<String>,

    #[serde(rename = "@lastEdited", skip_serializing_if = "Option::is_none")]
    pub last_edited: Option<String>,

    #[serde(rename = "@lowestEdited", skip_serializing_if = "Option::is_none")]
    pub lowest_edited: Option<String>,

    #[serde(rename = "@rupBuild", skip_serializing_if = "Option::is_none")]
    pub rup_build: Option<String>,

    /// GUID that Excel writes for a workbook with a VBA project.
    #[serde(rename = "@codeName", skip_serializing_if = "Option::is_none")]
    pub code_name: Option<String>,
}

/// Workbook file-sharing settings.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct FileSharing {
    #[serde(
        rename = "@readOnlyRecommended",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub read_only_recommended: Option<bool>,

    #[serde(rename = "@userName", skip_serializing_if = "Option::is_none")]
    pub user_name: Option<String>,

    #[serde(
        rename = "@reservationPassword",
        skip_serializing_if = "Option::is_none"
    )]
    pub reservation_password: Option<String>,

    #[serde(rename = "@algorithmName", skip_serializing_if = "Option::is_none")]
    pub algorithm_name: Option<String>,

    #[serde(rename = "@hashValue", skip_serializing_if = "Option::is_none")]
    pub hash_value: Option<String>,

    #[serde(rename = "@saltValue", skip_serializing_if = "Option::is_none")]
    pub salt_value: Option<String>,

    #[serde(rename = "@spinCount", skip_serializing_if = "Option::is_none")]
    pub spin_count: Option<u32>,
}

/// Workbook properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct WorkbookPr {
    #[serde(
        rename = "@date1904",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub date1904: Option<bool>,

    #[serde(
        rename = "@dateCompatibility",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub date_compatibility: Option<bool>,

    #[serde(
        rename = "@filterPrivacy",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub filter_privacy: Option<bool>,

    #[serde(
        rename = "@defaultThemeVersion",
        skip_serializing_if = "Option::is_none"
    )]
    pub default_theme_version: Option<u32>,

    #[serde(rename = "@showObjects", skip_serializing_if = "Option::is_none")]
    pub show_objects: Option<String>,

    #[serde(
        rename = "@backupFile",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub backup_file: Option<bool>,

    #[serde(rename = "@codeName", skip_serializing_if = "Option::is_none")]
    pub code_name: Option<String>,

    #[serde(
        rename = "@checkCompatibility",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub check_compatibility: Option<bool>,

    #[serde(
        rename = "@autoCompressPictures",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub auto_compress_pictures: Option<bool>,

    #[serde(
        rename = "@refreshAllConnections",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub refresh_all_connections: Option<bool>,

    #[serde(
        rename = "@saveExternalLinkValues",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub save_external_link_values: Option<bool>,

    #[serde(rename = "@updateLinks", skip_serializing_if = "Option::is_none")]
    pub update_links: Option<String>,

    #[serde(
        rename = "@hidePivotFieldList",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub hide_pivot_field_list: Option<bool>,

    #[serde(
        rename = "@showPivotChartFilter",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_pivot_chart_filter: Option<bool>,

    #[serde(
        rename = "@allowRefreshQuery",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub allow_refresh_query: Option<bool>,

    #[serde(
        rename = "@publishItems",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub publish_items: Option<bool>,

    #[serde(
        rename = "@showBorderUnselectedTables",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_border_unselected_tables: Option<bool>,

    #[serde(
        rename = "@promptedSolutions",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub prompted_solutions: Option<bool>,

    #[serde(
        rename = "@showInkAnnotation",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_ink_annotation: Option<bool>,
}

/// Book views container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BookViews {
    #[serde(
        rename = "workbookView",
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub workbook_views: Vec<WorkbookView>,
}

/// Individual workbook view.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct WorkbookView {
    /// Window visibility: `visible`, `hidden` or `veryHidden`.
    #[serde(rename = "@visibility", skip_serializing_if = "Option::is_none")]
    pub visibility: Option<String>,

    #[serde(
        rename = "@minimized",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub minimized: Option<bool>,

    #[serde(
        rename = "@showHorizontalScroll",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub show_horizontal_scroll: Option<bool>,

    #[serde(
        rename = "@showVerticalScroll",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub show_vertical_scroll: Option<bool>,

    #[serde(
        rename = "@showSheetTabs",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub show_sheet_tabs: Option<bool>,

    #[serde(rename = "@xWindow", skip_serializing_if = "Option::is_none")]
    pub x_window: Option<i32>,

    #[serde(rename = "@yWindow", skip_serializing_if = "Option::is_none")]
    pub y_window: Option<i32>,

    #[serde(rename = "@windowWidth", skip_serializing_if = "Option::is_none")]
    pub window_width: Option<u32>,

    #[serde(rename = "@windowHeight", skip_serializing_if = "Option::is_none")]
    pub window_height: Option<u32>,

    /// Width of the sheet tabs relative to the scroll bar, in thousandths.
    #[serde(
        rename = "@tabRatio",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub tab_ratio: Option<u32>,

    /// Zero-based index of the first sheet tab in view.
    #[serde(
        rename = "@firstSheet",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub first_sheet: Option<u32>,

    #[serde(rename = "@activeTab", skip_serializing_if = "Option::is_none")]
    pub active_tab: Option<u32>,

    #[serde(
        rename = "@autoFilterDateGrouping",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub auto_filter_date_grouping: Option<bool>,

    /// Extension list, filled by [`parse_workbook_xml`].
    #[serde(
        rename = "extLst",
        skip_deserializing,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,
}

/// Sheets container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Sheets {
    #[serde(
        rename = "sheet",
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub sheets: Vec<SheetEntry>,
}

/// Container for external workbook references.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ExternalReferences {
    #[serde(
        rename = "externalReference",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub references: Vec<ExternalReference>,
}

/// Relationship to an external workbook reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ExternalReference {
    #[serde(rename = "@r:id", alias = "@id")]
    pub r_id: String,
}

/// Individual sheet entry in the workbook.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SheetEntry {
    #[serde(rename = "@name")]
    pub name: String,

    #[serde(rename = "@sheetId")]
    pub sheet_id: u32,

    #[serde(rename = "@state", skip_serializing_if = "Option::is_none")]
    pub state: Option<String>,

    #[serde(rename = "@r:id", alias = "@id")]
    pub r_id: String,
}

/// Defined names container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DefinedNames {
    #[serde(
        rename = "definedName",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub defined_names: Vec<DefinedName>,
}

/// Individual defined name.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct DefinedName {
    #[serde(rename = "@name")]
    pub name: String,

    #[serde(rename = "@localSheetId", skip_serializing_if = "Option::is_none")]
    pub local_sheet_id: Option<u32>,

    #[serde(rename = "@comment", skip_serializing_if = "Option::is_none")]
    pub comment: Option<String>,

    #[serde(
        rename = "@hidden",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub hidden: Option<bool>,

    #[serde(rename = "@customMenu", skip_serializing_if = "Option::is_none")]
    pub custom_menu: Option<String>,

    #[serde(rename = "@description", skip_serializing_if = "Option::is_none")]
    pub description: Option<String>,

    /// Help topic of the name.
    #[serde(rename = "@help", skip_serializing_if = "Option::is_none")]
    pub help: Option<String>,

    #[serde(rename = "@statusBar", skip_serializing_if = "Option::is_none")]
    pub status_bar: Option<String>,

    /// The name refers to a user-defined function.
    #[serde(
        rename = "@function",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub function: Option<bool>,

    /// The name refers to a VBA procedure.
    #[serde(
        rename = "@vbProcedure",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub vb_procedure: Option<bool>,

    /// The name refers to an Excel 4.0 macro.
    #[serde(
        rename = "@xlm",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub xlm: Option<bool>,

    #[serde(
        rename = "@functionGroupId",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub function_group_id: Option<u32>,

    #[serde(rename = "@shortcutKey", skip_serializing_if = "Option::is_none")]
    pub shortcut_key: Option<String>,

    #[serde(
        rename = "@publishToServer",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub publish_to_server: Option<bool>,

    #[serde(
        rename = "@workbookParameter",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_bool"
    )]
    pub workbook_parameter: Option<bool>,

    /// The formula/reference value (element text content). An element with
    /// no text, such as `<definedName name="x"/>`, reads as an empty string.
    #[serde(rename = "$value", default)]
    pub value: String,
}

/// Workbook-level protection settings.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct WorkbookProtection {
    #[serde(rename = "@workbookPassword", skip_serializing_if = "Option::is_none")]
    pub workbook_password: Option<String>,

    #[serde(
        rename = "@workbookPasswordCharacterSet",
        skip_serializing_if = "Option::is_none"
    )]
    pub workbook_password_character_set: Option<String>,

    #[serde(
        rename = "@lockStructure",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub lock_structure: Option<bool>,

    #[serde(
        rename = "@lockWindows",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub lock_windows: Option<bool>,

    #[serde(rename = "@revisionsPassword", skip_serializing_if = "Option::is_none")]
    pub revisions_password: Option<String>,

    #[serde(
        rename = "@lockRevision",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub lock_revision: Option<bool>,

    #[serde(
        rename = "@revisionsPasswordCharacterSet",
        skip_serializing_if = "Option::is_none"
    )]
    pub revisions_password_character_set: Option<String>,

    /// Hash algorithm of the structure password, for example `SHA-512`.
    #[serde(
        rename = "@workbookAlgorithmName",
        skip_serializing_if = "Option::is_none"
    )]
    pub workbook_algorithm_name: Option<String>,

    /// Base64 hash of the structure password.
    #[serde(rename = "@workbookHashValue", skip_serializing_if = "Option::is_none")]
    pub workbook_hash_value: Option<String>,

    /// Base64 salt of the structure password.
    #[serde(rename = "@workbookSaltValue", skip_serializing_if = "Option::is_none")]
    pub workbook_salt_value: Option<String>,

    /// Hash iterations of the structure password.
    #[serde(
        rename = "@workbookSpinCount",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub workbook_spin_count: Option<u32>,

    /// Hash algorithm of the revision password, for example `SHA-512`.
    #[serde(
        rename = "@revisionsAlgorithmName",
        skip_serializing_if = "Option::is_none"
    )]
    pub revisions_algorithm_name: Option<String>,

    /// Base64 hash of the revision password.
    #[serde(
        rename = "@revisionsHashValue",
        skip_serializing_if = "Option::is_none"
    )]
    pub revisions_hash_value: Option<String>,

    /// Base64 salt of the revision password.
    #[serde(
        rename = "@revisionsSaltValue",
        skip_serializing_if = "Option::is_none"
    )]
    pub revisions_salt_value: Option<String>,

    /// Hash iterations of the revision password.
    #[serde(
        rename = "@revisionsSpinCount",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_u32"
    )]
    pub revisions_spin_count: Option<u32>,
}

/// Calculation properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CalcPr {
    #[serde(rename = "@calcId", skip_serializing_if = "Option::is_none")]
    pub calc_id: Option<u32>,

    #[serde(rename = "@calcMode", skip_serializing_if = "Option::is_none")]
    pub calc_mode: Option<String>,

    #[serde(
        rename = "@fullCalcOnLoad",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub full_calc_on_load: Option<bool>,

    #[serde(rename = "@refMode", skip_serializing_if = "Option::is_none")]
    pub ref_mode: Option<String>,

    #[serde(
        rename = "@iterate",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub iterate: Option<bool>,

    #[serde(rename = "@iterateCount", skip_serializing_if = "Option::is_none")]
    pub iterate_count: Option<u32>,

    #[serde(rename = "@iterateDelta", skip_serializing_if = "Option::is_none")]
    pub iterate_delta: Option<f64>,

    #[serde(
        rename = "@fullPrecision",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub full_precision: Option<bool>,

    #[serde(
        rename = "@calcCompleted",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub calc_completed: Option<bool>,

    #[serde(
        rename = "@calcOnSave",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub calc_on_save: Option<bool>,

    #[serde(
        rename = "@concurrentCalc",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub concurrent_calc: Option<bool>,

    #[serde(
        rename = "@concurrentManualCount",
        skip_serializing_if = "Option::is_none"
    )]
    pub concurrent_manual_count: Option<u32>,

    #[serde(
        rename = "@forceFullCalc",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub force_full_calc: Option<bool>,
}

/// Range occupied by embedded OLE objects.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct OleSize {
    #[serde(rename = "@ref")]
    pub reference: String,
}

/// Container for pivot cache references in the workbook.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotCaches {
    #[serde(
        rename = "pivotCache",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub caches: Vec<PivotCacheEntry>,
}

/// Individual pivot cache entry linking a cache ID to a relationship.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotCacheEntry {
    #[serde(rename = "@cacheId")]
    pub cache_id: u32,

    #[serde(rename = "@r:id", alias = "@id")]
    pub r_id: String,
}

impl Default for WorkbookXml {
    fn default() -> Self {
        Self {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            xmlns_r: namespaces::RELATIONSHIPS.to_string(),
            extra_attributes: Vec::new(),
            file_version: None,
            file_sharing: None,
            workbook_pr: None,
            workbook_protection: None,
            book_views: None,
            sheets: Sheets {
                sheets: vec![SheetEntry {
                    name: "Sheet1".to_string(),
                    sheet_id: 1,
                    state: None,
                    r_id: "rId1".to_string(),
                }],
            },
            function_groups: None,
            external_references: None,
            defined_names: None,
            calc_pr: None,
            ole_size: None,
            custom_workbook_views: None,
            pivot_caches: None,
            smart_tag_pr: None,
            smart_tag_types: None,
            web_publishing: None,
            file_recovery_pr: Vec::new(),
            web_publish_objects: None,
            ext_lst: None,
            foreign_children: Vec::new(),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_workbook_passthrough_elements_roundtrip_in_schema_order() {
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><fileSharing readOnlyRecommended="true" userName="owner" reservationPassword="ABCD"/><workbookPr dateCompatibility="true" refreshAllConnections="true"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><externalReferences><externalReference r:id="rId2"/><externalReference r:id="rId3"/></externalReferences><definedNames/><calcPr calcId="1"/><oleSize ref="A1:C3"/><pivotCaches/></workbook>"#;

        let workbook: WorkbookXml = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(
            workbook.file_sharing.as_ref().unwrap().user_name.as_deref(),
            Some("owner")
        );
        assert_eq!(
            workbook
                .external_references
                .as_ref()
                .unwrap()
                .references
                .len(),
            2
        );
        assert_eq!(workbook.ole_size.as_ref().unwrap().reference, "A1:C3");
        assert_eq!(
            workbook.workbook_pr.as_ref().unwrap().date_compatibility,
            Some(true)
        );
        assert_eq!(
            workbook
                .workbook_pr
                .as_ref()
                .unwrap()
                .refresh_all_connections,
            Some(true)
        );

        let serialized = quick_xml::se::to_string(&workbook).unwrap();
        assert!(serialized.find("fileSharing").unwrap() < serialized.find("workbookPr").unwrap());
        assert!(
            serialized.find("externalReferences").unwrap()
                < serialized.find("definedNames").unwrap()
        );
        assert!(serialized.find("calcPr").unwrap() < serialized.find("oleSize").unwrap());
        let reparsed: WorkbookXml = quick_xml::de::from_str(&serialized).unwrap();
        assert_eq!(workbook, reparsed);
    }

    #[test]
    fn test_workbook_default() {
        let wb = WorkbookXml::default();
        assert_eq!(wb.xmlns, namespaces::SPREADSHEET_ML);
        assert_eq!(wb.xmlns_r, namespaces::RELATIONSHIPS);
        assert_eq!(wb.sheets.sheets.len(), 1);
        assert_eq!(wb.sheets.sheets[0].name, "Sheet1");
        assert_eq!(wb.sheets.sheets[0].sheet_id, 1);
        assert_eq!(wb.sheets.sheets[0].r_id, "rId1");
        assert!(wb.sheets.sheets[0].state.is_none());
        assert!(wb.file_version.is_none());
        assert!(wb.workbook_pr.is_none());
        assert!(wb.workbook_protection.is_none());
        assert!(wb.book_views.is_none());
        assert!(wb.defined_names.is_none());
        assert!(wb.calc_pr.is_none());
        assert!(wb.pivot_caches.is_none());
    }

    #[test]
    fn test_workbook_roundtrip() {
        let wb = WorkbookXml::default();
        let xml = quick_xml::se::to_string(&wb).unwrap();
        let parsed: WorkbookXml = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(wb.xmlns, parsed.xmlns);
        assert_eq!(wb.xmlns_r, parsed.xmlns_r);
        assert_eq!(wb.sheets.sheets.len(), parsed.sheets.sheets.len());
        assert_eq!(wb.sheets.sheets[0].name, parsed.sheets.sheets[0].name);
        assert_eq!(
            wb.sheets.sheets[0].sheet_id,
            parsed.sheets.sheets[0].sheet_id
        );
        assert_eq!(wb.sheets.sheets[0].r_id, parsed.sheets.sheets[0].r_id);
    }

    #[test]
    fn test_workbook_serialize_structure() {
        let wb = WorkbookXml::default();
        let xml = quick_xml::se::to_string(&wb).unwrap();
        assert!(xml.contains("<workbook"));
        assert!(xml.contains("<sheets>"));
        assert!(xml.contains("<sheet "));
        assert!(xml.contains("name=\"Sheet1\""));
        assert!(xml.contains("sheetId=\"1\""));
    }

    #[test]
    fn test_workbook_optional_fields_not_serialized() {
        let wb = WorkbookXml::default();
        let xml = quick_xml::se::to_string(&wb).unwrap();
        assert!(!xml.contains("fileVersion"));
        assert!(!xml.contains("workbookPr"));
        assert!(!xml.contains("workbookProtection"));
        assert!(!xml.contains("bookViews"));
        assert!(!xml.contains("definedNames"));
        assert!(!xml.contains("calcPr"));
        assert!(!xml.contains("pivotCaches"));
    }

    #[test]
    fn test_workbook_with_all_optional_fields() {
        let wb = WorkbookXml {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            xmlns_r: namespaces::RELATIONSHIPS.to_string(),
            file_version: Some(FileVersion {
                app_name: Some("xl".to_string()),
                last_edited: Some("7".to_string()),
                lowest_edited: Some("7".to_string()),
                rup_build: Some("27425".to_string()),
                ..Default::default()
            }),
            workbook_pr: Some(WorkbookPr {
                date1904: Some(false),
                default_theme_version: Some(166925),
                ..Default::default()
            }),
            book_views: Some(BookViews {
                workbook_views: vec![WorkbookView {
                    x_window: Some(0),
                    y_window: Some(0),
                    window_width: Some(28800),
                    window_height: Some(12210),
                    active_tab: Some(0),
                    ..Default::default()
                }],
            }),
            sheets: Sheets {
                sheets: vec![SheetEntry {
                    name: "Sheet1".to_string(),
                    sheet_id: 1,
                    state: None,
                    r_id: "rId1".to_string(),
                }],
            },
            calc_pr: Some(CalcPr {
                calc_id: Some(191029),
                calc_mode: None,
                full_calc_on_load: None,
                ref_mode: None,
                iterate: None,
                iterate_count: None,
                iterate_delta: None,
                full_precision: None,
                calc_completed: None,
                calc_on_save: None,
                concurrent_calc: None,
                concurrent_manual_count: None,
                force_full_calc: None,
            }),
            ..Default::default()
        };

        let xml = quick_xml::se::to_string(&wb).unwrap();
        let parsed: WorkbookXml = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.file_version.is_some());
        assert!(parsed.workbook_pr.is_some());
        assert!(parsed.book_views.is_some());
        assert!(parsed.calc_pr.is_some());
        assert_eq!(
            parsed.file_version.as_ref().unwrap().app_name,
            Some("xl".to_string())
        );
        assert_eq!(parsed.calc_pr.as_ref().unwrap().calc_id, Some(191029));
    }

    #[test]
    fn test_parse_real_excel_workbook() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
    <sheet name="Sheet2" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#;

        let parsed: WorkbookXml = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(parsed.sheets.sheets.len(), 2);
        assert_eq!(parsed.sheets.sheets[0].name, "Sheet1");
        assert_eq!(parsed.sheets.sheets[0].r_id, "rId1");
        assert_eq!(parsed.sheets.sheets[1].name, "Sheet2");
        assert_eq!(parsed.sheets.sheets[1].r_id, "rId2");
    }

    #[test]
    fn test_multiple_sheets() {
        let wb = WorkbookXml {
            sheets: Sheets {
                sheets: vec![
                    SheetEntry {
                        name: "Data".to_string(),
                        sheet_id: 1,
                        state: None,
                        r_id: "rId1".to_string(),
                    },
                    SheetEntry {
                        name: "Summary".to_string(),
                        sheet_id: 2,
                        state: None,
                        r_id: "rId2".to_string(),
                    },
                    SheetEntry {
                        name: "Hidden".to_string(),
                        sheet_id: 3,
                        state: Some("hidden".to_string()),
                        r_id: "rId3".to_string(),
                    },
                ],
            },
            ..WorkbookXml::default()
        };

        let xml = quick_xml::se::to_string(&wb).unwrap();
        let parsed: WorkbookXml = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.sheets.sheets.len(), 3);
        assert_eq!(parsed.sheets.sheets[2].state, Some("hidden".to_string()));
    }

    #[test]
    fn test_sheet_entry_state_not_serialized_when_none() {
        let entry = SheetEntry {
            name: "Sheet1".to_string(),
            sheet_id: 1,
            state: None,
            r_id: "rId1".to_string(),
        };
        let xml = quick_xml::se::to_string(&entry).unwrap();
        assert!(!xml.contains("state"));
    }

    #[test]
    fn test_extended_workbook_pr_roundtrip() {
        let pr = WorkbookPr {
            date1904: Some(false),
            date_compatibility: Some(true),
            filter_privacy: Some(true),
            default_theme_version: Some(166925),
            show_objects: Some("all".to_string()),
            backup_file: Some(true),
            code_name: Some("ThisWorkbook".to_string()),
            check_compatibility: Some(true),
            auto_compress_pictures: Some(false),
            refresh_all_connections: Some(true),
            save_external_link_values: Some(true),
            update_links: Some("always".to_string()),
            hide_pivot_field_list: Some(false),
            show_pivot_chart_filter: Some(true),
            allow_refresh_query: Some(true),
            publish_items: Some(false),
            show_border_unselected_tables: Some(true),
            prompted_solutions: Some(false),
            show_ink_annotation: Some(true),
        };
        let xml = quick_xml::se::to_string(&pr).unwrap();
        let parsed: WorkbookPr = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(pr, parsed);
        assert!(xml.contains("showObjects=\"all\""));
        assert!(xml.contains("backupFile=\"true\""));
        assert!(xml.contains("codeName=\"ThisWorkbook\""));
        assert!(xml.contains("checkCompatibility=\"true\""));
        assert!(xml.contains("autoCompressPictures=\"false\""));
        assert!(xml.contains("saveExternalLinkValues=\"true\""));
        assert!(xml.contains("updateLinks=\"always\""));
        assert!(xml.contains("hidePivotFieldList=\"false\""));
        assert!(xml.contains("showPivotChartFilter=\"true\""));
        assert!(xml.contains("allowRefreshQuery=\"true\""));
        assert!(xml.contains("publishItems=\"false\""));
        assert!(xml.contains("showBorderUnselectedTables=\"true\""));
        assert!(xml.contains("promptedSolutions=\"false\""));
        assert!(xml.contains("showInkAnnotation=\"true\""));
    }

    #[test]
    fn test_extended_calc_pr_roundtrip() {
        let calc = CalcPr {
            calc_id: Some(191029),
            calc_mode: Some("auto".to_string()),
            full_calc_on_load: Some(true),
            ref_mode: Some("A1".to_string()),
            iterate: Some(true),
            iterate_count: Some(100),
            iterate_delta: Some(0.001),
            full_precision: Some(true),
            calc_completed: Some(true),
            calc_on_save: Some(true),
            concurrent_calc: Some(true),
            concurrent_manual_count: Some(4),
            force_full_calc: Some(false),
        };
        let xml = quick_xml::se::to_string(&calc).unwrap();
        let parsed: CalcPr = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(calc, parsed);
        assert!(xml.contains("refMode=\"A1\""));
        assert!(xml.contains("iterate=\"true\""));
        assert!(xml.contains("iterateCount=\"100\""));
        assert!(xml.contains("iterateDelta=\"0.001\""));
        assert!(xml.contains("fullPrecision=\"true\""));
        assert!(xml.contains("calcCompleted=\"true\""));
        assert!(xml.contains("calcOnSave=\"true\""));
        assert!(xml.contains("concurrentCalc=\"true\""));
        assert!(xml.contains("concurrentManualCount=\"4\""));
        assert!(xml.contains("forceFullCalc=\"false\""));
    }

    #[test]
    fn test_workbook_protection_roundtrip() {
        let prot = WorkbookProtection {
            workbook_password: Some("ABCD".to_string()),
            lock_structure: Some(true),
            lock_windows: Some(false),
            revisions_password: Some("1234".to_string()),
            lock_revision: Some(true),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&prot).unwrap();
        let parsed: WorkbookProtection = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(prot, parsed);
        assert!(xml.contains("workbookPassword=\"ABCD\""));
        assert!(xml.contains("lockStructure=\"true\""));
        assert!(xml.contains("lockWindows=\"false\""));
        assert!(xml.contains("revisionsPassword=\"1234\""));
        assert!(xml.contains("lockRevision=\"true\""));
    }

    #[test]
    fn test_workbook_protection_optional_fields_skipped() {
        let prot = WorkbookProtection {
            lock_structure: Some(true),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&prot).unwrap();
        assert!(!xml.contains("workbookPassword"));
        assert!(xml.contains("lockStructure=\"true\""));
        assert!(!xml.contains("lockWindows"));
        assert!(!xml.contains("revisionsPassword"));
        assert!(!xml.contains("lockRevision"));
    }

    #[test]
    fn test_workbook_xml_with_protection_roundtrip() {
        let wb = WorkbookXml {
            workbook_protection: Some(WorkbookProtection {
                workbook_password: Some("CC23".to_string()),
                lock_structure: Some(true),
                ..Default::default()
            }),
            ..WorkbookXml::default()
        };
        let xml = quick_xml::se::to_string(&wb).unwrap();
        let parsed: WorkbookXml = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.workbook_protection.is_some());
        let prot = parsed.workbook_protection.unwrap();
        assert_eq!(prot.workbook_password, Some("CC23".to_string()));
        assert_eq!(prot.lock_structure, Some(true));
    }

    #[test]
    fn test_workbook_xml_element_order() {
        let wb = WorkbookXml {
            workbook_pr: Some(WorkbookPr {
                date1904: Some(false),
                ..Default::default()
            }),
            workbook_protection: Some(WorkbookProtection {
                lock_structure: Some(true),
                ..Default::default()
            }),
            book_views: Some(BookViews {
                workbook_views: vec![WorkbookView {
                    x_window: Some(0),
                    y_window: Some(0),
                    window_width: Some(28800),
                    window_height: Some(12210),
                    ..Default::default()
                }],
            }),
            ..WorkbookXml::default()
        };
        let xml = quick_xml::se::to_string(&wb).unwrap();
        let pr_pos = xml
            .find("workbookPr")
            .expect("workbookPr should be present");
        let prot_pos = xml
            .find("workbookProtection")
            .expect("workbookProtection should be present");
        let bv_pos = xml.find("bookViews").expect("bookViews should be present");
        assert!(
            pr_pos < prot_pos,
            "workbookPr ({pr_pos}) should come before workbookProtection ({prot_pos})"
        );
        assert!(
            prot_pos < bv_pos,
            "workbookProtection ({prot_pos}) should come before bookViews ({bv_pos})"
        );
    }

    #[test]
    fn defined_name_without_text_reads_as_empty_value() {
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Empty"/><definedName name="Blank">  </definedName><definedName name="Kept">Sheet1!$A$1</definedName></definedNames></workbook>"#;
        let workbook: WorkbookXml = quick_xml::de::from_str(xml).unwrap();
        let names = workbook.defined_names.unwrap().defined_names;
        assert_eq!(names.len(), 3);
        assert_eq!(names[0].value, "");
        assert_eq!(names[1].value.trim(), "");
        assert_eq!(names[2].value, "Sheet1!$A$1");
    }

    /// The document as a tree that ignores what a rewrite may change: attribute
    /// order, boolean spelling and namespace declarations below the root.
    fn tree(xml: &str) -> XmlFragment {
        let mut reader = quick_xml::Reader::from_reader(xml.as_bytes());
        let options = CaptureOptions {
            max_depth: MAX_FRAGMENT_DEPTH,
            keep_whitespace_text: false,
        };
        let mut root = loop {
            if let Event::Start(start) = reader.read_event().unwrap() {
                break crate::raw::capture_fragment(&mut reader, &start, false, 1, options)
                    .unwrap();
            }
        };
        let mut at_root = true;
        root.for_each_mut(&mut |element| {
            if !at_root {
                element
                    .attributes
                    .retain(|(name, _)| !name.starts_with("xmlns"));
            }
            at_root = false;
            for (_, value) in &mut element.attributes {
                match value.as_str() {
                    "true" => *value = "1".to_string(),
                    "false" => *value = "0".to_string(),
                    _ => {}
                }
            }
            element.attributes.sort();
        });
        root
    }

    /// The workbook part of the package fidelity fixture, extended to every
    /// CT_Workbook child and the markup that current Excel versions add.
    const RICH_WORKBOOK: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x15 xr"
 xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
 xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" conformance="transitional">
<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="22228" codeName="{00000000-0000-0000-0000-0000000000C1}"/>
<fileSharing readOnlyRecommended="1" userName="owner"/>
<workbookPr codeName="ThisWorkbook" defaultThemeVersion="166925"/>
<mc:AlternateContent><mc:Choice Requires="x15"><x15ac:absPath url="C:\Reports\" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice></mc:AlternateContent>
<xr:revisionPtr revIDLastSave="0" documentId="8_{00000000-0000-0000-0000-0000000000B1}"/>
<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="aGFzaA==" workbookSaltValue="c2FsdA==" workbookSpinCount="100000" lockWindows="1" revisionsAlgorithmName="SHA-256" revisionsHashValue="cmV2" revisionsSaltValue="c2FsdDI=" revisionsSpinCount="50000" lockRevision="1" workbookPasswordCharacterSet="UTF-16" revisionsPasswordCharacterSet="UTF-8"/>
<bookViews><workbookView xWindow="120" yWindow="60" windowWidth="24000" windowHeight="12000" tabRatio="700" firstSheet="1" activeTab="1" showSheetTabs="0"/><workbookView visibility="hidden" minimized="1" showHorizontalScroll="0" showVerticalScroll="0" autoFilterDateGrouping="0"><extLst><ext uri="{VIEW}"><x15:view kind="a"/></ext></extLst></workbookView></bookViews>
<sheets>
<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Notes" sheetId="2" r:id="rId2"/>
</sheets>
<functionGroups builtInGroupCount="17"><functionGroup name="Reports"/></functionGroups>
<externalReferences><externalReference r:id="rId5"/></externalReferences>
<definedNames>
<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$B$4</definedName>
<definedName name="RunReport" comment="Entry point" description="Builds the report" function="1" vbProcedure="1" functionGroupId="14" shortcutKey="k">Data!$A$1</definedName>
<definedName name="Legacy" customMenu="Menu" help="Topic" statusBar="Working" xlm="1" publishToServer="1" workbookParameter="1">Data!$B$1</definedName>
</definedNames>
<calcPr calcId="191029" iterate="1" iterateCount="50"/>
<oleSize ref="A1:C3"/>
<customWorkbookViews><customWorkbookView name="Review" guid="{00000000-0000-0000-0000-0000000000A1}" maximized="1" windowWidth="1600" windowHeight="900" tabRatio="600" activeSheetId="1"/></customWorkbookViews>
<pivotCaches><pivotCache cacheId="1" r:id="rId10"/></pivotCaches>
<smartTagPr embed="1" show="none"/>
<smartTagTypes><smartTagType namespaceUri="urn:tags" name="place"/></smartTagTypes>
<webPublishing css="0" codePage="1252"/>
<fileRecoveryPr autoRecover="0"/><fileRecoveryPr repairLoad="1"/>
<webPublishObjects count="1"><webPublishObject id="1" divId="a" destinationFile="out.htm"/></webPublishObjects>
<extLst>
<ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}"><x15:slicerCaches xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:slicerCache r:id="rId11"/></x15:slicerCaches></ext>
<ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}"><x15:workbookPr chartTrackingRefBase="1"/></ext>
</extLst>
</workbook>"#;

    #[test]
    fn parsed_workbook_is_rewritten_without_loss_in_schema_order() {
        let workbook = parse_workbook_xml(RICH_WORKBOOK).unwrap();
        let written = quick_xml::se::to_string(&workbook).unwrap();

        assert_eq!(tree(&written), tree(RICH_WORKBOOK));

        let uris: Vec<_> = workbook
            .ext_lst()
            .unwrap()
            .children_named("ext")
            .filter_map(|ext| ext.attr("uri"))
            .collect();
        assert_eq!(
            uris,
            [
                "{46BE6895-7355-4a93-B00E-2C351335B9C9}",
                "{140A7094-0E35-4892-8432-C4D2E57EDEB5}"
            ]
        );

        assert_eq!(parse_workbook_xml(&written).unwrap(), workbook);
    }

    #[test]
    fn content_that_cannot_be_kept_does_not_fail_the_part() {
        use crate::element_budget::{violation, ElementBudgetScope};

        let with_ext = |content: &str| {
            let list = format!("<extLst><ext uri=\"{{X}}\">{content}</ext>");
            RICH_WORKBOOK.replace("<extLst>", &list)
        };
        let depth = MAX_FRAGMENT_DEPTH + 1;
        let deep = with_ext(&format!("{}{}", "<a>".repeat(depth), "</a>".repeat(depth)));
        let typed: WorkbookXml = quick_xml::de::from_str(&deep).unwrap();
        let parsed = parse_workbook_xml(&deep).unwrap();
        assert_eq!(parsed.sheets, typed.sheets);
        assert_eq!(parsed.ext_lst, None);

        let large = with_ext(&"<a/>".repeat(10_000));
        let _scope = ElementBudgetScope::enter(100_000);
        let parsed = parse_workbook_xml(&large).unwrap();
        assert_eq!(parsed.sheets, typed.sheets);
        assert_eq!(parsed.ext_lst, None);
        assert_eq!(violation(), None);
    }

    #[test]
    fn password_hashes_survive_plain_serde() {
        let xml = r#"<workbookProtection lockStructure="true" workbookAlgorithmName="SHA-512" workbookHashValue="aGFzaA==" workbookSaltValue="c2FsdA==" workbookSpinCount="100000"/>"#;
        let protection: WorkbookProtection = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(protection.workbook_spin_count, Some(100_000));
        let written = quick_xml::se::to_string(&protection).unwrap();
        for attribute in [
            "workbookAlgorithmName=\"SHA-512\"",
            "workbookHashValue=\"aGFzaA==\"",
            "workbookSaltValue=\"c2FsdA==\"",
            "workbookSpinCount=\"100000\"",
        ] {
            assert!(written.contains(attribute), "{attribute} in {written}");
        }
    }

    #[test]
    fn prefixed_root_is_rewritten_in_its_own_namespace() {
        let xml = r#"<x:workbook xmlns:x="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><x:sheets><x:sheet name="Data" sheetId="1" rel:id="rId1"/></x:sheets><x:customWorkbookViews><x:customWorkbookView name="Review"/></x:customWorkbookViews></x:workbook>"#;
        let workbook = parse_workbook_xml(xml).unwrap();
        assert_eq!(workbook.sheets.sheets[0].r_id, "rId1");
        assert_eq!(
            workbook.xmlns,
            "http://purl.oclc.org/ooxml/spreadsheetml/main"
        );
        let written = quick_xml::se::to_string(&workbook).unwrap();
        assert!(written.starts_with("<workbook xmlns=\"http://purl.oclc.org/"));
        let views = parse_workbook_xml(&written)
            .unwrap()
            .custom_workbook_views
            .unwrap();
        assert_eq!(views.children_named("customWorkbookView").count(), 1);
    }

    #[test]
    fn undeclared_prefixes_are_not_kept_on_the_root() {
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x15="urn:x15" mc:Ignorable="x15 gone" gone:mark="1"><sheets><sheet name="Data" sheetId="1" id="rId1"/></sheets></workbook>"#;
        let workbook = parse_workbook_xml(xml).unwrap();
        let kept: Vec<(&str, &str)> = workbook
            .extra_attributes
            .iter()
            .map(|(name, value)| (name.as_str(), value.as_str()))
            .collect();
        assert_eq!(
            kept,
            [
                (
                    "xmlns:mc",
                    "http://schemas.openxmlformats.org/markup-compatibility/2006"
                ),
                ("xmlns:x15", "urn:x15"),
                ("mc:Ignorable", "x15"),
            ]
        );
    }

    #[test]
    fn foreign_children_are_written_when_their_anchor_is_gone() {
        let mut workbook = parse_workbook_xml(RICH_WORKBOOK).unwrap();
        workbook.workbook_pr = None;
        let written = quick_xml::se::to_string(&workbook).unwrap();
        let order: Vec<_> = ["<fileSharing", "<mc:Alt", "<xr:rev", "<workbookProtection"]
            .iter()
            .map(|name| written.find(name).unwrap())
            .collect();
        assert!(order.is_sorted(), "{written}");
    }

    #[test]
    fn unreadable_values_of_optional_attributes_read_as_absent() {
        let view: WorkbookView = quick_xml::de::from_str(
            r#"<workbookView tabRatio="60%" firstSheet="-1" showSheetTabs="maybe" activeTab="1"/>"#,
        )
        .unwrap();
        assert_eq!(
            view,
            WorkbookView {
                active_tab: Some(1),
                ..Default::default()
            }
        );
    }
}
