use std::borrow::Cow;
use std::collections::VecDeque;

use sheetkit_xml::namespaces::SLICER_2009;
use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};

use super::*;
use crate::sparkline::{
    preset_colors, preset_with_colors, PresetColor, SparklineConfig, SparklineType,
    PRESET_COLOR_ELEMENTS,
};

/// GUID of the worksheet extension that holds the sparkline groups.
const SPARKLINE_EXT_URI: &str = "05C60535-1F16-4fd2-B633-F4F36F0B64E0";

/// The worksheet extensions that SheetKit has a model for. A save replaces
/// these when the model changed; every other extension is written back as it
/// was read.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum OwnedExtension {
    Sparklines,
    PivotSlicers,
    TableSlicers,
}

impl OwnedExtension {
    /// Whether `ext` is this extension.
    fn holds(self, ext: &XmlFragment) -> bool {
        let guid = match self {
            Self::Sparklines => SPARKLINE_EXT_URI,
            Self::PivotSlicers => PIVOT_SLICER_LIST_EXT_URI,
            Self::TableSlicers => TABLE_SLICER_LIST_EXT_URI,
        };
        is_extension(ext, guid)
    }

    /// The relationship IDs that this extension names in `list`.
    fn relationship_ids(self, list: &[XmlFragment]) -> HashSet<String> {
        let mut ids = HashSet::new();
        for ext in list.iter().filter(|ext| self.holds(ext)) {
            collect_ids(ext, &mut ids);
        }
        ids
    }
}

/// Whether the whole `uri` of the extension `ext` is `guid`. Braces, letter case
/// and surrounding white space do not matter; a longer identifier that only
/// contains the GUID belongs to someone else.
pub(super) fn is_extension(ext: &XmlFragment, guid: &str) -> bool {
    ext.attr("uri").is_some_and(|uri| {
        let uri = uri.trim();
        let braced = uri
            .strip_prefix('{')
            .and_then(|rest| rest.strip_suffix('}'));
        braced.unwrap_or(uri).eq_ignore_ascii_case(guid)
    })
}

/// Collect every `id` attribute, such as `r:id`, below `fragment`.
fn collect_ids(fragment: &XmlFragment, ids: &mut HashSet<String>) {
    for child in &fragment.children {
        let XmlFragmentChild::Element(element) = child else {
            continue;
        };
        let attributes = element.attributes.iter();
        ids.extend(
            attributes
                .filter(|(name, _)| name.rsplit(':').next() == Some("id"))
                .map(|(_, value)| value.clone()),
        );
        collect_ids(element, ids);
    }
}

/// The extension list to write for `worksheet`, or `None` when the list it was
/// read with is still right.
///
/// `sparklines` are the sheet's current sparklines, `None` while nothing has
/// loaded them. `slicers` holds the relationship ID of each slicer part of the
/// sheet and whether it filters a table. An extension that SheetKit owns is
/// changed only when it says something else than these, because the captured
/// one can hold settings that the model lacks: [`merged_sparklines`] edits the
/// sparklines in place, and a new slicer list takes the position of the
/// original. An extension that did not exist is appended.
pub(super) fn merged_extensions(
    worksheet: &WorksheetXml,
    sparklines: Option<&[SparklineConfig]>,
    slicers: &[(String, Option<bool>)],
) -> Option<Vec<XmlFragment>> {
    let patched =
        sparklines.and_then(|sparklines| merged_sparklines(&worksheet.ext_lst, sparklines));
    let is_patched = patched.is_some();
    let captured = patched.map_or(Cow::Borrowed(worksheet.ext_lst.as_slice()), Cow::Owned);
    let captured = captured.as_ref();
    let mut replacements: Vec<(OwnedExtension, Option<XmlFragment>)> = Vec::new();

    let table_listed = OwnedExtension::TableSlicers.relationship_ids(captured);
    let pivot_listed = OwnedExtension::PivotSlicers.relationship_ids(captured);
    let planned: Vec<(&str, Option<bool>)> = slicers
        .iter()
        .map(|(id, is_table)| (id.as_str(), *is_table))
        .collect();
    let (table_ids, pivot_ids) = partition_slicer_rids(&planned, &table_listed);
    for (kind, ids, listed) in [
        (OwnedExtension::PivotSlicers, pivot_ids, pivot_listed),
        (OwnedExtension::TableSlicers, table_ids, table_listed),
    ] {
        let is_current = if ids.is_empty() {
            // An extension without slicers has no use.
            !captured.iter().any(|ext| kind.holds(ext))
        } else {
            ids.len() == listed.len() && ids.iter().all(|id| listed.contains(*id))
        };
        if !is_current {
            let extension = (!ids.is_empty()).then(|| slicer_extension(kind, &ids));
            replacements.push((kind, extension));
        }
    }
    if replacements.is_empty() {
        return is_patched.then(|| captured.to_vec());
    }

    let mut merged = Vec::with_capacity(captured.len() + replacements.len());
    for ext in captured {
        match replacements.iter_mut().find(|(kind, _)| kind.holds(ext)) {
            Some((_, replacement)) => merged.extend(replacement.take()),
            None => merged.push(ext.clone()),
        }
    }
    merged.extend(
        replacements
            .into_iter()
            .filter_map(|(_, replacement)| replacement),
    );
    Some(merged)
}

/// Whether the slicer extensions in `list` name exactly the slicer parts with
/// the relationship IDs in `slicers`.
pub(super) fn lists_slicers(list: &[XmlFragment], slicers: &[(String, Option<bool>)]) -> bool {
    let mut listed = OwnedExtension::PivotSlicers.relationship_ids(list);
    listed.extend(OwnedExtension::TableSlicers.relationship_ids(list));
    listed.len() == slicers.len() && slicers.iter().all(|(id, _)| listed.contains(id))
}

/// The `ext` children of an `extLst` element given as text.
pub(super) fn parse_extension_list(xml: &str) -> Result<Vec<XmlFragment>> {
    extension_fragments(xml).map_err(|error| budget_error_or(Error::XmlParse(error.to_string())))
}

/// The `ext` elements in the text of a worksheet or of its `extLst`.
fn extension_fragments(xml: &str) -> std::result::Result<Vec<XmlFragment>, quick_xml::DeError> {
    use sheetkit_xml::raw::{capture_by_rules, CaptureOptions, CaptureRule, NameMatch};

    const RULES: [CaptureRule; 2] = [
        CaptureRule {
            id: 0,
            parents: &["extLst"],
            name: NameMatch::AnyExcept(&[]),
        },
        CaptureRule {
            id: 1,
            parents: &["worksheet", "extLst"],
            name: NameMatch::AnyExcept(&[]),
        },
    ];
    let options = CaptureOptions {
        max_depth: sheetkit_xml::raw::MAX_FRAGMENT_DEPTH,
        keep_whitespace_text: true,
    };
    let captured = capture_by_rules(xml.as_bytes(), &RULES, &["sheetData"], options, "")?;
    Ok(captured.into_iter().map(|item| item.fragment).collect())
}

/// An element with the given attributes and child elements.
fn element(name: &str, attributes: &[(&str, &str)], children: Vec<XmlFragment>) -> XmlFragment {
    XmlFragment {
        name: name.to_string(),
        attributes: attributes
            .iter()
            .map(|(name, value)| (name.to_string(), value.to_string()))
            .collect(),
        children: children
            .into_iter()
            .map(XmlFragmentChild::Element)
            .collect(),
    }
}

/// The extension that lists the slicer parts with the relationship IDs `ids`.
fn slicer_extension(kind: OwnedExtension, ids: &[&str]) -> XmlFragment {
    let slicers = ids
        .iter()
        .map(|id| {
            let attributes = [
                ("r:id", *id),
                ("xmlns:r", sheetkit_xml::namespaces::RELATIONSHIPS),
            ];
            element("x14:slicer", &attributes, Vec::new())
        })
        .collect();
    let namespace = [("xmlns:x14", SLICER_2009)];
    let list = element("x14:slicerList", &namespace, slicers);
    if kind == OwnedExtension::TableSlicers {
        let uri = format!("{{{TABLE_SLICER_LIST_EXT_URI}}}");
        let attributes = [
            ("uri", uri.as_str()),
            ("xmlns:x15", sheetkit_xml::namespaces::SLICER_2010),
        ];
        element("ext", &attributes, vec![list])
    } else {
        let uri = format!("{{{PIVOT_SLICER_LIST_EXT_URI}}}");
        element("ext", &[("uri", uri.as_str())], vec![list])
    }
}

/// The `controls` element that lists `controls` as `(shapeId, r:id, name)`;
/// `None` for an empty list.
pub(super) fn controls_xml(controls: &[(usize, String, String)]) -> Option<String> {
    if controls.is_empty() {
        return None;
    }
    let entries = controls
        .iter()
        .map(|(shape_id, id, name)| {
            let shape_id = shape_id.to_string();
            let attributes = [
                ("shapeId", shape_id.as_str()),
                ("r:id", id.as_str()),
                ("name", name.as_str()),
            ];
            element("control", &attributes, Vec::new())
        })
        .collect();
    Some(element("controls", &[], entries).to_xml_string())
}

/// Parse the `(shapeId, r:id, name)` control entries of retained worksheet
/// XML with the event reader, so values are unescaped exactly once and
/// markup inside comments or CDATA is ignored.
pub(super) fn parse_worksheet_control_entries(xml: &str) -> Result<Vec<(usize, String, String)>> {
    parse_worksheet_control_entries_reader(xml.as_bytes())
}

pub(super) fn parse_worksheet_control_entries_reader<R: std::io::BufRead>(
    reader: R,
) -> Result<Vec<(usize, String, String)>> {
    let mut reader = quick_xml::Reader::from_reader(reader);
    // Text is not decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    let mut buffer = Vec::with_capacity(4096);
    let mut entries = Vec::new();
    loop {
        buffer.clear();
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| Error::XmlParse(error.to_string()))?;
        match event {
            quick_xml::events::Event::Start(element) | quick_xml::events::Event::Empty(element)
                if element.local_name().as_ref() == "control" =>
            {
                let mut shape_id = None;
                let mut relationship_id = None;
                let mut name = None;
                for attribute in element.attributes() {
                    let attribute =
                        attribute.map_err(|error| Error::XmlParse(error.to_string()))?;
                    let value = quick_xml::escape::unescape(&attribute.value)
                        .map_err(|error| Error::XmlParse(error.to_string()))?
                        .into_owned();
                    match attribute.key.local_name().as_ref().as_bytes() {
                        b"shapeId" => shape_id = value.parse::<usize>().ok(),
                        b"id" => relationship_id = Some(value),
                        b"name" => name = Some(value),
                        _ => {}
                    }
                }
                if let (Some(shape_id), Some(relationship_id), Some(name)) =
                    (shape_id, relationship_id, name)
                {
                    entries.push((shape_id, relationship_id, name));
                }
            }
            quick_xml::events::Event::Eof => break,
            _ => {}
        }
    }
    Ok(entries)
}

/// Workbook extension listing pivot-table slicer caches (`x14:slicerCaches`).
pub(super) const PIVOT_SLICER_CACHES_EXT_URI: &str = "BBE1A952-AA13-448E-AADC-164F8A28A991";
/// Workbook extension listing table slicer caches (`x15:slicerCaches`).
pub(super) const TABLE_SLICER_CACHES_EXT_URI: &str = "46BE6895-7355-4a93-B00E-2C351335B9C9";
/// Worksheet extension listing pivot-table slicer parts.
const PIVOT_SLICER_LIST_EXT_URI: &str = "A8765BA9-456A-4DAB-B4F3-ACF838C121DE";
/// Worksheet extension listing table slicer parts.
const TABLE_SLICER_LIST_EXT_URI: &str = "3A4CF648-6AED-40f4-86FF-DC5316D8AED3";

/// Split slicer relationship IDs into (table-backed, pivot-backed) lists.
///
/// Entries with unknown backing keep the extension the source file listed
/// them under (`table_listed` holds the IDs the source table-slicer
/// extension referenced) and default to pivot-backed.
pub(super) fn partition_slicer_rids<'a>(
    rids: &[(&'a str, Option<bool>)],
    table_listed: &HashSet<String>,
) -> (Vec<&'a str>, Vec<&'a str>) {
    let mut table = Vec::new();
    let mut pivot = Vec::new();
    for (rid, backing) in rids {
        let is_table = backing.unwrap_or_else(|| table_listed.contains(*rid));
        if is_table {
            table.push(*rid);
        } else {
            pivot.push(*rid);
        }
    }
    (table, pivot)
}

/// Index of slicer cache parts and names that are backed by a table.
pub(super) struct TableSlicerIndex {
    cache_paths: HashMap<String, bool>,
    table_cache_names: HashSet<String>,
    parsed_cache_names: HashSet<String>,
    slicer_parts: HashMap<String, Vec<String>>,
}

impl TableSlicerIndex {
    /// `Some(true)` for a table-backed cache part, `Some(false)` for a
    /// pivot-backed one, `None` when the part was not parsed.
    pub(super) fn cache_is_table(&self, path: &str) -> Option<bool> {
        self.cache_paths.get(path).copied()
    }

    /// Whether any slicer in the part references a table-backed cache, or
    /// `None` when the part was not parsed.
    pub(super) fn slicer_part_is_table(&self, path: &str) -> Option<bool> {
        let caches = self.slicer_parts.get(path)?;
        if caches
            .iter()
            .any(|cache| self.table_cache_names.contains(cache))
        {
            return Some(true);
        }
        // Only classify as pivot-backed when every referenced cache was
        // actually parsed; an unparsable cache keeps the source listing.
        caches
            .iter()
            .all(|cache| self.parsed_cache_names.contains(cache))
            .then_some(false)
    }
}

impl Workbook {
    /// Take the sparkline that comes at `position` among those equal to
    /// `removed` out of the extension list a sheet was read with, if there is one.
    pub(in crate::workbook) fn remove_captured_sparkline(
        &mut self,
        sheet_idx: usize,
        removed: &SparklineConfig,
        position: usize,
    ) -> Result<()> {
        let worksheet = self.worksheet_mut_by_index(sheet_idx)?;
        let mut equal = 0;
        let location = Some(removed.location.as_str());
        retain_sparklines(&mut worksheet.ext_lst, location, &mut |sparkline| {
            if sparkline != removed {
                return true;
            }
            equal += 1;
            equal != position + 1
        });
        Ok(())
    }

    /// Build the table/pivot classification of every parsed or deferred
    /// slicer and slicer cache part.
    pub(super) fn table_slicer_index(&self) -> TableSlicerIndex {
        use crate::workbook::aux::AuxCategory;

        let mut index = TableSlicerIndex {
            cache_paths: HashMap::new(),
            table_cache_names: HashSet::new(),
            parsed_cache_names: HashSet::new(),
            slicer_parts: HashMap::new(),
        };
        let mut add_cache = |path: &str, cache: &sheetkit_xml::slicer::SlicerCacheDefinition| {
            let is_table = cache.table_slicer_cache.is_some();
            index.cache_paths.insert(path.to_string(), is_table);
            index.parsed_cache_names.insert(cache.name.clone());
            if is_table {
                index.table_cache_names.insert(cache.name.clone());
            }
        };
        for (path, cache) in &self.slicer_caches {
            add_cache(path, cache);
        }
        for (path, bytes) in self
            .deferred_parts
            .entries(AuxCategory::SlicerCaches)
            .unwrap_or_default()
        {
            if let Some(cache) = std::str::from_utf8(bytes)
                .ok()
                .and_then(sheetkit_xml::slicer::parse_slicer_cache)
            {
                add_cache(path, &cache);
            }
        }
        for (path, defs) in &self.slicer_defs {
            index.slicer_parts.insert(
                path.clone(),
                defs.slicers.iter().map(|s| s.cache.clone()).collect(),
            );
        }
        for (path, bytes) in self
            .deferred_parts
            .entries(AuxCategory::Slicers)
            .unwrap_or_default()
        {
            if let Some(defs) = std::str::from_utf8(bytes)
                .ok()
                .and_then(|xml| xml_from_str::<sheetkit_xml::slicer::SlicerDefinitions>(xml).ok())
            {
                index.slicer_parts.insert(
                    path.clone(),
                    defs.slicers.into_iter().map(|s| s.cache).collect(),
                );
            }
        }
        index
    }
}

/// The extension list `captured` with exactly the sparklines `current`, or
/// `None` when it has them already.
///
/// Sparklines that are not in `current` go away, with their group once it is
/// empty, and each new one gets a group of its own. All other groups stay as
/// they are.
fn merged_sparklines(
    captured: &[XmlFragment],
    current: &[SparklineConfig],
) -> Option<Vec<XmlFragment>> {
    if captured_sparklines(captured) == current {
        return None;
    }
    let mut list = captured.to_vec();
    let mut added: VecDeque<&SparklineConfig> = current.iter().collect();
    retain_sparklines(&mut list, None, &mut |sparkline| {
        let position = added.iter().position(|current| *current == sparkline);
        position
            .and_then(|position| added.remove(position))
            .is_some()
    });
    if added.is_empty() {
        return Some(list);
    }

    let mut extensions = list.iter_mut();
    let extension = extensions.find(|ext| OwnedExtension::Sparklines.holds(ext));
    let groups = extension.and_then(|ext| {
        let namespaces = [(X14_PREFIX, SLICER_2009), (XM_PREFIX, EXCEL_MAIN)];
        let declared: Vec<bool> = namespaces
            .iter()
            .map(|(prefix, uri)| declares(ext, prefix, uri))
            .collect();
        let groups = child_mut(ext, "sparklineGroups")?;
        // What the elements around the new groups do not declare already.
        let missing: Vec<(&str, &str)> = namespaces
            .into_iter()
            .zip(declared)
            .filter(|((prefix, uri), declared)| match groups.attr(prefix) {
                Some(inner) => inner != *uri,
                None => !declared,
            })
            .map(|(namespace, _)| namespace)
            .collect();
        Some((groups, missing))
    });
    match groups {
        Some((groups, missing)) => {
            groups.children.extend(added.into_iter().map(|sparkline| {
                let mut group = sparkline_group(sparkline);
                for (prefix, uri) in &missing {
                    group.set_attr(prefix, uri.to_string());
                }
                XmlFragmentChild::Element(group)
            }));
        }
        None => list.push(sparkline_extension(added)),
    }
    Some(list)
}

/// Namespace declarations of the prefixes that written sparklines use.
const X14_PREFIX: &str = "xmlns:x14";
const XM_PREFIX: &str = "xmlns:xm";
/// Namespace of the `f` and `sqref` elements of a sparkline.
const EXCEL_MAIN: &str = "http://schemas.microsoft.com/office/excel/2006/main";

/// Whether `element` declares the namespace `uri` with the attribute `prefix`.
fn declares(element: &XmlFragment, prefix: &str, uri: &str) -> bool {
    element.attr(prefix) == Some(uri)
}

/// The first child element of `element` with this local name.
fn child_mut<'a>(element: &'a mut XmlFragment, local: &str) -> Option<&'a mut XmlFragment> {
    element.children.iter_mut().find_map(|child| match child {
        XmlFragmentChild::Element(child) if child.local_name() == local => Some(child),
        _ => None,
    })
}

/// Remove the sparklines of an extension list that `keep` rejects. A group, a
/// list of groups and an extension go away with the last sparkline in them.
/// `keep` is called once for each one that [`captured_sparklines`] returns, in
/// that order. With `location`, only the sparklines in this cell are read, and all
/// others stay.
fn retain_sparklines(
    list: &mut Vec<XmlFragment>,
    location: Option<&str>,
    keep: &mut dyn FnMut(&SparklineConfig) -> bool,
) {
    let is_wanted =
        |sparkline: &XmlFragment| location.is_none_or(|cell| has_location(sparkline, cell));
    list.retain_mut(|ext| {
        retain_children(ext, "sparklineGroups", &mut |groups| {
            retain_children(groups, "sparklineGroup", &mut |group| {
                let has_wanted = group
                    .children_named("sparklines")
                    .any(|list| list.children_named("sparkline").any(is_wanted));
                if !has_wanted {
                    return true;
                }
                let settings = group_settings(group);
                retain_children(group, "sparklines", &mut |sparklines| {
                    retain_children(sparklines, "sparkline", &mut |sparkline| {
                        if !is_wanted(sparkline) {
                            return true;
                        }
                        sparkline_config(&settings, sparkline).is_none_or(|config| keep(&config))
                    })
                })
            })
        })
    });
}

/// Whether the `sparkline` element stands in `cell`, without a copy of its text.
fn has_location(sparkline: &XmlFragment, cell: &str) -> bool {
    let Some(location) = sparkline.children_named("sqref").next() else {
        return false;
    };
    let mut rest = Some(cell);
    for child in &location.children {
        if let XmlFragmentChild::Text(text) = child {
            rest = rest.and_then(|rest| rest.strip_prefix(text.as_str()));
        }
    }
    rest == Some("")
}

/// Remove the children named `local` that `keep` rejects. Returns whether
/// `parent` still has a use: none was removed, or another one is left.
fn retain_children(
    parent: &mut XmlFragment,
    local: &str,
    keep: &mut dyn FnMut(&mut XmlFragment) -> bool,
) -> bool {
    let before = parent.children.len();
    parent.children.retain_mut(|child| match child {
        XmlFragmentChild::Element(element) if element.local_name() == local => keep(element),
        _ => true,
    });
    parent.children.len() == before || parent.children_named(local).next().is_some()
}

/// The extension that holds `sparklines`, one group for each.
fn sparkline_extension<'a>(
    sparklines: impl IntoIterator<Item = &'a SparklineConfig>,
) -> XmlFragment {
    let groups = sparklines.into_iter().map(sparkline_group).collect();
    let groups = element("x14:sparklineGroups", &[(XM_PREFIX, EXCEL_MAIN)], groups);
    let uri = format!("{{{SPARKLINE_EXT_URI}}}");
    let attributes = [(X14_PREFIX, SLICER_2009), ("uri", uri.as_str())];
    element("ext", &attributes, vec![groups])
}

fn sparkline_group(config: &SparklineConfig) -> XmlFragment {
    let group = crate::sparkline::config_to_xml_group(config);
    let line_weight = group.line_weight.map(|weight| weight.to_string());
    let flags = [
        ("markers", group.markers),
        ("high", group.high),
        ("low", group.low),
        ("first", group.first),
        ("last", group.last),
        ("negative", group.negative),
        ("displayXAxis", group.display_x_axis),
    ];
    let mut attributes = Vec::new();
    attributes.extend(group.sparkline_type.as_deref().map(|kind| ("type", kind)));
    attributes.extend(
        flags
            .into_iter()
            .filter(|(_, flag)| *flag == Some(true))
            .map(|(name, _)| (name, "1")),
    );
    attributes.extend(line_weight.as_deref().map(|weight| ("lineWeight", weight)));
    let text = |name: &str, value: &str| {
        let mut element = element(name, &[], Vec::new());
        element
            .children
            .push(XmlFragmentChild::Text(value.to_string()));
        element
    };
    let sparklines = group
        .sparklines
        .items
        .iter()
        .map(|item| {
            let children = vec![text("xm:f", &item.formula), text("xm:sqref", &item.sqref)];
            element("x14:sparkline", &[], children)
        })
        .collect();
    let mut children = config.style.map_or_else(Vec::new, preset_color_elements);
    children.push(element("x14:sparklines", &[], sparklines));
    element("x14:sparklineGroup", &attributes, children)
}

/// The color children of a sparkline group with the style preset `style`.
fn preset_color_elements(style: u32) -> Vec<XmlFragment> {
    let Some(colors) = preset_colors(style) else {
        return Vec::new();
    };
    let mut elements: Vec<XmlFragment> = PRESET_COLOR_ELEMENTS
        .iter()
        .zip(colors)
        .map(|(name, color)| {
            let name = format!("x14:{name}");
            match color {
                PresetColor::Theme(index, tint) => {
                    let index = index.to_string();
                    let mut attributes = vec![("theme", index.as_str())];
                    if !tint.is_empty() {
                        attributes.push(("tint", tint));
                    }
                    element(&name, &attributes, Vec::new())
                }
                PresetColor::Rgb(rgb) => element(&name, &[("rgb", rgb)], Vec::new()),
            }
        })
        .collect();
    // Every preset draws a black axis; `colorAxis` follows `colorNegative`.
    elements.insert(
        2,
        element("x14:colorAxis", &[("rgb", "FF000000")], Vec::new()),
    );
    elements
}

/// The style preset that the colors of the sparkline group `group` match
/// exactly.
fn sparkline_style(group: &XmlFragment) -> Option<u32> {
    preset_with_colors(|name, color| {
        let Some(element) = group.children_named(name).next() else {
            return false;
        };
        let theme = element.attr("theme");
        let tint = element
            .attr("tint")
            .map_or(Some(0.0), |tint| tint.parse().ok());
        match color {
            PresetColor::Theme(index, expected) => {
                let expected = if expected.is_empty() { "0" } else { expected };
                theme.and_then(|theme| theme.parse().ok()) == Some(index)
                    && tint == expected.parse::<f64>().ok()
            }
            PresetColor::Rgb(expected) => {
                let rgb = element.attr("rgb");
                theme.is_none()
                    && tint == Some(0.0)
                    && rgb.is_some_and(|rgb| rgb.eq_ignore_ascii_case(expected))
            }
        }
    })
}

/// The settings of the sparkline group `group`, without a range and location.
fn group_settings(group: &XmlFragment) -> SparklineConfig {
    let flag = |name: &str| {
        group
            .attr(name)
            .is_some_and(|value| value == "1" || value.eq_ignore_ascii_case("true"))
    };
    SparklineConfig {
        sparkline_type: group
            .attr("type")
            .and_then(SparklineType::parse)
            .unwrap_or_default(),
        markers: flag("markers"),
        high_point: flag("high"),
        low_point: flag("low"),
        first_point: flag("first"),
        last_point: flag("last"),
        negative_points: flag("negative"),
        show_axis: flag("displayXAxis"),
        line_weight: group.attr("lineWeight").and_then(|text| text.parse().ok()),
        style: sparkline_style(group),
        ..SparklineConfig::new("", "")
    }
}

/// The sparkline `element` of a group with `settings`; `None` when it has no
/// data range or no location.
fn sparkline_config(settings: &SparklineConfig, element: &XmlFragment) -> Option<SparklineConfig> {
    #[cfg(test)]
    tests::READ_SPARKLINES.with(|read| read.set(read.get() + 1));
    let text = |name: &str| {
        let element = element.children_named(name).next()?;
        let parts = element.children.iter().filter_map(|child| match child {
            XmlFragmentChild::Text(text) => Some(text.as_str()),
            XmlFragmentChild::Element(_) => None,
        });
        Some(parts.collect::<String>()).filter(|text| !text.is_empty())
    };
    Some(SparklineConfig {
        data_range: text("f")?,
        location: text("sqref")?,
        ..settings.clone()
    })
}

/// The sparklines in the captured extension list of a worksheet.
pub(crate) fn captured_sparklines(ext_lst: &[XmlFragment]) -> Vec<SparklineConfig> {
    let groups = ext_lst
        .iter()
        .flat_map(|ext| ext.children_named("sparklineGroups"))
        .flat_map(|groups| groups.children_named("sparklineGroup"));
    let mut sparklines = Vec::new();
    for group in groups {
        let settings = group_settings(group);
        let elements = group
            .children_named("sparklines")
            .flat_map(|list| list.children_named("sparkline"));
        sparklines.extend(elements.filter_map(|element| sparkline_config(&settings, element)));
    }
    sparklines
}

/// The sparklines in the text of a worksheet or of its `extLst`; none when it is
/// not well-formed.
pub(crate) fn parse_sparklines_from_xml(xml: &str) -> Vec<SparklineConfig> {
    if !xml.contains("sparklineGroup") {
        return Vec::new();
    }
    extension_fragments(xml).map_or_else(|_| Vec::new(), |list| captured_sparklines(&list))
}

#[cfg(test)]
mod tests {
    use super::*;

    thread_local! {
        /// How many stored sparklines this thread has read.
        pub(super) static READ_SPARKLINES: std::cell::Cell<usize> =
            const { std::cell::Cell::new(0) };
    }

    #[test]
    fn an_extension_is_identified_by_its_whole_uri() {
        let guid = SPARKLINE_EXT_URI;
        let holds = |uri: &str| is_extension(&element("ext", &[("uri", uri)], Vec::new()), guid);
        let lower = guid.to_ascii_lowercase();
        for uri in [
            guid,
            &lower,
            &format!("{{{guid}}}"),
            &format!(" {{{lower}}} "),
        ] {
            assert!(holds(uri), "{uri}");
        }
        for uri in [
            "",
            "{}",
            &format!("{{{guid}"),
            &format!("{guid}}}"),
            &format!("{{{guid}}}1"),
            &format!("urn:vendor:{guid}"),
        ] {
            assert!(!holds(uri), "{uri}");
        }
        assert!(!is_extension(&element("ext", &[], Vec::new()), guid));
    }

    #[test]
    fn removing_a_sparkline_reads_only_those_in_its_cell() {
        let mut workbook = Workbook::new();
        for row in 1..=20 {
            let sparkline = SparklineConfig::new("Sheet1!A1:A9", &format!("D{row}"));
            workbook.add_sparkline("Sheet1", &sparkline).unwrap();
        }
        let bytes = workbook.save_to_buffer().unwrap();
        let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
        // The first removal reads all of them.
        workbook.remove_sparkline("Sheet1", "D20").unwrap();
        let read = || READ_SPARKLINES.with(std::cell::Cell::get);
        let before = read();
        for row in 1..=15 {
            let cell = format!("D{row}");
            workbook.remove_sparkline("Sheet1", &cell).unwrap();
        }
        assert_eq!(read() - before, 15);
        let saved = workbook.save_to_buffer().unwrap();
        let sparklines = Workbook::open_from_buffer(&saved)
            .unwrap()
            .get_sparklines("Sheet1")
            .unwrap();
        let cells: Vec<&str> = sparklines
            .iter()
            .map(|sparkline| sparkline.location.as_str())
            .collect();
        assert_eq!(cells, ["D16", "D17", "D18", "D19"]);
    }
}
