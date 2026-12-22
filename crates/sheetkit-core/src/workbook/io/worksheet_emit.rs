use sheetkit_xml::raw::{XmlFragment, XmlFragmentChild};

use super::*;
use crate::sparkline::{
    preset_colors, preset_with_colors, PresetColor, SparklineConfig, PRESET_COLOR_ELEMENTS,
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
    /// Whether `ext` is this extension; GUIDs compare ASCII case-insensitively.
    fn holds(self, ext: &XmlFragment) -> bool {
        let guid = match self {
            Self::Sparklines => SPARKLINE_EXT_URI,
            Self::PivotSlicers => PIVOT_SLICER_LIST_EXT_URI,
            Self::TableSlicers => TABLE_SLICER_LIST_EXT_URI,
        };
        ext.attr("uri").is_some_and(|uri| {
            uri.to_ascii_lowercase()
                .contains(&guid.to_ascii_lowercase())
        })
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
/// replaced only when it says something else than these, because the captured
/// one can hold settings that the model lacks. A replacement takes the position
/// of the original; a new one is appended.
pub(super) fn merged_extensions(
    worksheet: &WorksheetXml,
    sparklines: Option<&[SparklineConfig]>,
    slicers: &[(String, Option<bool>)],
) -> Option<Vec<XmlFragment>> {
    let captured = worksheet.ext_lst.as_slice();
    let mut replacements: Vec<(OwnedExtension, Option<XmlFragment>)> = Vec::new();
    if let Some(sparklines) = sparklines {
        if captured_sparklines(captured) != sparklines {
            let extension = (!sparklines.is_empty()).then(|| sparkline_extension(sparklines));
            replacements.push((OwnedExtension::Sparklines, extension));
        }
    }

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
        return None;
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
    use sheetkit_xml::raw::{capture_by_rules, CaptureOptions, CaptureRule, NameMatch};

    const RULES: [CaptureRule; 1] = [CaptureRule {
        id: 0,
        parents: &["extLst"],
        name: NameMatch::AnyExcept(&[]),
    }];
    let options = CaptureOptions {
        max_depth: sheetkit_xml::raw::MAX_FRAGMENT_DEPTH,
        keep_whitespace_text: true,
    };
    let captured = capture_by_rules(xml.as_bytes(), &RULES, &[], options, "")
        .map_err(|error| budget_error_or(Error::XmlParse(error.to_string())))?;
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
    let namespace = [("xmlns:x14", sheetkit_xml::namespaces::SLICER_2009)];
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

/// The extension that holds `sparklines`, one group for each.
fn sparkline_extension(sparklines: &[SparklineConfig]) -> XmlFragment {
    let groups = sparklines.iter().map(sparkline_group).collect();
    let namespace = [(
        "xmlns:xm",
        "http://schemas.microsoft.com/office/excel/2006/main",
    )];
    let groups = element("x14:sparklineGroups", &namespace, groups);
    let uri = format!("{{{SPARKLINE_EXT_URI}}}");
    let attributes = [
        ("xmlns:x14", sheetkit_xml::namespaces::SLICER_2009),
        ("uri", uri.as_str()),
    ];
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

/// The style preset that the colors of the sparkline group `group_xml` match
/// exactly.
fn parse_sparkline_style(group_xml: &str) -> Option<u32> {
    let settings = &group_xml[..group_xml.find("<x14:sparklines>")?];
    preset_with_colors(|name, color| {
        let tag = settings
            .split_once(&format!("<x14:{name} "))
            .and_then(|(_, rest)| rest.split_once('>'))
            .map(|(attributes, _)| format!(" {attributes}"));
        let Some(tag) = tag else {
            return false;
        };
        let theme = extract_xml_attr(&tag, "theme");
        let rgb = extract_xml_attr(&tag, "rgb");
        let tint = extract_xml_attr(&tag, "tint").map_or(Some(0.0), |tint| tint.parse().ok());
        match color {
            PresetColor::Theme(index, expected) => {
                let expected = if expected.is_empty() { "0" } else { expected };
                theme.and_then(|theme| theme.parse().ok()) == Some(index)
                    && tint == expected.parse::<f64>().ok()
            }
            PresetColor::Rgb(expected) => {
                theme.is_none()
                    && tint == Some(0.0)
                    && rgb.is_some_and(|rgb| rgb.eq_ignore_ascii_case(expected))
            }
        }
    })
}

/// The sparklines in the captured extension list of a worksheet.
pub(crate) fn captured_sparklines(ext_lst: &[XmlFragment]) -> Vec<SparklineConfig> {
    ext_lst
        .iter()
        .flat_map(|ext| parse_sparklines_from_xml(&ext.to_xml_string()))
        .collect()
}

/// Move the sparklines in the captured extension list `ext_lst` along with a
/// structural edit, which keeps the settings that [`SparklineConfig`] lacks.
/// `data_ranges` and `locations` map each changed reference to its new text.
pub(crate) fn move_captured_sparklines(
    ext_lst: &mut [XmlFragment],
    data_ranges: &HashMap<String, String>,
    locations: &HashMap<String, String>,
) {
    for ext in ext_lst
        .iter_mut()
        .filter(|ext| OwnedExtension::Sparklines.holds(ext))
    {
        ext.for_each_mut(&mut |element| {
            let moved = match element.name.as_str() {
                "xm:f" => data_ranges,
                "xm:sqref" => locations,
                _ => return,
            };
            if let [XmlFragmentChild::Text(text)] = element.children.as_mut_slice() {
                if let Some(reference) = moved.get(text.as_str()) {
                    text.clone_from(reference);
                }
            }
        });
    }
}

/// Parse sparkline configurations from raw worksheet XML content.
pub(crate) fn parse_sparklines_from_xml(xml: &str) -> Vec<SparklineConfig> {
    use crate::sparkline::SparklineType;

    let markup = markup_only(xml);
    let xml = markup.as_ref();
    let mut sparklines = Vec::new();

    // Find all sparklineGroup elements and parse their attributes and children.
    let mut search_from = 0;
    while let Some(group_start) = xml[search_from..].find("<x14:sparklineGroup") {
        let abs_start = search_from + group_start;
        let group_end_tag = "</x14:sparklineGroup>";
        let abs_end = match xml[abs_start..].find(group_end_tag) {
            Some(pos) => abs_start + pos + group_end_tag.len(),
            None => break,
        };
        let group_xml = &xml[abs_start..abs_end];

        // Parse group-level attributes.
        let sparkline_type = extract_xml_attr(group_xml, "type")
            .and_then(|s| SparklineType::parse(&s))
            .unwrap_or_default();
        let markers = extract_xml_bool_attr(group_xml, "markers");
        let high_point = extract_xml_bool_attr(group_xml, "high");
        let low_point = extract_xml_bool_attr(group_xml, "low");
        let first_point = extract_xml_bool_attr(group_xml, "first");
        let last_point = extract_xml_bool_attr(group_xml, "last");
        let negative_points = extract_xml_bool_attr(group_xml, "negative");
        let show_axis = extract_xml_bool_attr(group_xml, "displayXAxis");
        let line_weight =
            extract_xml_attr(group_xml, "lineWeight").and_then(|s| s.parse::<f64>().ok());
        let style = parse_sparkline_style(group_xml);

        // Parse individual sparkline entries within this group.
        let mut sp_from = 0;
        while let Some(sp_start) = group_xml[sp_from..].find("<x14:sparkline>") {
            let sp_abs = sp_from + sp_start;
            let sp_end_tag = "</x14:sparkline>";
            let sp_abs_end = match group_xml[sp_abs..].find(sp_end_tag) {
                Some(pos) => sp_abs + pos + sp_end_tag.len(),
                None => break,
            };
            let sp_xml = &group_xml[sp_abs..sp_abs_end];

            let formula = extract_xml_element(sp_xml, "xm:f").unwrap_or_default();
            let sqref = extract_xml_element(sp_xml, "xm:sqref").unwrap_or_default();

            if !formula.is_empty() && !sqref.is_empty() {
                sparklines.push(SparklineConfig {
                    data_range: formula,
                    location: sqref,
                    sparkline_type: sparkline_type.clone(),
                    markers,
                    high_point,
                    low_point,
                    first_point,
                    last_point,
                    negative_points,
                    show_axis,
                    line_weight,
                    style,
                });
            }
            sp_from = sp_abs_end;
        }
        search_from = abs_end;
    }
    sparklines
}

/// Return `xml` with every comment, CDATA section, processing instruction,
/// and document type declaration overwritten by spaces, so substring
/// searches for tags only see real markup. Byte offsets are preserved.
///
/// Text after a tokenizer error is blanked as well. Borrows the input when
/// it contains no `<!` or `<?` and therefore nothing to blank.
pub(super) fn markup_only(xml: &str) -> std::borrow::Cow<'_, str> {
    use quick_xml::events::Event;

    if !xml.contains("<!") && !xml.contains("<?") {
        return std::borrow::Cow::Borrowed(xml);
    }
    let mut bytes = xml.as_bytes().to_vec();
    let mut reader = quick_xml::Reader::from_str(xml);
    // Text is never decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    reader.config_mut().check_end_names = false;
    while let Ok(start) = usize::try_from(reader.buffer_position()) {
        let event = reader.read_event();
        let end = match &event {
            Ok(Event::Eof) => break,
            Ok(Event::Comment(_) | Event::CData(_) | Event::PI(_) | Event::DocType(_)) => {
                usize::try_from(reader.buffer_position()).unwrap_or(bytes.len())
            }
            Ok(_) => continue,
            Err(_) => bytes.len(),
        };
        if let Some(range) = bytes.get_mut(start..end.min(xml.len())) {
            range.fill(b' ');
        }
        if event.is_err() {
            break;
        }
    }
    std::borrow::Cow::Owned(String::from_utf8(bytes).unwrap_or_default())
}

/// Extract an XML attribute value from an element's opening tag.
///
/// Uses manual search to avoid allocating format strings for patterns.
pub(crate) fn extract_xml_attr(xml: &str, attr: &str) -> Option<String> {
    // Search for ` attr="` or ` attr='` without allocating pattern strings.
    for quote in ['"', '\''] {
        // Build the search target: " attr=" (space + attr name + = + quote)
        let haystack = xml.as_bytes();
        let attr_bytes = attr.as_bytes();
        let mut pos = 0;
        while pos + 1 + attr_bytes.len() + 2 <= haystack.len() {
            if haystack[pos] == b' '
                && haystack[pos + 1..pos + 1 + attr_bytes.len()] == *attr_bytes
                && haystack[pos + 1 + attr_bytes.len()] == b'='
                && haystack[pos + 1 + attr_bytes.len() + 1] == quote as u8
            {
                let val_start = pos + 1 + attr_bytes.len() + 2;
                if let Some(end) = xml[val_start..].find(quote) {
                    return Some(xml[val_start..val_start + end].to_string());
                }
            }
            pos += 1;
        }
    }
    None
}

/// Extract a boolean attribute from an XML element (true for "1" or "true").
pub(crate) fn extract_xml_bool_attr(xml: &str, attr: &str) -> bool {
    extract_xml_attr(xml, attr)
        .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
        .unwrap_or(false)
}

/// Extract the text content of an XML element like `<tag>content</tag>`.
pub(crate) fn extract_xml_element(xml: &str, tag: &str) -> Option<String> {
    let open = format!("<{tag}>");
    let close = format!("</{tag}>");
    let start = xml.find(&open)?;
    let content_start = start + open.len();
    let end = xml[content_start..].find(&close)?;
    let value = &xml[content_start..content_start + end];
    quick_xml::escape::unescape(value)
        .map(|value| value.into_owned())
        .ok()
}
