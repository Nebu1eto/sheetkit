use super::*;

/// Serialize a worksheet with optional sparklines and legacy drawing injected
/// via string manipulation, avoiding a full WorksheetXml clone.
pub(crate) fn serialize_worksheet_with_extras(
    ws: &WorksheetXml,
    sparklines: &[crate::sparkline::SparklineConfig],
    legacy_drawing_rid: Option<&str>,
) -> Result<String> {
    let body = worksheet_body(ws)?;

    let closing = "</worksheet>";
    let ext_xml = if sparklines.is_empty() {
        String::new()
    } else {
        build_sparkline_ext_xml(sparklines)
    };
    let legacy_xml = if let Some(rid) = legacy_drawing_rid {
        format!("<legacyDrawing r:id=\"{rid}\"/>")
    } else {
        String::new()
    };

    if let Some(pos) = body.rfind(closing) {
        // If injecting a legacy drawing, strip any existing one from the serde output
        // to avoid duplicates (the original ws.legacy_drawing may already be set).
        let body_prefix = &body[..pos];
        let stripped;
        let prefix = if !legacy_xml.is_empty() {
            if let Some(ld_start) = body_prefix.find("<legacyDrawing ") {
                // Find the end of the self-closing element.
                let ld_end = body_prefix[ld_start..]
                    .find("/>")
                    .map(|e| ld_start + e + 2)
                    .unwrap_or(ld_start);
                stripped = format!("{}{}", &body_prefix[..ld_start], &body_prefix[ld_end..]);
                stripped.as_str()
            } else {
                body_prefix
            }
        } else {
            body_prefix
        };

        let extra_len = ext_xml.len() + legacy_xml.len();
        let mut result = String::with_capacity(XML_DECLARATION.len() + 1 + body.len() + extra_len);
        result.push_str(XML_DECLARATION);
        result.push('\n');
        // Clean owners bypass this helper through raw passthrough. Dirty
        // owners are rebuilt in worksheet schema order without raw merging.
        if !legacy_xml.is_empty() {
            if let Some(table_parts_start) = prefix.find("<tableParts") {
                result.push_str(&prefix[..table_parts_start]);
                result.push_str(&legacy_xml);
                result.push_str(&prefix[table_parts_start..]);
            } else {
                result.push_str(prefix);
                result.push_str(&legacy_xml);
            }
        } else {
            result.push_str(prefix);
        }
        result.push_str(&ext_xml);
        result.push_str(closing);
        Ok(result)
    } else {
        Ok(format!("{XML_DECLARATION}\n{body}"))
    }
}

pub(super) fn serialize_worksheet_with_slicer_extras(
    ws: &WorksheetXml,
    sparklines: &[crate::sparkline::SparklineConfig],
    legacy_drawing_rid: Option<&str>,
    raw_sheet: Option<&[u8]>,
    slicer_rids: &[(&str, Option<bool>)],
    controls: &[(usize, String, String)],
    controls_dirty: bool,
) -> Result<String> {
    let mut xml = serialize_worksheet_with_extras(ws, sparklines, legacy_drawing_rid)?;
    if controls_dirty {
        xml = replace_worksheet_controls(xml, controls)?;
    }
    if slicer_rids.is_empty() {
        // Sparkline groups carry a broad set of optional style, color, and
        // axis children which the public configuration does not model. When
        // a structural edit has patched the retained worksheet XML, prefer
        // that original extension list over rebuilding a reduced group.
        if let Some(raw_xml) = raw_sheet.and_then(|bytes| std::str::from_utf8(bytes).ok()) {
            let raw_sparklines = parse_sparklines_from_xml(raw_xml);
            if raw_sparklines.as_slice() == sparklines {
                if let Some(raw_ext) = find_extension_list(raw_xml)
                    .and_then(|layout| raw_xml.get(layout.contents))
                    .filter(|contents| contents.contains("sparklineGroups"))
                {
                    xml = remove_extension_list(xml);
                    let closing = "</worksheet>";
                    let position = xml.rfind(closing).ok_or_else(|| {
                        Error::XmlParse("worksheet closing tag missing".to_string())
                    })?;
                    xml.insert_str(position, &format!("<extLst>{raw_ext}</extLst>"));
                }
            }
        }
        return Ok(xml);
    }
    let generated_entries = ext_list_contents(&xml).unwrap_or_default();
    xml = remove_extension_list(xml);
    let raw_layout = raw_sheet
        .and_then(|bytes| std::str::from_utf8(bytes).ok())
        .and_then(|raw| find_extension_list(raw).map(|layout| (raw, layout)));
    let table_listed = raw_layout
        .as_ref()
        .map(|(raw, layout)| extension_relationship_ids(raw, layout, TABLE_SLICER_LIST_EXT_URI))
        .unwrap_or_default();
    let (table_rids, pivot_rids) = partition_slicer_rids(slicer_rids, &table_listed);
    let raw_entries = raw_layout
        .map(|(raw, layout)| {
            retained_extensions(
                raw,
                &layout,
                &[
                    PIVOT_SLICER_LIST_EXT_URI,
                    TABLE_SLICER_LIST_EXT_URI,
                    "05C60535-1F16-4fd2-B633-F4F36F0B64E0",
                ],
            )
        })
        .unwrap_or_default();
    let entries = format!("{raw_entries}{generated_entries}");
    let slicer_list = |rids: &[&str]| {
        let slicers = rids
            .iter()
            .map(|rid| {
                format!(
                    "<x14:slicer r:id=\"{}\" xmlns:r=\"{}\"/>",
                    quick_xml::escape::escape(*rid),
                    sheetkit_xml::namespaces::RELATIONSHIPS,
                )
            })
            .collect::<String>();
        format!(
            "<x14:slicerList xmlns:x14=\"{}\">{slicers}</x14:slicerList>",
            sheetkit_xml::namespaces::SLICER_2009
        )
    };
    let mut slicer_entries = String::new();
    if !pivot_rids.is_empty() {
        slicer_entries.push_str(&format!(
            "<ext uri=\"{{{PIVOT_SLICER_LIST_EXT_URI}}}\">{}</ext>",
            slicer_list(&pivot_rids)
        ));
    }
    if !table_rids.is_empty() {
        slicer_entries.push_str(&format!(
            "<ext uri=\"{{{TABLE_SLICER_LIST_EXT_URI}}}\" xmlns:x15=\"{}\">{}</ext>",
            sheetkit_xml::namespaces::SLICER_2010,
            slicer_list(&table_rids)
        ));
    }
    let extension = format!("<extLst>{entries}{slicer_entries}</extLst>");
    let closing = "</worksheet>";
    let position = xml
        .rfind(closing)
        .ok_or_else(|| Error::XmlParse("worksheet closing tag missing".to_string()))?;
    xml.insert_str(position, &extension);
    Ok(xml)
}

pub(super) fn replace_worksheet_controls(
    mut xml: String,
    controls: &[(usize, String, String)],
) -> Result<String> {
    if let Some(start) = xml.find("<controls") {
        let end = xml[start..]
            .find("</controls>")
            .map(|offset| start + offset + "</controls>".len())
            .ok_or_else(|| Error::XmlParse("worksheet controls closing tag missing".to_string()))?;
        xml.replace_range(start..end, "");
    }
    if controls.is_empty() {
        return Ok(xml);
    }

    let entries = controls
        .iter()
        .map(|(shape_id, rid, name)| {
            format!(
                "<control shapeId=\"{shape_id}\" r:id=\"{}\" name=\"{}\"/>",
                quick_xml::escape::escape(rid),
                quick_xml::escape::escape(name),
            )
        })
        .collect::<String>();
    let controls_xml = format!("<controls>{entries}</controls>");
    let position = xml
        .find("<tableParts")
        .or_else(|| xml.find("<extLst"))
        .or_else(|| xml.rfind("</worksheet>"))
        .ok_or_else(|| Error::XmlParse("worksheet closing tag missing".to_string()))?;
    xml.insert_str(position, &controls_xml);
    Ok(xml)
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

/// Register `content_type` for a part that SheetKit writes. Every other
/// Override whose part name matches `part_name` under ASCII case folding is
/// removed, so an entry read from the file can neither decide nor duplicate
/// the type of the part. An existing exact entry keeps its position.
pub(super) fn register_owned_override(
    content_types: &mut ContentTypes,
    part_name: &str,
    content_type: &str,
) {
    let mut present = false;
    content_types.overrides.retain(|entry| {
        if !entry.part_name.eq_ignore_ascii_case(part_name) {
            return true;
        }
        let keep = !present && entry.part_name == part_name && entry.content_type == content_type;
        present |= keep;
        keep
    });
    if !present {
        content_types.overrides.push(ContentTypeOverride {
            part_name: part_name.to_string(),
            content_type: content_type.to_string(),
        });
    }
}

/// Keep one content-type entry per part name and per extension, compared
/// ASCII case-insensitively as OPC requires; duplicates are forbidden.
///
/// In each group of Overrides the last entry whose part name is exactly a
/// part written by this save wins, otherwise the last entry. SheetKit
/// appends its own registrations after the entries read from the file, so
/// the type of a part SheetKit adds is not decided by a template entry. In
/// each group of Defaults the last entry wins. Input without duplicates is
/// left unchanged.
pub(super) fn drop_conflicting_content_types(
    content_types: &mut ContentTypes,
    generated_paths: &HashSet<String>,
    preserved_paths: &HashSet<String>,
) {
    let override_keys: Vec<String> = content_types
        .overrides
        .iter()
        .map(|entry| entry.part_name.trim_start_matches('/').to_ascii_lowercase())
        .collect();
    let mut winners: HashMap<&str, (usize, bool)> = HashMap::with_capacity(override_keys.len());
    for (index, (entry, key)) in content_types
        .overrides
        .iter()
        .zip(&override_keys)
        .enumerate()
    {
        let path = entry.part_name.trim_start_matches('/');
        let written = generated_paths.contains(path) || preserved_paths.contains(path);
        let winner = winners.entry(key).or_insert((index, written));
        if written || !winner.1 {
            *winner = (index, written);
        }
    }
    if winners.len() != override_keys.len() {
        let mut keep = override_keys
            .iter()
            .enumerate()
            .map(|(index, key)| winners[key.as_str()].0 == index);
        content_types
            .overrides
            .retain(|_| keep.next().unwrap_or(true));
    }

    let default_keys: Vec<String> = content_types
        .defaults
        .iter()
        .map(|entry| entry.extension.to_ascii_lowercase())
        .collect();
    let mut last: HashMap<&str, usize> = HashMap::with_capacity(default_keys.len());
    for (index, key) in default_keys.iter().enumerate() {
        last.insert(key, index);
    }
    if last.len() != default_keys.len() {
        let mut keep = default_keys
            .iter()
            .enumerate()
            .map(|(index, key)| last[key.as_str()] == index);
        content_types
            .defaults
            .retain(|_| keep.next().unwrap_or(true));
    }
}

pub(super) fn next_control_property_path(existing: &HashSet<String>) -> String {
    let mut number = 1usize;
    loop {
        let candidate = format!("xl/ctrlProps/ctrlProp{number}.xml");
        if !existing.contains(&candidate) && !existing.contains(&candidate.to_ascii_lowercase()) {
            return candidate;
        }
        number += 1;
    }
}

pub(super) fn next_numbered_package_path(
    existing: &HashSet<String>,
    prefix: &str,
    suffix: &str,
) -> String {
    let mut number = 1usize;
    loop {
        let candidate = format!("{prefix}{number}{suffix}");
        if !existing.contains(&candidate) && !existing.contains(&candidate.to_ascii_lowercase()) {
            return candidate;
        }
        number += 1;
    }
}

pub(super) fn serialize_workbook_with_slicer_extensions(
    workbook: &WorkbookXml,
    raw_workbook: Option<&[u8]>,
    slicer_cache_rids: &[(&str, Option<bool>)],
) -> Result<String> {
    let mut body =
        quick_xml::se::to_string(workbook).map_err(|error| Error::XmlParse(error.to_string()))?;
    let raw_layout = raw_workbook
        .and_then(|bytes| std::str::from_utf8(bytes).ok())
        .and_then(|raw| find_extension_list(raw).map(|layout| (raw, layout)));
    let table_listed = raw_layout
        .as_ref()
        .map(|(raw, layout)| extension_relationship_ids(raw, layout, TABLE_SLICER_CACHES_EXT_URI))
        .unwrap_or_default();
    let (table_rids, pivot_rids) = partition_slicer_rids(slicer_cache_rids, &table_listed);
    let entries = raw_layout
        .map(|(raw, layout)| {
            retained_extensions(
                raw,
                &layout,
                &[PIVOT_SLICER_CACHES_EXT_URI, TABLE_SLICER_CACHES_EXT_URI],
            )
        })
        .unwrap_or_default();
    let caches = |rids: &[&str]| {
        rids.iter()
            .map(|rid| {
                format!(
                    "<x14:slicerCache r:id=\"{}\" xmlns:r=\"{}\"/>",
                    quick_xml::escape::escape(*rid),
                    sheetkit_xml::namespaces::RELATIONSHIPS,
                )
            })
            .collect::<String>()
    };
    let x14 = sheetkit_xml::namespaces::SLICER_2009;
    let x15 = sheetkit_xml::namespaces::SLICER_2010;
    let mut slicer_entries = String::new();
    if !pivot_rids.is_empty() {
        slicer_entries.push_str(&format!(
            "<ext uri=\"{{{PIVOT_SLICER_CACHES_EXT_URI}}}\"><x14:slicerCaches xmlns:x14=\"{x14}\">{}</x14:slicerCaches></ext>",
            caches(&pivot_rids)
        ));
    }
    if !table_rids.is_empty() {
        slicer_entries.push_str(&format!(
            "<ext uri=\"{{{TABLE_SLICER_CACHES_EXT_URI}}}\" xmlns:x15=\"{x15}\"><x15:slicerCaches xmlns:x14=\"{x14}\">{}</x15:slicerCaches></ext>",
            caches(&table_rids)
        ));
    }
    let closing = "</workbook>";
    let position = body
        .rfind(closing)
        .ok_or_else(|| Error::XmlParse("workbook closing tag missing".to_string()))?;
    body.insert_str(
        position,
        &format!("<extLst>{entries}{slicer_entries}</extLst>"),
    );
    Ok(format!("{XML_DECLARATION}\n{body}"))
}

/// Workbook extension listing pivot-table slicer caches (`x14:slicerCaches`).
pub(super) const PIVOT_SLICER_CACHES_EXT_URI: &str = "BBE1A952-AA13-448E-AADC-164F8A28A991";
/// Workbook extension listing table slicer caches (`x15:slicerCaches`).
const TABLE_SLICER_CACHES_EXT_URI: &str = "46BE6895-7355-4a93-B00E-2C351335B9C9";
/// Worksheet extension listing pivot-table slicer parts.
const PIVOT_SLICER_LIST_EXT_URI: &str = "A8765BA9-456A-4DAB-B4F3-ACF838C121DE";
/// Worksheet extension listing table slicer parts.
const TABLE_SLICER_LIST_EXT_URI: &str = "3A4CF648-6AED-40f4-86FF-DC5316D8AED3";

/// Split slicer relationship IDs into (table-backed, pivot-backed) lists.
///
/// Entries with unknown backing keep the extension the source file listed
/// them under (`table_listed` holds the IDs the source table-slicer
/// extension referenced) and default to pivot-backed.
fn partition_slicer_rids<'a>(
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

/// Return the contents of the first `extLst` in SheetKit-serialized markup.
///
/// Only for XML produced by the serializer in this module, which escapes
/// `<` in text and attribute values and emits no comments or CDATA, so a
/// substring search cannot hit escaped data. File-derived XML must use
/// [`find_extension_list`].
fn ext_list_contents(xml: &str) -> Option<String> {
    let start = xml.find("<extLst")?;
    let content_start = xml[start..].find('>')? + start + 1;
    let end = xml[content_start..].find("</extLst>")? + content_start;
    Some(xml[content_start..end].to_string())
}

/// Remove the first `extLst` from SheetKit-serialized markup; see
/// [`ext_list_contents`] for why this is limited to generated XML.
fn remove_extension_list(mut xml: String) -> String {
    if let Some(start) = xml.find("<extLst") {
        if let Some(end) = xml[start..].find("</extLst>") {
            xml.replace_range(start..start + end + "</extLst>".len(), "");
        }
    }
    xml
}

/// Byte layout of an `extLst` element located by [`find_extension_list`].
pub(super) struct ExtensionListLayout {
    /// Range of the text between the `extLst` start and end tags.
    pub(super) contents: std::ops::Range<usize>,
    /// Range and ASCII-lowercased `uri` attribute of each direct `ext` child.
    pub(super) children: Vec<(std::ops::Range<usize>, String)>,
}

/// Locate the first `extLst` that is the root element or a direct child of
/// the root element of `xml` (a whole worksheet or workbook part, or a
/// retained extension fragment).
///
/// Offsets come from the quick-xml reader in a single pass, so markup that
/// appears inside comments, CDATA, or attribute values is never mistaken
/// for an element, and nested extension lists (for example inside
/// conditional-formatting rules) are skipped. Elements are matched by the
/// unprefixed names `extLst` and `ext` that the regenerated part uses.
/// Returns `None` when no such element exists or the markup cannot be
/// parsed.
pub(super) fn find_extension_list(xml: &str) -> Option<ExtensionListLayout> {
    use quick_xml::events::Event;

    struct OpenList {
        contents_start: usize,
        depth: usize,
        children: Vec<(std::ops::Range<usize>, String)>,
        open_child: Option<(usize, String)>,
    }

    let uri_of = |element: &quick_xml::events::BytesStart<'_>| {
        element
            .try_get_attribute("uri")
            .ok()
            .flatten()
            .and_then(|attribute| {
                quick_xml::escape::unescape(&attribute.value)
                    .ok()
                    .map(|value| value.to_ascii_lowercase())
            })
            .unwrap_or_default()
    };

    let mut reader = quick_xml::Reader::from_str(xml);
    // Text is never decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    let mut depth = 0usize;
    let mut list: Option<OpenList> = None;
    loop {
        let event_start = usize::try_from(reader.buffer_position()).ok()?;
        let event = reader.read_event().ok()?;
        let event_end = usize::try_from(reader.buffer_position()).ok()?;
        match event {
            Event::Start(element) => {
                if let Some(open) = list.as_mut() {
                    if open.depth == 0 && element.name().as_ref() == "ext" {
                        open.open_child = Some((event_start, uri_of(&element)));
                    }
                    open.depth += 1;
                } else if depth <= 1 && element.name().as_ref() == "extLst" {
                    list = Some(OpenList {
                        contents_start: event_end,
                        depth: 0,
                        children: Vec::new(),
                        open_child: None,
                    });
                } else {
                    depth += 1;
                }
            }
            Event::Empty(element) => {
                if let Some(open) = list.as_mut() {
                    if open.depth == 0 && element.name().as_ref() == "ext" {
                        open.children
                            .push((event_start..event_end, uri_of(&element)));
                    }
                } else if depth <= 1 && element.name().as_ref() == "extLst" {
                    return Some(ExtensionListLayout {
                        contents: event_end..event_end,
                        children: Vec::new(),
                    });
                }
            }
            Event::End(_) => {
                if let Some(open) = list.as_mut() {
                    if open.depth == 0 {
                        let open = list.take()?;
                        return Some(ExtensionListLayout {
                            contents: open.contents_start..event_start,
                            children: open.children,
                        });
                    }
                    open.depth -= 1;
                    if open.depth == 0 {
                        if let Some((start, uri)) = open.open_child.take() {
                            open.children.push((start..event_end, uri));
                        }
                    }
                } else {
                    depth = depth.saturating_sub(1);
                }
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}

/// Copy the contents of the extension list in `layout`, dropping every
/// direct `ext` child whose `uri` contains one of `drop_uris` (ASCII
/// case-insensitive). Everything else, including comments and whitespace,
/// is kept byte-for-byte. Runs in one pass over the contents.
pub(super) fn retained_extensions(
    xml: &str,
    layout: &ExtensionListLayout,
    drop_uris: &[&str],
) -> String {
    let drop_uris: Vec<String> = drop_uris
        .iter()
        .map(|uri| uri.to_ascii_lowercase())
        .collect();
    let mut retained = String::with_capacity(layout.contents.len());
    let mut cursor = layout.contents.start;
    for (range, uri) in &layout.children {
        if drop_uris.iter().any(|drop| uri.contains(drop.as_str())) {
            retained.push_str(xml.get(cursor..range.start).unwrap_or_default());
            cursor = range.end;
        }
    }
    retained.push_str(xml.get(cursor..layout.contents.end).unwrap_or_default());
    retained
}

/// Collect the unescaped values of every `id` attribute (any prefix, such
/// as `r:id`) inside the first direct `ext` child of `layout` whose `uri`
/// contains `uri` (ASCII case-insensitive).
fn extension_relationship_ids(
    xml: &str,
    layout: &ExtensionListLayout,
    uri: &str,
) -> HashSet<String> {
    let uri = uri.to_ascii_lowercase();
    let mut ids = HashSet::new();
    let Some(block) = layout
        .children
        .iter()
        .find(|(_, child_uri)| child_uri.contains(uri.as_str()))
        .and_then(|(range, _)| xml.get(range.clone()))
    else {
        return ids;
    };
    let mut reader = quick_xml::Reader::from_str(block);
    // Text is never decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    while let Ok(event) = reader.read_event() {
        match event {
            quick_xml::events::Event::Start(element) | quick_xml::events::Event::Empty(element) => {
                for attribute in element.attributes().flatten() {
                    if attribute.key.local_name().as_ref() == "id" {
                        if let Ok(value) = quick_xml::escape::unescape(&attribute.value) {
                            ids.insert(value.into_owned());
                        }
                    }
                }
            }
            quick_xml::events::Event::Eof => break,
            _ => {}
        }
    }
    ids
}

/// Build the extLst XML block for sparklines using manual string construction.
pub(crate) fn build_sparkline_ext_xml(sparklines: &[crate::sparkline::SparklineConfig]) -> String {
    use std::fmt::Write;
    let mut xml = String::new();
    let _ = write!(
        xml,
        "<extLst>\
         <ext xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" \
         uri=\"{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}\">\
         <x14:sparklineGroups \
         xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">"
    );
    for config in sparklines {
        let group = crate::sparkline::config_to_xml_group(config);
        let _ = write!(xml, "<x14:sparklineGroup");
        if let Some(ref t) = group.sparkline_type {
            let _ = write!(xml, " type=\"{t}\"");
        }
        if group.markers == Some(true) {
            let _ = write!(xml, " markers=\"1\"");
        }
        if group.high == Some(true) {
            let _ = write!(xml, " high=\"1\"");
        }
        if group.low == Some(true) {
            let _ = write!(xml, " low=\"1\"");
        }
        if group.first == Some(true) {
            let _ = write!(xml, " first=\"1\"");
        }
        if group.last == Some(true) {
            let _ = write!(xml, " last=\"1\"");
        }
        if group.negative == Some(true) {
            let _ = write!(xml, " negative=\"1\"");
        }
        if group.display_x_axis == Some(true) {
            let _ = write!(xml, " displayXAxis=\"1\"");
        }
        if let Some(w) = group.line_weight {
            let _ = write!(xml, " lineWeight=\"{w}\"");
        }
        let _ = write!(xml, "><x14:sparklines>");
        for sp in &group.sparklines.items {
            let _ = write!(
                xml,
                "<x14:sparkline><xm:f>{}</xm:f><xm:sqref>{}</xm:sqref></x14:sparkline>",
                quick_xml::escape::escape(&sp.formula),
                quick_xml::escape::escape(&sp.sqref)
            );
        }
        let _ = write!(xml, "</x14:sparklines></x14:sparklineGroup>");
    }
    let _ = write!(xml, "</x14:sparklineGroups></ext></extLst>");
    xml
}

/// Parse sparkline configurations from raw worksheet XML content.
pub(crate) fn parse_sparklines_from_xml(xml: &str) -> Vec<crate::sparkline::SparklineConfig> {
    use crate::sparkline::{SparklineConfig, SparklineType};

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
                    style: None,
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
