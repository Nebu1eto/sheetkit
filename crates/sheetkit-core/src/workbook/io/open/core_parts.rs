//! Workbook-wide parts every mode reads: styles, shared strings, theme and
//! the VBA project.

use super::package::PackageParts;
use super::*;

/// The workbook-wide parts that are always parsed.
pub(super) struct CoreParts {
    pub(super) stylesheet: StyleSheet,
    pub(super) sst_runtime: SharedStringTable,
    /// Theme bytes, preserved for round-trip.
    pub(super) theme_xml: Option<Vec<u8>>,
    pub(super) theme_colors: sheetkit_xml::theme::ThemeColors,
}

/// Read the styles, shared strings and theme parts. When the package has no
/// styles part, registers the one that a save will write.
pub(super) fn read_core_parts<A: ArchiveAccess>(
    archive: &mut A,
    context: &mut OpenContext<'_>,
    package: &mut PackageParts,
) -> Result<CoreParts> {
    let stylesheet = read_stylesheet(archive, context, package)?;

    // Optional: a workbook without strings may have no shared string part.
    let shared_strings_path = package.fixed_parts.entry("xl/sharedStrings.xml");
    let shared_strings = match read_shared_strings_part(archive, &shared_strings_path)? {
        Some(sst) => {
            context.known_paths.insert(shared_strings_path);
            sst
        }
        None => Sst::default(),
    };
    let sst_runtime = SharedStringTable::from_sst(shared_strings);

    // Optional.
    let theme_path = package.fixed_parts.entry("xl/theme/theme1.xml");
    let (theme_xml, theme_colors) = match read_optional_bytes_part(archive, &theme_path)? {
        Some(bytes) => {
            let colors = sheetkit_xml::theme::parse_theme_colors(&bytes);
            (Some(bytes), colors)
        }
        None => (None, crate::theme::default_theme_colors()),
    };
    context.known_paths.insert(theme_path);

    Ok(CoreParts {
        stylesheet,
        sst_runtime,
        theme_xml,
        theme_colors,
    })
}

/// Read the styles part. OOXML makes it optional: without the part and
/// without a relationship to it, the workbook uses the default stylesheet
/// and gets the relationship and content type of the part that every save
/// writes.
fn read_stylesheet<A: ArchiveAccess>(
    archive: &mut A,
    context: &mut OpenContext<'_>,
    package: &mut PackageParts,
) -> Result<StyleSheet> {
    let styles_path = package.fixed_parts.entry("xl/styles.xml");
    let parse = sheetkit_xml::styles::parse_stylesheet_xml;
    if let Some(stylesheet) = read_source_part(archive, &styles_path, parse)? {
        context.known_paths.insert(styles_path);
        return stylesheet;
    }
    if let Some(relationship) = find_relationship(&package.workbook_rels, rel_types::STYLES) {
        let target = resolve_relationship_target("xl/workbook.xml", &relationship.target);
        return Err(missing_part(&target, "xl/workbook.xml"));
    }

    let relationships = &mut package.workbook_rels.relationships;
    relationships.push(Relationship {
        id: crate::sheet::next_rid(relationships),
        rel_type: rel_types::STYLES.to_string(),
        target: "styles.xml".to_string(),
        target_mode: None,
    });
    let overrides = &mut package.content_types.overrides;
    overrides.retain(|entry| !entry.part_name.eq_ignore_ascii_case("/xl/styles.xml"));
    overrides.push(ContentTypeOverride {
        part_name: "/xl/styles.xml".to_string(),
        content_type: mime_types::STYLES.to_string(),
    });
    Ok(StyleSheet::default())
}

/// Read an optional XML part with `parse`, a reader that keeps the text of the
/// part for an unchanged save. The outer result carries archive failures, the
/// inner one the errors of [`parse_source_part`].
pub(super) fn read_source_part<T: serde::de::DeserializeOwned, A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
    parse: impl FnOnce(&str) -> std::result::Result<T, quick_xml::DeError>,
) -> Result<Option<Result<T>>> {
    // The part-size limits admit the text, so it is not charged a second time
    // as a retained part, as for tables.
    let bytes = read_optional_part(archive, name, true, false)?;
    Ok(bytes.map(|bytes| parse_source_part(&bytes, parse)))
}

/// Parse a part with `parse`, which also keeps content that has no typed
/// model. When only that content is unacceptable, for example because it nests
/// too deeply, the part is read without it instead of failing the open; the
/// error, if any, is that of the typed reader.
pub(super) fn parse_source_part<T: serde::de::DeserializeOwned>(
    bytes: &[u8],
    parse: impl FnOnce(&str) -> std::result::Result<T, quick_xml::DeError>,
) -> Result<T> {
    if let Ok(xml) = std::str::from_utf8(bytes) {
        match parse(xml) {
            Ok(part) => return Ok(part),
            // The budget stays exhausted, so the typed reader fails as well.
            Err(error) if sheetkit_xml::element_budget::violation().is_some() => {
                return Err(typed_xml_error(error));
            }
            Err(_) => {}
        }
    }
    deserialize_xml_bytes(bytes)
}

/// Read the VBA project, if any, in every mode.
///
/// VBA access and preservation must not depend on eager/lazy auxiliary
/// parsing. The independent VBA input limit applies before the bytes are
/// retained.
pub(super) fn read_vba_project<A: ArchiveAccess>(
    archive: &mut A,
    context: &mut OpenContext<'_>,
    workbook_rels: &Relationships,
) -> Result<Option<Vec<u8>>> {
    let mut vba_candidates: Vec<String> = workbook_rels
        .relationships
        .iter()
        .filter(|relationship| relationship.rel_type == VBA_PROJECT_REL_TYPE)
        .map(|relationship| resolve_relationship_target("xl/workbook.xml", &relationship.target))
        .collect();
    if !vba_candidates
        .iter()
        .any(|path| is_canonical_vba_package_path(path))
    {
        vba_candidates.push("xl/vbaProject.bin".to_string());
    }
    for path in vba_candidates {
        if let Some(bytes) = read_optional_part(archive, &path, false, true)? {
            crate::vba::validate_vba_input_for(&bytes, context.profile.vba, context.profile.trust)?;
            context.known_paths.insert(path);
            return Ok(Some(bytes));
        }
    }
    Ok(None)
}

#[derive(Default)]
pub(in crate::workbook::io) struct RawSharedStringText {
    pub(in crate::workbook::io) plain: Option<String>,
    runs: Vec<String>,
}

enum SharedStringTextTarget {
    Plain,
    Run,
}

/// Deserialize an SST while retaining whitespace that quick-xml's serde
/// deserializer trims from text nodes.
pub(in crate::workbook::io) fn read_shared_strings_part<A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
) -> Result<Option<Sst>> {
    let Some(bytes) = read_optional_part(archive, name, true, false)? else {
        return Ok(None);
    };
    deserialize_shared_strings_from_bytes(&bytes).map(Some)
}

fn deserialize_shared_strings<R: std::io::BufRead>(reader: R) -> Result<Sst> {
    xml_from_reader(reader).map_err(typed_xml_error)
}

fn restore_shared_string_text(mut sst: Sst, raw_items: Vec<RawSharedStringText>) -> Result<Sst> {
    if raw_items.len() != sst.items.len() {
        return Err(Error::XmlDeserialize(format!(
            "shared string item count mismatch: parsed {}, scanned {}",
            sst.items.len(),
            raw_items.len()
        )));
    }

    for (index, (item, raw)) in sst.items.iter_mut().zip(raw_items).enumerate() {
        match (&mut item.t, item.r.as_mut_slice(), raw.plain, raw.runs) {
            (Some(text), runs, Some(raw_text), raw_runs) if runs.len() == raw_runs.len() => {
                text.value = raw_text;
                for (run, raw_text) in runs.iter_mut().zip(raw_runs) {
                    run.t.value = raw_text;
                }
            }
            (None, runs, None, raw_runs) if runs.len() == raw_runs.len() => {
                for (run, raw_text) in runs.iter_mut().zip(raw_runs) {
                    run.t.value = raw_text;
                }
            }
            (None, [], None, raw_runs) if raw_runs.is_empty() => {}
            _ => {
                return Err(Error::XmlDeserialize(format!(
                    "shared string item {index} text shape mismatch"
                )));
            }
        }
    }

    Ok(sst)
}

pub(in crate::workbook::io) fn deserialize_shared_strings_from_bytes(bytes: &[u8]) -> Result<Sst> {
    #[cfg(test)]
    if FORCE_READER.with(std::cell::Cell::get) != ForcedReader::Auto {
        return deserialize_shared_strings_serde(bytes);
    }
    let options = sheetkit_xml::sst_reader::SstReadOptions {
        raw_text: shared_strings_need_raw_scan(bytes),
        event_buffer_limit: xml_event_buffer_limit(),
    };
    match sheetkit_xml::sst_reader::read_shared_strings(bytes, &options) {
        Ok(Some(sst)) => Ok(sst),
        // Shapes the direct reader leaves to serde, parsed from the same bytes.
        Ok(None) => deserialize_shared_strings_serde(bytes),
        Err(error) => Err(typed_xml_error(error)),
    }
}

/// Parse an SST with quick-xml's serde deserializer, then restore the exact
/// text of every item from a raw scan when the bytes need one.
fn deserialize_shared_strings_serde(bytes: &[u8]) -> Result<Sst> {
    // A byte slice is already buffered; wrapping it would only add copies.
    let sst = deserialize_shared_strings(bytes)?;
    if !shared_strings_need_raw_scan(bytes) {
        return Ok(sst);
    }
    let raw_items = scan_shared_string_text(bytes)?;
    restore_shared_string_text(sst, raw_items)
}

/// Whether the bytes contain `:space` or `<![CDATA[`, found in one pass.
///
/// Both markers hold a rare byte (`:` or `!`), so the bytes are tested in
/// fixed-size blocks for either one, a test the compiler vectorizes, and
/// only a block holding one is checked position by position.
pub(in crate::workbook::io) fn shared_strings_need_raw_scan(bytes: &[u8]) -> bool {
    const BLOCK: usize = 64;
    let (blocks, _) = bytes.as_chunks::<BLOCK>();
    let mut start = 0;
    for block in blocks {
        // A byte accumulator vectorizes; a `bool` one does not.
        let mut candidates = 0u8;
        for &byte in block {
            candidates |= u8::from(byte == b':') | u8::from(byte == b'!');
        }
        if candidates != 0 && (start..start + BLOCK).any(|index| raw_scan_marker_at(bytes, index)) {
            return true;
        }
        start += BLOCK;
    }
    (start..bytes.len()).any(|index| raw_scan_marker_at(bytes, index))
}

/// Whether a raw-scan marker has its rare byte at `index`: `:space`
/// starting there, or `<![CDATA[` with its `!` there.
fn raw_scan_marker_at(bytes: &[u8], index: usize) -> bool {
    const SPACE: &[u8] = b":space";
    const CDATA: &[u8] = b"<![CDATA[";
    match bytes[index] {
        b':' => bytes[index..].starts_with(SPACE),
        // Key on the rare `!` rather than the ubiquitous `<`.
        b'!' => index > 0 && bytes[index - 1..].starts_with(CDATA),
        _ => false,
    }
}

pub(in crate::workbook::io) fn scan_shared_string_text<R: std::io::BufRead>(
    reader: R,
) -> Result<Vec<RawSharedStringText>> {
    use quick_xml::events::Event;

    let mut reader = quick_xml::Reader::from_reader(reader);
    reader.config_mut().trim_text(false);
    let mut stack: Vec<Vec<u8>> = Vec::new();
    let mut items = Vec::new();
    let mut current_item: Option<RawSharedStringText> = None;
    let mut text_target: Option<SharedStringTextTarget> = None;
    let mut text_value = String::new();
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(start)) => {
                let name = start.local_name().as_ref().as_bytes().to_vec();
                let parent = stack.last().map(Vec::as_slice);
                if name.as_slice() == b"si" {
                    if current_item.is_some() {
                        return Err(Error::XmlDeserialize(
                            "nested shared string item".to_string(),
                        ));
                    }
                    current_item = Some(RawSharedStringText::default());
                } else if name.as_slice() == b"t" && current_item.is_some() {
                    text_target = match parent {
                        Some(b"si") => Some(SharedStringTextTarget::Plain),
                        Some(b"r") => Some(SharedStringTextTarget::Run),
                        _ => None,
                    };
                    text_value.clear();
                }
                stack.push(name);
            }
            Ok(Event::Empty(empty)) => {
                let name = empty.local_name();
                let parent = stack.last().map(Vec::as_slice);
                if name.as_ref() == "si" {
                    items.push(RawSharedStringText::default());
                } else if name.as_ref() == "t" {
                    if let Some(item) = current_item.as_mut() {
                        match parent {
                            Some(b"si") => item.plain = Some(String::new()),
                            Some(b"r") => item.runs.push(String::new()),
                            _ => {}
                        }
                    }
                }
            }
            Ok(Event::Text(text)) => {
                if text_target.is_some() {
                    text_value.push_str(&text.xml10_content());
                }
            }
            Ok(Event::GeneralRef(reference)) => {
                if text_target.is_some() {
                    crate::utils::push_general_ref(&mut text_value, &reference)
                        .map_err(|error| Error::XmlParse(error.to_string()))?;
                }
            }
            Ok(Event::CData(cdata)) => {
                if text_target.is_some() {
                    text_value.push_str(&cdata.xml10_content());
                }
            }
            Ok(Event::End(end)) => {
                let name = end.local_name();
                if name.as_ref() == "t" {
                    if let (Some(item), Some(target)) = (current_item.as_mut(), text_target.take())
                    {
                        let value =
                            sheetkit_xml::xstring::decode_owned(std::mem::take(&mut text_value));
                        match target {
                            SharedStringTextTarget::Plain => item.plain = Some(value),
                            SharedStringTextTarget::Run => item.runs.push(value),
                        }
                    }
                } else if name.as_ref() == "si" {
                    let item = current_item.take().ok_or_else(|| {
                        Error::XmlDeserialize("shared string end without start".to_string())
                    })?;
                    items.push(item);
                }
                stack.pop();
            }
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(error) => return Err(Error::XmlParse(error.to_string())),
        }
        buf.clear();
    }

    if current_item.is_some() || text_target.is_some() {
        return Err(Error::XmlDeserialize(
            "unterminated shared string item".to_string(),
        ));
    }
    Ok(items)
}
