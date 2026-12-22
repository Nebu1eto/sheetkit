//! The walk that renames a sheet, or takes its name away, wherever something
//! names it.

use std::io::BufRead;

use quick_xml::events::Event;

use super::controls::attribute_values;
use super::qualifiers::SheetNameEdit;
use super::*;
use crate::vml::TextEdit;

impl RefVisitor for SheetNameEdit {
    fn site(&mut self, site: RefSite<'_>) -> Result<SiteOutcome> {
        let new = match (site.kind, &*self) {
            (RefKind::Formula, edit) => edit.apply(site.text),
            (RefKind::SheetName, edit) if !edit.concerns(site.text) => None,
            (RefKind::SheetName, Self::Delete { .. }) => return Ok(SiteOutcome::RemoveHolder),
            (RefKind::SheetName, Self::Rename { new, .. } | Self::Copy { new, .. }) => {
                Some(new.clone())
            }
            _ => None,
        };
        Ok(new.map_or(SiteOutcome::Keep, SiteOutcome::Replace))
    }
}

/// Whether the XML of a worksheet may name a sheet: it holds an exclamation
/// mark, a character reference that could be one, or a consolidation source.
fn may_name_a_sheet(mut xml: impl BufRead) -> std::io::Result<bool> {
    const SOURCE: &[u8] = b"dataRef";
    let mut matched = 0;
    loop {
        let bytes = xml.fill_buf()?;
        if bytes.is_empty() {
            return Ok(false);
        }
        for &byte in bytes {
            if matches!(byte, b'!' | b'#') {
                return Ok(true);
            }
            matched = if byte == SOURCE[matched] {
                matched + 1
            } else {
                usize::from(byte == SOURCE[0])
            };
            if matched == SOURCE.len() {
                return Ok(true);
            }
        }
        let length = bytes.len();
        xml.consume(length);
    }
}

/// Call `visit` with the text of every formula in the worksheet rows `xml`.
fn for_each_formula(xml: impl BufRead, mut visit: impl FnMut(&str) -> Result<()>) -> Result<()> {
    let xml_error = |error: quick_xml::Error| Error::XmlParse(error.to_string());
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut buffer = Vec::new();
    let mut formula: Option<String> = None;
    loop {
        buffer.clear();
        let event = reader.read_event_into(&mut buffer).map_err(xml_error)?;
        match (event, &mut formula) {
            (Event::Start(element), None) if element.local_name().as_ref() == "f" => {
                formula = Some(String::new());
            }
            (Event::Text(text), Some(formula)) => formula.push_str(&text.xml10_content()),
            (Event::GeneralRef(reference), Some(formula)) => {
                crate::utils::push_general_ref(formula, &reference)
                    .map_err(|error| Error::XmlParse(error.to_string()))?;
            }
            (Event::End(_), Some(text)) => {
                visit(text)?;
                formula = None;
            }
            (Event::Eof, _) => return Ok(()),
            _ => {}
        }
    }
}

/// The pivot cache definition `xml` with the sheet name of its source replaced
/// by `edit`. `None` when the source is another one or the XML cannot be read.
///
/// Only the attribute value changes, because the typed model holds just a part
/// of a definition that Excel wrote.
fn with_renamed_source(xml: &str, edit: &mut SheetNameEdit) -> Option<String> {
    let text = xml.strip_prefix('\u{feff}').unwrap_or(xml);
    let mark = xml.len() - text.len();
    let mut reader = quick_xml::Reader::from_str(text);
    let mut edits: Vec<TextEdit> = Vec::new();
    loop {
        let start = usize::try_from(reader.buffer_position()).ok()?;
        let event = reader.read_event().ok()?;
        let end = usize::try_from(reader.buffer_position()).ok()?;
        let element = match event {
            Event::Start(element) | Event::Empty(element) => element,
            Event::Eof => break,
            _ => continue,
        };
        // A consolidated cache lists its sources as `rangeSet` elements.
        if !matches!(
            element.local_name().as_ref(),
            "worksheetSource" | "rangeSet"
        ) {
            continue;
        }
        let attributes = attribute_values(xml, mark + start..mark + end);
        // A relationship names another workbook.
        if attributes.iter().any(|(name, _)| name.ends_with(":id")) {
            continue;
        }
        for (_, value) in attributes.iter().filter(|(name, _)| *name == "sheet") {
            let sheet = quick_xml::escape::unescape(&xml[value.clone()]).ok()?;
            let outcome = edit.site(RefSite {
                holder: Holder::PivotSource,
                kind: RefKind::SheetName,
                owner_sheet: None,
                text: &sheet,
            });
            if let Ok(SiteOutcome::Replace(new)) = outcome {
                let new = quick_xml::escape::escape(new).into_owned();
                edits.push((value.clone(), new));
            }
        }
    }
    (!edits.is_empty())
        .then(|| crate::vml::splice(xml, edits))
        .flatten()
}

impl Workbook {
    /// Change every sheet name in formulas and other references, except on the
    /// sheet at `except`, which is about to go.
    ///
    /// An error changes nothing: everything that names a sheet is loaded and the
    /// edit is tried before the first change. Besides unreadable parts, sheets
    /// that are not in memory as a whole are a reason to refuse, when they name
    /// the sheet: the rows behind the `sheet_rows` limit and streamed rows.
    /// Charts that cannot be read stay as they are.
    ///
    /// Call [`Self::apply_sheet_names`] after this succeeded.
    pub(in crate::workbook) fn check_sheet_names(
        &mut self,
        edit: &mut SheetNameEdit,
        except: Option<usize>,
    ) -> Result<()> {
        self.check_streamed_names(edit, except)?;
        for idx in (0..self.worksheets.len()).filter(|&idx| Some(idx) != except) {
            let is_loaded = self.loaded_worksheet(idx).is_some();
            if self.sheet_rows_limit.is_some() {
                // Loading it would cut a sheet off that is to be saved whole.
                if !is_loaded || !self.sheet_dirty.get(idx).copied().unwrap_or(true) {
                    self.check_unread_rows(edit, idx)?;
                }
            } else if !is_loaded && self.source_may_name_a_sheet(idx)? {
                self.ensure_hydrated(idx)?;
            }
        }
        let tables = self.deferred_parts.entries(aux::AuxCategory::Tables);
        if tables.is_some_and(|tables| tables.iter().any(|(_, xml)| xml.contains(&b'!'))) {
            self.hydrate_tables()?;
        }
        self.load_linked_controls(None);
        self.walk_holders(None, except, Pass::Check, edit)
    }

    /// Carry out an edit that [`Self::check_sheet_names`] accepted.
    pub(in crate::workbook) fn apply_sheet_names(
        &mut self,
        edit: &mut SheetNameEdit,
        except: Option<usize>,
    ) -> Result<()> {
        self.walk_holders(None, except, Pass::Apply, edit)
    }

    /// Whether the source of a sheet that is not loaded may name a sheet.
    fn source_may_name_a_sheet(&self, idx: usize) -> Result<bool> {
        if self.sheet_kind(idx) != SheetKind::Worksheet {
            return Ok(false);
        }
        if let Some(Some(bytes)) = self.raw_sheet_xml.get(idx) {
            return Ok(may_name_a_sheet(bytes.as_slice())?);
        }
        let is_package_backed = self.sheet_package_backed.get(idx).copied();
        match &self.package_source {
            Some(source) if is_package_backed.unwrap_or(false) => source.parse_xml_part(
                &self.sheet_part_path(idx),
                &self.limits.open,
                self.limits.event_buffer,
                |reader| Ok(may_name_a_sheet(reader)?),
            ),
            _ => Ok(false),
        }
    }

    /// Refuse `edit` when it changes a sheet of which only the first rows are
    /// loaded. A save copies such a sheet from its source as long as it is
    /// unchanged, and would lose the other rows after a change.
    fn check_unread_rows(&self, edit: &mut SheetNameEdit, idx: usize) -> Result<()> {
        let is_package_backed = self.sheet_package_backed.get(idx).copied();
        if !is_package_backed.unwrap_or(false) || !self.source_may_name_a_sheet(idx)? {
            return Ok(());
        }
        let mut worksheet = self.deserialize_package_sheet_for_save(idx)?;
        let mut walk = Walk {
            visitor: edit,
            pass: Pass::Check,
            target: None,
            sheet_names: Vec::new(),
            changed: false,
        };
        walk.worksheet(&mut worksheet, idx, true, &mut Vec::new())?;
        if walk.changed {
            return Err(Error::InvalidArgument(format!(
                "sheet '{}' refers to the sheet to rename or delete, but the workbook was opened \
                 with sheet_rows and does not hold all of its rows",
                self.worksheets[idx].0
            )));
        }
        Ok(())
    }

    /// Refuse `edit` when it changes a formula in streamed rows, which are
    /// written already.
    fn check_streamed_names(&self, edit: &mut SheetNameEdit, except: Option<usize>) -> Result<()> {
        use std::io::{Read as _, Seek as _};

        for (&idx, streamed) in &self.streamed_sheets {
            if Some(idx) == except {
                continue;
            }
            let mut rows = &streamed.temp_file;
            rows.seek(std::io::SeekFrom::Start(0))?;
            let rows = std::io::BufReader::new(rows.take(streamed.data_len));
            for_each_formula(rows, |formula| match edit.apply(formula) {
                Some(_) => Err(Error::StreamedSheetMutation {
                    sheet: self.worksheets[idx].0.clone(),
                }),
                None => Ok(()),
            })?;
        }
        Ok(())
    }

    /// Change the sheet names in the sources of pivot caches. A definition that
    /// cannot be read stays as it is.
    pub(in crate::workbook) fn rename_pivot_sources(&mut self, edit: &mut SheetNameEdit) {
        let _scope = self.aux_parse_scope();
        for (_, definition) in &mut self.pivot_cache_defs {
            if let Some(xml) = definition.unchanged_source() {
                // The kept text and the model say the same, so both change.
                let patched = with_renamed_source(xml, edit)
                    .map(|xml| sheetkit_xml::pivot_cache::parse_pivot_cache_definition_xml(&xml));
                if let Some(Ok(patched)) = patched {
                    *definition = patched;
                }
            } else if let Some(source) = &mut definition.cache_source.worksheet_source {
                if let (true, SheetNameEdit::Rename { new, .. }) =
                    (edit.concerns(&source.sheet), &*edit)
                {
                    source.sheet.clone_from(new);
                }
            }
        }

        let category = aux::AuxCategory::PivotCaches;
        let deferred = self.deferred_parts.entries(category).unwrap_or(&[]);
        let renamed: Vec<(String, String)> = deferred
            .iter()
            .filter(|(path, _)| !self.deferred_parts.is_pivot_cache_records(path))
            .filter_map(|(path, xml)| {
                let xml = with_renamed_source(std::str::from_utf8(xml).ok()?, edit)?;
                Some((path.clone(), xml))
            })
            .collect();
        for (path, xml) in renamed {
            self.deferred_parts.remove_path(category, &path);
            self.deferred_parts.insert(path, xml.into_bytes());
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rename() -> SheetNameEdit {
        SheetNameEdit::Rename {
            old: "R&D".into(),
            new: "\"New\" <1>".into(),
        }
    }

    #[test]
    fn only_the_source_name_of_a_pivot_cache_changes() {
        let definition = |source: &str| {
            format!(
                "\u{feff}<?xml version=\"1.0\"?>\r\n<x:pivotCacheDefinition xmlns:x=\"m\">\
                 <x:cacheSource type=\"worksheet\">{source}</x:cacheSource>\
                 <x:fieldGroup sheet=\"R&amp;D\"/></x:pivotCacheDefinition>"
            )
        };
        for (source, expected) in [
            (
                "<x:worksheetSource ref='A1:B2' sheet = 'r&amp;d' />",
                "<x:worksheetSource ref='A1:B2' sheet = '&quot;New&quot; &lt;1&gt;' />",
            ),
            (
                "<x:rangeSet ref=\"A1\" sheet=\"R&#38;D\"/><x:rangeSet ref=\"A1\" sheet=\"RD\"/>",
                "<x:rangeSet ref=\"A1\" sheet=\"&quot;New&quot; &lt;1&gt;\"/><x:rangeSet ref=\"A1\" sheet=\"RD\"/>",
            ),
        ] {
            let renamed = with_renamed_source(&definition(source), &mut rename());
            assert_eq!(renamed.unwrap(), definition(expected));
        }
        for source in [
            "<x:worksheetSource ref=\"A1:B2\" sheet=\"R&amp;D\" r:id=\"rId1\"/>",
            "<x:worksheetSource ref=\"A1:B2\" sheet=\"RD\"/>",
            "<x:worksheetSource name=\"Sales\"/>",
            "<x:worksheetSource sheet=\"R&amp;D\"",
        ] {
            let renamed = with_renamed_source(&definition(source), &mut rename());
            assert_eq!(renamed, None, "{source}");
        }
    }

    #[test]
    fn a_sheet_name_is_found_across_reads() {
        let found = |xml: &str| {
            let reader = std::io::BufReader::with_capacity(3, xml.as_bytes());
            may_name_a_sheet(reader).unwrap()
        };
        assert!(found("<f>Data!A1</f>"));
        assert!(found("<f>Data&#33;A1</f>"));
        assert!(found("<x:ddataRef sheet=\"Data\"/>"));
        assert!(!found("<c r=\"A1\"><v>1</v></c><dataRe/><data/>"));
    }

    #[test]
    fn formulas_of_rows_are_decoded() {
        let xml = "<row><c><f>A1&amp;Data!A1&#33;</f><v>Data!</v></c><c><f/></c></row><row><c><f>B</f></c></row>";
        let mut formulas = Vec::new();
        for_each_formula(xml.as_bytes(), |formula| {
            formulas.push(formula.to_string());
            Ok(())
        })
        .unwrap();
        assert_eq!(formulas, ["A1&Data!A1!", "B"]);
    }
}
