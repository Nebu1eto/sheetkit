//! The active sheet and the selected sheet tabs.

use std::borrow::Cow;
use std::ops::Range;

use quick_xml::events::Event;

use super::*;
use crate::workbook::ref_holders::attribute_values;

/// Whether the tab of a sheet is shown.
pub(super) fn is_visible(sheet: &sheetkit_xml::workbook::SheetEntry) -> bool {
    use crate::sheet::SheetVisibility;
    SheetVisibility::from_xml_str(sheet.state.as_deref()) == SheetVisibility::Visible
}

/// The `sheetView` elements of a sheet part.
struct SheetViewTags {
    /// The start tags of the views in the first workbook window. The window of
    /// `Workbook::set_active_sheet` is this one; the other windows have views and
    /// selected tabs of their own.
    views: Vec<Range<usize>>,
    /// Whether the part has a `sheetViews` element.
    is_listed: bool,
    /// Where `sheetViews` belongs when it is missing.
    place: Option<usize>,
    /// The namespace prefix of the root element, with its colon.
    prefix: String,
}

/// Read the views of the sheet part `xml`, which may end before its
/// `sheetData`. `None` when it cannot be parsed.
fn sheet_view_tags(xml: &str) -> Option<SheetViewTags> {
    let text = xml.strip_prefix('\u{feff}').unwrap_or(xml);
    let mark = xml.len() - text.len();
    let mut reader = quick_xml::Reader::from_str(text);
    let mut found = SheetViewTags {
        views: Vec::new(),
        is_listed: false,
        place: None,
        prefix: String::new(),
    };
    let mut depth = 0usize;
    loop {
        let start = mark + usize::try_from(reader.buffer_position()).ok()?;
        let event = reader.read_event().ok()?;
        let end = mark + usize::try_from(reader.buffer_position()).ok()?;
        let (element, is_open) = match &event {
            Event::Start(element) => (element, true),
            Event::Empty(element) => (element, false),
            Event::End(_) => {
                depth = depth.checked_sub(1)?;
                if found.is_listed && depth == 1 {
                    break;
                }
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let local = element.local_name();
        match depth {
            0 => {
                let name = element.name();
                let prefix = name.as_ref().strip_suffix(local.as_ref())?;
                found.prefix = prefix.to_string();
            }
            1 => match local.as_ref() {
                "sheetPr" | "dimension" => {}
                "sheetViews" => found.is_listed = true,
                _ => {
                    found.place = Some(start);
                    break;
                }
            },
            2 if found.is_listed && local.as_ref() == "sheetView" => {
                let tag = start..end;
                let attributes = attribute_values(xml, tag.clone());
                let mut windows = attributes
                    .iter()
                    .filter(|(name, _)| *name == "workbookViewId");
                if windows.all(|(_, window)| xml[window.clone()].trim() == "0") {
                    found.views.push(tag);
                }
            }
            _ => {}
        }
        depth += usize::from(is_open);
    }
    Some(found)
}

/// The value of `tabSelected` in the start tag at `tag`.
fn tab_selected_value(xml: &str, tag: &Range<usize>) -> Option<Range<usize>> {
    let mut attributes = attribute_values(xml, tag.clone()).into_iter();
    attributes
        .find(|(name, _)| *name == "tabSelected")
        .map(|(_, value)| value)
}

/// Whether the tab of the sheet part `xml` is selected. `None` when the part
/// cannot be parsed.
fn is_tab_selected(xml: &str) -> Option<bool> {
    let tags = sheet_view_tags(xml)?;
    Some(tags.views.iter().any(|tag| {
        let value = tab_selected_value(xml, tag);
        value.is_some_and(|value| is_true(&xml[value]))
    }))
}

fn is_true(value: &str) -> bool {
    matches!(value.trim(), "1" | "true")
}

/// The sheet part `xml` with its tab selected or not. Every other byte stays.
/// `None` when the part cannot be parsed or nothing changes.
fn with_tab_selected(xml: &str, is_selected: bool) -> Option<String> {
    let tags = sheet_view_tags(xml)?;
    let mut edits = Vec::new();
    for tag in &tags.views {
        if let Some(value) = tab_selected_value(xml, tag) {
            if is_selected {
                edits.push((value, "1".to_string()));
            } else if is_true(&xml[value.clone()]) {
                // The attribute goes with the space before it, so that selecting
                // and clearing a tab gives the original text.
                let name = tag.start + xml[tag.start..value.start].rfind("tabSelected")?;
                let start = xml[..name].trim_end().len();
                edits.push((start..value.end + 1, String::new()));
            }
        } else if is_selected {
            // Behind the element name.
            let name = xml[tag.clone()].find(|c: char| c.is_whitespace() || c == '/' || c == '>');
            let at = tag.start + name?;
            edits.push((at..at, " tabSelected=\"1\"".to_string()));
        }
    }
    if !tags.is_listed && is_selected {
        let (at, prefix) = (tags.place?, &tags.prefix);
        let view = format!(
            "<{prefix}sheetViews><{prefix}sheetView tabSelected=\"1\" workbookViewId=\"0\"/>\
             </{prefix}sheetViews>"
        );
        edits.push((at..at, view));
    }
    crate::vml::splice(xml, edits).filter(|new| new != xml)
}

/// The `sheetViews` element `views` of a streamed sheet with the tab selected or
/// not.
pub(super) fn select_streamed_tab(views: &mut Option<String>, is_selected: bool) {
    const ROOT: [&str; 2] = ["<worksheet>", "<sheetData/></worksheet>"];
    let [start, end] = ROOT;
    let sheet = format!("{start}{}{end}", views.as_deref().unwrap_or(""));
    let selected = with_tab_selected(&sheet, is_selected);
    if let Some(new) = selected
        .as_deref()
        .and_then(|sheet| sheet.strip_prefix(start)?.strip_suffix(end))
    {
        *views = Some(new.to_string());
    }
}

impl Workbook {
    /// Get the name of the active sheet.
    pub fn get_active_sheet(&self) -> &str {
        let idx = crate::sheet::active_sheet_index(&self.workbook_xml);
        self.worksheets
            .get(idx)
            .map(|(n, _)| n.as_str())
            .or_else(|| self.worksheets.first().map(|(n, _)| n.as_str()))
            .unwrap_or("")
    }

    /// Set the active sheet by name.
    ///
    /// Its tab becomes the only selected one, because Excel edits all selected
    /// sheets together. A sheet part that cannot be read keeps its state.
    pub fn set_active_sheet(&mut self, name: &str) -> Result<()> {
        let idx = crate::sheet::find_sheet_index(&self.worksheets, name).ok_or_else(|| {
            Error::SheetNotFound {
                name: name.to_string(),
            }
        })?;
        crate::sheet::set_active_sheet_index(&mut self.workbook_xml, idx as u32);
        self.select_only_tab(idx);
        Ok(())
    }

    /// Select the tab of the sheet at `idx` and no other one.
    fn select_only_tab(&mut self, idx: usize) {
        for other in 0..self.worksheets.len() {
            self.select_tab(other, other == idx);
        }
    }

    /// Adapt the active tabs of all workbook windows after the sheet at
    /// `deleted` went. A window that showed it gets the next visible sheet, or
    /// else the nearest visible one before it. If that is the first window, the
    /// tab of the new sheet becomes the only selected one.
    pub(super) fn replace_deleted_active_sheet(&mut self, deleted: usize) {
        let sheets = &self.workbook_xml.sheets.sheets;
        let count = sheets.len();
        let replacement = |tab: usize| {
            let start = tab.min(count);
            let mut after = start..count;
            let next = after.find(|&idx| is_visible(&sheets[idx]));
            next.or_else(|| (0..start).rev().find(|&idx| is_visible(&sheets[idx])))
                .unwrap_or_else(|| start.min(count.saturating_sub(1)))
        };
        let adapted = |tab: usize| match tab {
            tab if tab == deleted || tab > count => replacement(tab),
            tab if tab > deleted => tab - 1,
            tab => tab,
        };

        let old = crate::sheet::active_sheet_index(&self.workbook_xml);
        let new = adapted(old);
        let book_views = self.workbook_xml.book_views.iter_mut();
        for view in book_views.flat_map(|views| views.workbook_views.iter_mut().skip(1)) {
            let tab = view.active_tab.unwrap_or(0) as usize;
            if adapted(tab) != tab {
                view.active_tab = Some(adapted(tab) as u32);
            }
        }
        if new != old {
            crate::sheet::set_active_sheet_index(&mut self.workbook_xml, new as u32);
        }
        if old == deleted || old > count {
            self.select_only_tab(new);
        }
    }

    /// Select the tab of the sheet at `idx` or not. Returns `None` when its part
    /// cannot be read.
    ///
    /// An unchanged sheet gets the new flag in the text it was read from. It
    /// stays unchanged, so a save writes all of its rows, also those behind the
    /// `sheet_rows` limit, and the text of a chart sheet can be changed too.
    fn select_tab(&mut self, idx: usize, is_selected: bool) -> Option<()> {
        if let Some(streamed) = self.streamed_sheets.get_mut(&idx) {
            select_streamed_tab(&mut streamed.sheet_views_xml, is_selected);
            return Some(());
        }
        let is_dirty = self.sheet_dirty.get(idx).copied().unwrap_or(true);
        let is_included = self.sheet_included.get(idx).copied().unwrap_or(true);
        let is_placeholder = !is_included && self.loaded_worksheet(idx).is_none();
        if is_dirty && is_placeholder && self.sheet_rows_limit.is_none() {
            // A save would read this sheet from the package again.
            self.ensure_hydrated(idx).ok()?;
        }

        let loaded = self
            .loaded_worksheet(idx)
            .map(crate::sheet::is_tab_selected);
        if !(is_dirty && loaded.is_some()) {
            let was_selected = match loaded {
                Some(was_selected) => was_selected,
                None => is_tab_selected(&self.sheet_head(idx)?)?,
            };
            if was_selected == is_selected {
                return Some(());
            }
            let patched = with_tab_selected(&self.sheet_text(idx)?, is_selected)?;
            *self.raw_sheet_xml.get_mut(idx)? = Some(patched.into_bytes());
        }
        if loaded.is_some() {
            let worksheet = self.worksheets[idx].1.get_mut()?;
            crate::sheet::set_tab_selected(worksheet, is_selected);
        }
        Some(())
    }

    /// The text of an unchanged sheet part, at least up to its `sheetData`.
    fn sheet_head(&self, idx: usize) -> Option<Cow<'_, str>> {
        if let Some(Some(bytes)) = self.raw_sheet_xml.get(idx) {
            return std::str::from_utf8(bytes).ok().map(Cow::Borrowed);
        }
        let source = self.sheet_source(idx)?;
        let head = source.xml_part_head(&self.sheet_part_path(idx), &self.limits.open);
        String::from_utf8(head.ok()?).ok().map(Cow::Owned)
    }

    /// The whole text of an unchanged sheet part.
    fn sheet_text(&self, idx: usize) -> Option<Cow<'_, str>> {
        use std::io::Read as _;

        if let Some(Some(bytes)) = self.raw_sheet_xml.get(idx) {
            return std::str::from_utf8(bytes).ok().map(Cow::Borrowed);
        }
        let text = self.sheet_source(idx)?.parse_xml_part(
            &self.sheet_part_path(idx),
            &self.limits.open,
            self.limits.event_buffer,
            |reader| {
                let mut text = String::new();
                reader.read_to_string(&mut text)?;
                Ok(text)
            },
        );
        text.ok().map(Cow::Owned)
    }

    /// The package that holds the part of the sheet at `idx`.
    fn sheet_source(&self, idx: usize) -> Option<&PackageSource> {
        let is_package_backed = self.sheet_package_backed.get(idx).copied();
        let source = self.package_source.as_ref();
        source.filter(|_| is_package_backed.unwrap_or(false))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn worksheet(content: &str) -> String {
        format!("<?xml version=\"1.0\"?>\n<!-- <sheetViews/> --><w>{content}<sheetData/></w>")
    }

    #[test]
    fn only_the_flag_of_the_first_window_changes() {
        for (views, selected, cleared) in [
            (
                "<sheetViews><sheetView tabSelected='1' workbookViewId='0'/></sheetViews>",
                None,
                Some("<sheetViews><sheetView workbookViewId='0'/></sheetViews>"),
            ),
            (
                "<sheetPr/><sheetViews><sheetView zoomScale=\"80\" tabSelected=\"0\" workbookViewId=\"0\"><pane/></sheetView></sheetViews>",
                Some("<sheetPr/><sheetViews><sheetView zoomScale=\"80\" tabSelected=\"1\" workbookViewId=\"0\"><pane/></sheetView></sheetViews>"),
                None,
            ),
            (
                "<sheetViews><sheetView workbookViewId=\"0\" /><sheetView tabSelected=\"1\" workbookViewId=\"1\"/></sheetViews>",
                Some("<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\" /><sheetView tabSelected=\"1\" workbookViewId=\"1\"/></sheetViews>"),
                None,
            ),
            (
                "<sheetViews><sheetView\n workbookViewId=\"1\"/><sheetView tabSelected = \"true\"\n workbookViewId=\"0\"></sheetView></sheetViews>",
                None,
                Some("<sheetViews><sheetView\n workbookViewId=\"1\"/><sheetView\n workbookViewId=\"0\"></sheetView></sheetViews>"),
            ),
            (
                "<sheetPr/><dimension ref=\"A1\"/><cols/>",
                Some("<sheetPr/><dimension ref=\"A1\"/><sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews><cols/>"),
                None,
            ),
        ] {
            let input = worksheet(views);
            let expect = |expected: Option<&str>| expected.map(worksheet);
            let is_selected = |xml: &str| is_tab_selected(xml).unwrap();
            // A flag of "true" already means a selected tab.
            let is_on = is_selected(&input);
            if !is_on {
                assert_eq!(with_tab_selected(&input, true), expect(selected), "{views}");
            }
            assert_eq!(with_tab_selected(&input, false), expect(cleared), "{views}");
            assert_eq!(is_on, selected.is_none(), "{views}");
        }
    }

    #[test]
    fn views_are_found_under_any_prefix_and_not_elsewhere() {
        let xml = "\u{feff}<x:worksheet xmlns:x=\"m\"><x:sheetViews><x:sheetView workbookViewId=\"0\"/></x:sheetViews><x:sheetData/></x:worksheet>";
        let new = with_tab_selected(xml, true).unwrap();
        assert_eq!(
            new,
            xml.replace("<x:sheetView w", "<x:sheetView tabSelected=\"1\" w")
        );
        let xml = "<x:worksheet xmlns:x=\"m\"><x:sheetData/></x:worksheet>";
        let new = with_tab_selected(xml, true).unwrap();
        assert!(
            new.contains("<x:sheetViews><x:sheetView tabSelected=\"1\" workbookViewId=\"0\"/></x:sheetViews><x:sheetData/>"),
            "{new}"
        );

        // Not a view of the sheet itself.
        let custom = "<w><sheetData/><customSheetViews><sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews></customSheetViews></w>";
        assert_eq!(is_tab_selected(custom), Some(false));
        assert_eq!(is_tab_selected("<w><sheetViews><sheetView"), None);
        assert_eq!(with_tab_selected("<w><sheetViews/></w>", true), None);
    }

    #[test]
    fn a_streamed_sheet_keeps_its_frozen_panes() {
        let mut views = None;
        select_streamed_tab(&mut views, false);
        assert_eq!(views, None);
        select_streamed_tab(&mut views, true);
        let selected =
            "<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews>";
        assert_eq!(views.as_deref(), Some(selected));

        let frozen =
            "<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\"/></sheetView></sheetViews>";
        let mut views = Some(frozen.to_string());
        select_streamed_tab(&mut views, true);
        select_streamed_tab(&mut views, false);
        assert_eq!(views.as_deref(), Some(frozen));
    }
}
