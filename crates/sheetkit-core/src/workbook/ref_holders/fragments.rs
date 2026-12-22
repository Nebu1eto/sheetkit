//! References in worksheet content that SheetKit keeps as XML fragments.

use super::*;

/// Namespace of the `f` and `sqref` elements in worksheet extensions.
const EXCEL_MAIN_NS: &str = "http://schemas.microsoft.com/office/excel/2006/main";

/// The items of a list element that must not be written without any.
fn list_item(element: &str) -> Option<&'static str> {
    Some(match element {
        "protectedRanges" => "protectedRange",
        "ignoredErrors" => "ignoredError",
        "cellWatches" => "cellWatch",
        "smartTags" => "cellSmartTags",
        "dataRefs" => "dataRef",
        "rowBreaks" | "colBreaks" => "brk",
        _ => return None,
    })
}

/// The prefix of a qualified name, empty when it has none.
fn prefix(name: &str) -> &str {
    name.split_once(':').map_or("", |(prefix, _)| prefix)
}

/// The prefix that `element` itself binds to [`EXCEL_MAIN_NS`].
fn excel_main_prefix(element: &XmlFragment) -> Option<String> {
    let mut attributes = element.attributes.iter();
    let (name, _) = attributes.find(|(name, uri)| {
        uri == EXCEL_MAIN_NS && (name == "xmlns" || name.starts_with("xmlns:"))
    })?;
    Some(name.strip_prefix("xmlns:").unwrap_or("").to_string())
}

/// The text of an element without child elements.
fn text_content(element: &XmlFragment) -> Option<String> {
    let mut content = String::new();
    for child in &element.children {
        match child {
            XmlFragmentChild::Text(text) => content.push_str(text),
            XmlFragmentChild::Element(_) => return None,
        }
    }
    Some(content)
}

/// Whether a consolidation source has a relationship, which names another
/// workbook.
fn names_external_book(source: &XmlFragment) -> bool {
    let mut names = source.attributes.iter().map(|(name, _)| name.as_str());
    names.any(|name| name.ends_with(":id") && prefix(name) != "xmlns")
}

impl Walk<'_> {
    /// Visit the references in `element`, a worksheet child that SheetKit does
    /// not model, and in its descendants. Returns `false` when the cells it
    /// belongs to are gone.
    ///
    /// Form controls and embedded objects are visited with their VML shapes.
    pub(super) fn opaque(&mut self, element: &mut XmlFragment, own: Option<usize>) -> Result<bool> {
        let name = element.local_name().to_string();
        let is_left = match name.as_str() {
            "controls" | "oleObjects" => return Ok(true),
            "protectedRange" | "ignoredError" => {
                self.attribute(element, "sqref", Holder::OpaqueSqref, RefKind::Sqref, own)?
            }
            "sortState" | "sortCondition" => {
                self.attribute(element, "ref", Holder::FilterSort, RefKind::Range, own)?
            }
            "cellWatch" | "cellSmartTags" => {
                self.attribute(element, "r", Holder::OpaqueCell, RefKind::Cell, own)?
            }
            "scenarios" => {
                // The result cells are optional.
                let (holder, kind) = (Holder::OpaqueSqref, RefKind::Sqref);
                if !self.attribute(element, "sqref", holder, kind, own)? && self.applies() {
                    element.attributes.retain(|(name, _)| name != "sqref");
                }
                true
            }
            "inputCells" => {
                let is_deleted = matches!(element.attr("deleted"), Some("1" | "true"));
                if !is_deleted
                    && !self.attribute(element, "r", Holder::OpaqueCell, RefKind::Cell, own)?
                    && self.applies()
                {
                    element.set_attr("deleted", "1".to_string());
                }
                true
            }
            "dataRef" => {
                let holder = Holder::ConsolidationSource;
                let owner = self.consolidation_sheet(element, own);
                self.attribute(element, "ref", holder, RefKind::Range, owner)?
                    && (names_external_book(element)
                        || self.attribute(element, "sheet", holder, RefKind::SheetName, None)?)
            }
            "pane" | "customSheetView" => {
                let holder = Holder::ViewTopLeft;
                self.attribute(element, "topLeftCell", holder, RefKind::Cell, own)?;
                true
            }
            "selection" => {
                let holder = Holder::Selection;
                self.attribute(element, "activeCell", holder, RefKind::Cell, own)?;
                self.attribute(element, "sqref", holder, RefKind::Sqref, own)?;
                true
            }
            "autoFilter" => return self.opaque_filter(element, own),
            "rowBreaks" | "colBreaks" => {
                let band = if name == "rowBreaks" {
                    row_band
                } else {
                    column_band
                };
                return self.opaque_breaks(element, band, own);
            }
            _ => true,
        };
        if !is_left {
            return Ok(false);
        }
        let removed = self.retain(&mut element.children, |walk, child| match child {
            XmlFragmentChild::Element(child) => walk.opaque(child, own),
            XmlFragmentChild::Text(_) => Ok(true),
        })?;
        Ok(!removed || update_list(element))
    }

    /// Visit an attribute that holds references. Returns whether its cells
    /// still exist; a missing attribute names none.
    fn attribute(
        &mut self,
        element: &mut XmlFragment,
        name: &str,
        holder: Holder,
        kind: RefKind,
        owner: Option<usize>,
    ) -> Result<bool> {
        let Some(value) = element.attr(name) else {
            return Ok(true);
        };
        match self.ask(holder, kind, owner, value)? {
            SiteOutcome::Keep => {}
            SiteOutcome::Replace(new) => {
                if self.applies() {
                    element.set_attr(name, new);
                }
            }
            SiteOutcome::RemoveHolder => return Ok(false),
        }
        Ok(true)
    }

    /// The sheet that a data consolidation reads: the one it names or its own;
    /// `None` for another workbook.
    fn consolidation_sheet(&self, source: &XmlFragment, own: Option<usize>) -> Option<usize> {
        if names_external_book(source) {
            return None;
        }
        let Some(sheet) = source.attr("sheet") else {
            return own;
        };
        let mut sheets = self.sheet_names.iter();
        sheets.position(|name| crate::sheet::sheet_names_equal(name, sheet))
    }

    /// Visit the auto filter of a custom sheet view.
    fn opaque_filter(&mut self, element: &mut XmlFragment, own: Option<usize>) -> Result<bool> {
        let Some(mut range) = element.attr("ref").map(str::to_string) else {
            return Ok(true);
        };
        let Some(columns) = self.filter_range(&mut range, own)? else {
            return Ok(false);
        };
        if self.applies() {
            element.set_attr("ref", range);
        }
        self.retain(&mut element.children, |walk, child| match child {
            XmlFragmentChild::Element(child) => walk.filter_child(child, columns, own),
            XmlFragmentChild::Text(_) => Ok(true),
        })?;
        Ok(true)
    }

    /// Visit a child of an auto filter whose first column was `columns.0` and
    /// becomes `columns.1`.
    pub(super) fn filter_child(
        &mut self,
        child: &mut XmlFragment,
        columns: (u32, u32),
        own: Option<usize>,
    ) -> Result<bool> {
        if child.local_name() != "filterColumn" {
            return self.opaque(child, own);
        }
        let id = child.attr("colId").and_then(|id| id.parse::<u32>().ok());
        let band = id
            .and_then(|id| columns.0.checked_add(id))
            .and_then(column_band);
        let Some(mut band) = band else {
            return Ok(true);
        };
        if !self.visit(Holder::FilterColumn, RefKind::Range, own, &mut band)? {
            return Ok(false);
        }
        let new_id = band_number(&band).and_then(|column| column.checked_sub(columns.1));
        if self.applies() && new_id != id {
            if let Some(new_id) = new_id {
                child.set_attr("colId", new_id.to_string());
            }
        }
        Ok(true)
    }

    /// Visit the page breaks of a custom sheet view.
    fn opaque_breaks(
        &mut self,
        element: &mut XmlFragment,
        band: fn(u32) -> Option<String>,
        own: Option<usize>,
    ) -> Result<bool> {
        let removed = self.retain(&mut element.children, |walk, child| {
            let XmlFragmentChild::Element(item) = child else {
                return Ok(true);
            };
            let Some(id) = item.attr("id").and_then(|id| id.parse().ok()) else {
                return Ok(true);
            };
            let Some(new_id) = walk.page_break(id, band, own)? else {
                return Ok(false);
            };
            if walk.applies() && new_id != id {
                item.set_attr("id", new_id.to_string());
            }
            Ok(true)
        })?;
        Ok(!removed || update_list(element))
    }

    /// Visit the references in an `ext` element of the worksheet. Returns
    /// `false` when nothing is left in it.
    pub(super) fn extension(
        &mut self,
        element: &mut XmlFragment,
        own: Option<usize>,
    ) -> Result<bool> {
        self.extension_element(element, None, Holder::Extension, own)
    }

    /// Visit the `xm:f` and `xm:sqref` elements in `element`, where `xm` is
    /// the prefix that the enclosing elements bind to [`EXCEL_MAIN_NS`].
    /// Returns `false` when `element` has to go: an element goes with its
    /// `xm:sqref`, a list with its last item, and a sparkline group with its
    /// list.
    fn extension_element(
        &mut self,
        element: &mut XmlFragment,
        xm: Option<&str>,
        holder: Holder,
        own: Option<usize>,
    ) -> Result<bool> {
        let declared = excel_main_prefix(element);
        let xm = declared.as_deref().or(xm);
        if xm == Some(prefix(&element.name)) {
            let kind = match element.local_name() {
                "f" => Some(RefKind::Formula),
                "sqref" => Some(RefKind::Sqref),
                _ => None,
            };
            if let Some(kind) = kind {
                return self.element_text(element, holder, kind, own);
            }
        }
        let holder = match element.local_name() {
            "sparkline" => Holder::Sparkline,
            "dataValidation" => Holder::ExtDataValidation,
            "conditionalFormatting" => Holder::ExtConditionalFormat,
            _ => holder,
        };
        let mut is_needed = false;
        let removed = self.retain(&mut element.children, |walk, child| {
            let XmlFragmentChild::Element(child) = child else {
                return Ok(true);
            };
            let is_left = walk.extension_element(child, xm, holder, own)?;
            if !is_left {
                is_needed |= matches!(child.local_name(), "sqref" | "sparklines");
            }
            Ok(is_left)
        })?;
        if !removed {
            return Ok(true);
        }
        let children = element.children.iter();
        let left = children
            .filter(|child| matches!(child, XmlFragmentChild::Element(_)))
            .count();
        if element.attr("count").is_some() {
            element.set_attr("count", left.to_string());
        }
        Ok(left > 0 && !is_needed)
    }

    /// Visit the text of an element. Returns whether its cells still exist.
    fn element_text(
        &mut self,
        element: &mut XmlFragment,
        holder: Holder,
        kind: RefKind,
        own: Option<usize>,
    ) -> Result<bool> {
        let Some(mut text) = text_content(element).filter(|text| !text.is_empty()) else {
            return Ok(true);
        };
        let outcome = self.ask(holder, kind, own, &text)?;
        if let SiteOutcome::Replace(new) = outcome {
            if self.applies() {
                text = new;
                element.children = vec![XmlFragmentChild::Text(text)];
            }
            return Ok(true);
        }
        Ok(outcome != SiteOutcome::RemoveHolder)
    }
}

/// Correct the counts of a list element after items were removed. Returns
/// whether it still has the items that its kind requires.
fn update_list(element: &mut XmlFragment) -> bool {
    let Some(item) = list_item(element.local_name()) else {
        return true;
    };
    let left = element.children_named(item).count();
    let manual = element
        .children_named(item)
        .filter(|item| matches!(item.attr("man"), Some("1" | "true")))
        .count();
    for (name, count) in [("count", left), ("manualBreakCount", manual)] {
        if element.attr(name).is_some() {
            element.set_attr(name, count.to_string());
        }
    }
    left > 0
}
