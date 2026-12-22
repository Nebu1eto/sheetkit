//! The relationships of the sheets and the indexes of the hyperlinks that use
//! them.

use std::collections::HashMap;
use std::ops::{Deref, DerefMut};
use std::sync::{Mutex, PoisonError};

use sheetkit_xml::relationships::Relationships;
use sheetkit_xml::worksheet::WorksheetXml;

use crate::hyperlink::{HyperlinkIndex, HyperlinkRefKey};
use crate::workbook_paths::default_relationships;

/// Worksheet relationships by sheet index.
///
/// The hyperlink index of a sheet is built by the first call that searches its
/// links. All mutable access to the relationships drops the indexes. Code that
/// changes the links in a worksheet, or replaces the worksheet, calls
/// [`Self::forget_links`].
#[derive(Default)]
pub(super) struct SheetRelationships {
    by_sheet: HashMap<usize, Relationships>,
    links: Mutex<HashMap<usize, HyperlinkIndex>>,
}

impl From<HashMap<usize, Relationships>> for SheetRelationships {
    fn from(by_sheet: HashMap<usize, Relationships>) -> Self {
        Self {
            by_sheet,
            links: Mutex::default(),
        }
    }
}

impl Deref for SheetRelationships {
    type Target = HashMap<usize, Relationships>;

    fn deref(&self) -> &Self::Target {
        &self.by_sheet
    }
}

impl DerefMut for SheetRelationships {
    fn deref_mut(&mut self) -> &mut Self::Target {
        self.indexes().clear();
        &mut self.by_sheet
    }
}

impl<'r> IntoIterator for &'r SheetRelationships {
    type Item = (&'r usize, &'r Relationships);
    type IntoIter = std::collections::hash_map::Iter<'r, usize, Relationships>;

    fn into_iter(self) -> Self::IntoIter {
        self.by_sheet.iter()
    }
}

impl SheetRelationships {
    /// The hyperlink indexes by sheet index.
    fn indexes(&mut self) -> &mut HashMap<usize, HyperlinkIndex> {
        self.links.get_mut().unwrap_or_else(PoisonError::into_inner)
    }

    /// Drop the hyperlink index of the sheet at `sheet_idx`.
    pub(super) fn forget_links(&mut self, sheet_idx: usize) {
        self.indexes().remove(&sheet_idx);
    }

    /// Read with the hyperlink index of `worksheet`, the sheet at `sheet_idx`.
    /// `key` is what `read` looks up.
    pub(super) fn read_links<R>(
        &self,
        sheet_idx: usize,
        worksheet: &WorksheetXml,
        key: Option<HyperlinkRefKey>,
        read: impl FnOnce(&HyperlinkIndex, &Relationships) -> R,
    ) -> R {
        let no_relationships = default_relationships();
        let relationships = self.by_sheet.get(&sheet_idx).unwrap_or(&no_relationships);
        let mut indexes = self.links.lock().unwrap_or_else(PoisonError::into_inner);
        let index = indexes
            .remove(&sheet_idx)
            .filter(|index| index.is_current(worksheet, relationships, std::iter::once(key)))
            .unwrap_or_else(|| HyperlinkIndex::build(worksheet, relationships));
        read(indexes.entry(sheet_idx).or_insert(index), relationships)
    }

    /// Change the links of `worksheet`, the sheet at `sheet_idx`, through their
    /// index. `keys` are those that `edit` looks up.
    pub(super) fn edit_links<R>(
        &mut self,
        sheet_idx: usize,
        worksheet: &mut WorksheetXml,
        keys: impl Iterator<Item = Option<HyperlinkRefKey>>,
        edit: impl FnOnce(&mut HyperlinkIndex, &mut WorksheetXml, &mut Relationships) -> R,
    ) -> R {
        // Out of the map while it changes, so that a panic leaves no index.
        let index = self.indexes().remove(&sheet_idx);
        let relationships = self
            .by_sheet
            .entry(sheet_idx)
            .or_insert_with(default_relationships);
        let mut index = index
            .filter(|index| index.is_current(worksheet, relationships, keys))
            .unwrap_or_else(|| HyperlinkIndex::build(worksheet, relationships));
        let result = edit(&mut index, worksheet, relationships);
        self.indexes().insert(sheet_idx, index);
        result
    }
}

#[cfg(test)]
mod tests;
