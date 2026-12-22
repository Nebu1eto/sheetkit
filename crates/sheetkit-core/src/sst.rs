//! Runtime shared string table.
//!
//! The [`SharedStringTable`] provides an efficient in-memory index for looking
//! up and inserting shared strings. It bridges the gap between the XML-level
//! [`sheetkit_xml::shared_strings::Sst`] and the high-level cell API.

use std::collections::HashMap;
use std::sync::Arc;

use sheetkit_xml::shared_strings::{Si, Sst, T};

use crate::rich_text::{xml_to_run, RichTextRun};
use crate::utils::needs_space_preserve;

/// Runtime shared string table for efficient string lookup and insertion.
///
/// Maintains both an ordered list of strings (for index-based lookup) and a
/// reverse hash map (for deduplication when inserting). Uses `Arc<str>` so that
/// both collections share the same string allocation. Original [`Si`] items
/// loaded from file are preserved so that `to_sst()` can reuse them without
/// cloning the string data a second time.
#[derive(Debug)]
pub struct SharedStringTable {
    /// Changed only by `push`, so an item keeps its index and its content.
    read_data: Arc<SharedStringReadData>,
    /// Number of items taken from the part the table was loaded from.
    loaded_len: usize,
    /// Dedup index, built from `read_data` on the first insertion.
    index: Option<Box<DedupIndex>>,
}

/// Reverse lookup used to deduplicate insertions.
#[derive(Debug, Default)]
struct DedupIndex {
    /// Entries without rich-text runs or phonetic guides.
    plain: HashMap<Arc<str>, usize>,
    /// Entries with runs or phonetic guides, keyed on a serialization of the
    /// full `Si` (text, run formatting, and phonetic content) so that such an
    /// entry never collides with a plain entry or with one that differs in
    /// any of these.
    rich: HashMap<String, usize>,
}

impl DedupIndex {
    /// Index every item in order; the first of equal items wins.
    fn build(data: &SharedStringReadData) -> Self {
        let mut index = Self {
            plain: HashMap::with_capacity(data.strings.len()),
            rich: HashMap::new(),
        };
        for (idx, (text, si)) in data.strings.iter().zip(&data.si_items).enumerate() {
            match si {
                Some(si) if !si.r.is_empty() || !si.r_ph.is_empty() => {
                    index.rich.entry(rich_key(si)).or_insert(idx);
                }
                _ => {
                    index.plain.entry(Arc::clone(text)).or_insert(idx);
                }
            }
        }
        index
    }
}

#[derive(Debug, Clone)]
struct SharedStringReadData {
    strings: Vec<Arc<str>>,
    /// Original or constructed Si items, parallel to `strings`.
    /// `None` for plain-text items; boxed because most items are plain.
    si_items: Vec<Option<Box<Si>>>,
}

impl SharedStringTable {
    /// Create a new, empty shared string table.
    pub fn new() -> Self {
        Self {
            read_data: Arc::new(SharedStringReadData {
                strings: Vec::new(),
                si_items: Vec::new(),
            }),
            loaded_len: 0,
            index: None,
        }
    }

    /// Build from an XML [`Sst`], taking ownership to avoid cloning items.
    ///
    /// Plain-text items consume the `t.value` String directly (zero-copy into
    /// `Arc<str>`). Rich-text items concatenate direct text and all run texts;
    /// phonetic text is kept on the item but is not part of its string.
    /// Pre-sizes internal containers. The dedup index is built on the first
    /// insertion.
    pub fn from_sst(sst: Sst) -> Self {
        let cap = sst.items.len();
        let mut strings = Vec::with_capacity(cap);
        let mut si_items: Vec<Option<Box<Si>>> = Vec::with_capacity(cap);

        for mut si in sst.items {
            let is_rich = !si.r.is_empty();
            let has_space_attr = si.t.as_ref().is_some_and(|t| t.xml_space.is_some());
            let preserve_si = is_rich || has_space_attr || si.has_phonetics();

            let text: Arc<str> = if preserve_si {
                // Rich, space-preserved, or phonetic: extract text without
                // consuming the Si, since we need to store it.
                si_to_string(&si).into()
            } else if let Some(ref mut t) = si.t {
                // Plain text: take ownership of the string to avoid cloning.
                std::mem::take(&mut t.value).into()
            } else {
                // Empty item.
                Arc::from("")
            };

            if preserve_si {
                si_items.push(Some(Box::new(si)));
            } else {
                si_items.push(None);
            }
            strings.push(text);
        }

        Self {
            loaded_len: strings.len(),
            read_data: Arc::new(SharedStringReadData { strings, si_items }),
            index: None,
        }
    }

    /// Convert back to an XML [`Sst`] struct for serialization.
    ///
    /// Reuses stored [`Si`] items for entries loaded from file. Builds new
    /// `Si` items only for strings added at runtime.
    pub fn to_sst(&self) -> Sst {
        let items: Vec<Si> = self
            .read_data
            .strings
            .iter()
            .enumerate()
            .map(|(idx, s)| {
                if let Some(ref si) = self.read_data.si_items[idx] {
                    Si::clone(si)
                } else {
                    Si {
                        t: Some(T {
                            xml_space: if needs_space_preserve(s) {
                                Some("preserve".to_string())
                            } else {
                                None
                            },
                            value: s.to_string(),
                        }),
                        ..Default::default()
                    }
                }
            })
            .collect();

        let len = items.len() as u32;
        Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(len),
            unique_count: Some(len),
            items,
        }
    }

    /// The root attributes [`Self::to_sst`] builds.
    pub(crate) fn xml_root(&self) -> sheetkit_xml::sst_writer::SharedStringsRoot<'static> {
        let len = self.read_data.strings.len() as u32;
        sheetkit_xml::sst_writer::SharedStringsRoot {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML,
            count: Some(len),
            unique_count: Some(len),
        }
    }

    /// The items [`Self::to_sst`] builds, borrowed in order.
    pub(crate) fn xml_items(
        &self,
    ) -> impl Iterator<Item = sheetkit_xml::sst_writer::SharedStringItem<'_>> {
        use sheetkit_xml::sst_writer::SharedStringItem;

        self.read_data.strings.iter().enumerate().map(|(idx, s)| {
            match self.read_data.si_items[idx] {
                Some(ref si) => SharedStringItem::Item(si),
                None => SharedStringItem::Text {
                    xml_space: needs_space_preserve(s).then_some("preserve"),
                    value: s,
                },
            }
        })
    }

    /// Get a string by its index.
    pub fn get(&self, index: usize) -> Option<&str> {
        self.read_data.strings.get(index).map(|s| &**s)
    }

    /// Add a string by reference, returning its index.
    ///
    /// If the string already exists, the existing index is returned (dedup).
    pub fn add(&mut self, s: &str) -> usize {
        if let Some(&idx) = self.index_mut().plain.get(s) {
            return idx;
        }
        let rc: Arc<str> = s.into();
        let idx = self.push(Arc::clone(&rc), None);
        self.index_mut().plain.insert(rc, idx);
        idx
    }

    /// Add a string by value, returning its index.
    ///
    /// Avoids one allocation compared to `add()` when the caller already
    /// owns a `String`.
    pub fn add_owned(&mut self, s: String) -> usize {
        if let Some(&idx) = self.index_mut().plain.get(s.as_str()) {
            return idx;
        }
        let rc: Arc<str> = s.into();
        let idx = self.push(Arc::clone(&rc), None);
        self.index_mut().plain.insert(rc, idx);
        idx
    }

    /// Add rich text runs, returning the SST index.
    ///
    /// Deduplication considers both the text and the run formatting, so a
    /// rich entry is never shared with a plain entry of the same text.
    pub fn add_rich_text(&mut self, runs: &[RichTextRun]) -> usize {
        let si = crate::rich_text::runs_to_si(runs);
        if si.r.is_empty() {
            let plain: String = runs.iter().map(|r| r.text.as_str()).collect();
            return self.add_owned(plain);
        }
        let key = rich_key(&si);
        if let Some(&idx) = self.index_mut().rich.get(&key) {
            return idx;
        }
        let idx = self.push(si_to_string(&si).into(), Some(Box::new(si)));
        self.index_mut().rich.insert(key, idx);
        idx
    }

    /// Append an item and return its index. This is the only change a table
    /// supports: worksheets refer to items by index, and [`Self::is_as_loaded`]
    /// detects changes by the number of items.
    fn push(&mut self, text: Arc<str>, si: Option<Box<Si>>) -> usize {
        let data = Arc::make_mut(&mut self.read_data);
        let idx = data.strings.len();
        data.strings.push(text);
        data.si_items.push(si);
        idx
    }

    /// Whether the table holds exactly the items it was loaded with, so that
    /// the part it was loaded from still describes it.
    pub(crate) fn is_as_loaded(&self) -> bool {
        debug_assert_eq!(self.read_data.strings.len(), self.read_data.si_items.len());
        debug_assert!(self.read_data.strings.len() >= self.loaded_len);
        self.read_data.strings.len() == self.loaded_len
    }

    /// Get rich text runs for an SST entry, if it has formatting.
    ///
    /// Returns `None` for plain-text entries.
    pub fn get_rich_text(&self, index: usize) -> Option<Vec<RichTextRun>> {
        self.read_data
            .si_items
            .get(index)
            .and_then(|opt| opt.as_ref())
            .filter(|si| !si.r.is_empty())
            .map(|si| si.r.iter().map(xml_to_run).collect())
    }

    /// Number of unique strings.
    pub fn len(&self) -> usize {
        self.read_data.strings.len()
    }

    /// Returns `true` if the table contains no strings.
    pub fn is_empty(&self) -> bool {
        self.read_data.strings.is_empty()
    }

    /// Create a read-only clone suitable for use by an owned stream reader.
    ///
    /// Shares the immutable lookup data in O(1) and omits the dedup index,
    /// which a reader never needs. Later workbook mutation uses
    /// copy-on-write so the snapshot remains stable.
    pub(crate) fn clone_for_read(&self) -> Self {
        Self {
            read_data: Arc::clone(&self.read_data),
            loaded_len: self.loaded_len,
            index: None,
        }
    }

    /// The dedup index, built from the stored items on first use.
    fn index_mut(&mut self) -> &mut DedupIndex {
        let data = &self.read_data;
        self.index
            .get_or_insert_with(|| Box::new(DedupIndex::build(data)))
    }

    #[cfg(test)]
    fn shares_read_storage_with(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.read_data, &other.read_data)
    }
}

impl Default for SharedStringTable {
    fn default() -> Self {
        Self::new()
    }
}

/// Build the dedup key of an item with runs or phonetic guides from its full
/// structure.
fn rich_key(si: &Si) -> String {
    format!("{si:?}")
}

/// Extract the plain-text content of a shared string item.
///
/// Concatenate the direct text, when present, with all rich-text runs.
fn si_to_string(si: &Si) -> String {
    let mut text =
        si.t.as_ref()
            .map(|value| value.value.clone())
            .unwrap_or_default();
    for run in &si.r {
        text.push_str(&run.t.value);
    }
    text
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;
    use sheetkit_xml::shared_strings::{Si, Sst, R, T};

    /// `needs_space_preserve` written as separate checks.
    fn reference_needs_space_preserve(s: &str) -> bool {
        s.starts_with(' ')
            || s.ends_with(' ')
            || s.contains("  ")
            || s.contains('\n')
            || s.contains('\r')
            || s.contains('\t')
    }

    #[test]
    fn needs_space_preserve_matches_reference_check() {
        const ALPHABET: [&str; 8] = [" ", "\n", "\t", "\r", "a", "\u{e9}", "\u{3000}", "\u{a0}"];
        let mut values = vec![String::new()];
        let mut previous = vec![String::new()];
        for _ in 0..6 {
            let mut next = Vec::with_capacity(previous.len() * ALPHABET.len());
            for prefix in &previous {
                for piece in ALPHABET {
                    next.push(format!("{prefix}{piece}"));
                }
            }
            values.extend(next.iter().cloned());
            previous = next;
        }
        let mut preserved = 0usize;
        for value in &values {
            let expected = reference_needs_space_preserve(value);
            assert_eq!(needs_space_preserve(value), expected, "{value:?}");
            preserved += usize::from(expected);
        }
        assert!(preserved > 0 && preserved < values.len());
    }

    #[test]
    fn carriage_return_only_values_survive_a_save() {
        for value in ["\r", "\r\r", "\r\r\r"] {
            let mut workbook = crate::workbook::Workbook::new();
            workbook
                .set_cell_value(
                    "Sheet1",
                    "A1",
                    crate::cell::CellValue::String(value.to_string()),
                )
                .unwrap();
            let bytes = workbook.save_to_buffer().unwrap();
            let reopened = crate::workbook::Workbook::open_from_buffer(&bytes).unwrap();
            assert_eq!(
                reopened.get_cell_value("Sheet1", "A1").unwrap(),
                crate::cell::CellValue::String(value.to_string()),
                "{value:?}"
            );
        }
    }

    #[test]
    fn test_sst_new_is_empty() {
        let table = SharedStringTable::new();
        assert!(table.is_empty());
        assert_eq!(table.len(), 0);
    }

    #[test]
    fn test_sst_add_returns_index() {
        let mut table = SharedStringTable::new();
        assert_eq!(table.add("hello"), 0);
        assert_eq!(table.add("world"), 1);
        assert_eq!(table.add("foo"), 2);
        assert_eq!(table.len(), 3);
    }

    /// Reference dedup over a list of (text, rich key) entries: the first
    /// equal entry of the same kind, or a new index.
    fn reference_index(
        entries: &mut Vec<(String, Option<String>)>,
        entry: (String, Option<String>),
    ) -> usize {
        match entries.iter().position(|existing| *existing == entry) {
            Some(index) => index,
            None => {
                entries.push(entry);
                entries.len() - 1
            }
        }
    }

    #[test]
    fn lazy_index_matches_eager_dedup() {
        let plain = |text: &str| Si {
            t: Some(T {
                xml_space: None,
                value: text.to_string(),
            }),
            ..Default::default()
        };
        let spaced = |text: &str| Si {
            t: Some(T {
                xml_space: Some("preserve".to_string()),
                value: text.to_string(),
            }),
            ..Default::default()
        };
        let rich = |text: &str| Si {
            r: vec![R {
                t: T {
                    xml_space: None,
                    value: text.to_string(),
                },
                ..Default::default()
            }],
            ..Default::default()
        };
        let items = vec![
            plain("a"),
            plain("b"),
            plain("a"),
            rich("a"),
            rich("a"),
            spaced(" a"),
            plain(" a"),
            rich("c"),
            plain("c"),
        ];
        let mut entries: Vec<(String, Option<String>)> = Vec::new();
        for si in &items {
            let text = si_to_string(si);
            let key = (!si.r.is_empty()).then(|| rich_key(si));
            // Loaded items keep their positions even when they repeat.
            entries.push((text, key));
        }
        let mut table = SharedStringTable::from_sst(Sst {
            items,
            ..Sst::default()
        });

        let rich_run = |text: &str| RichTextRun {
            text: text.to_string(),
            font: None,
            size: None,
            bold: true,
            italic: false,
            color: None,
        };
        enum Op {
            Add(&'static str),
            Owned(&'static str),
            Rich(&'static str),
        }
        let ops = [
            Op::Add("a"),
            Op::Owned("b"),
            Op::Add(" a"),
            Op::Add("c"),
            Op::Rich("a"),
            Op::Rich("a"),
            Op::Add("new"),
            Op::Owned("new"),
            Op::Rich("new"),
            Op::Add("a"),
        ];
        for op in ops {
            let (actual, entry) = match op {
                Op::Add(text) => (table.add(text), (text.to_string(), None)),
                Op::Owned(text) => (table.add_owned(text.to_string()), (text.to_string(), None)),
                Op::Rich(text) => {
                    let runs = [rich_run(text)];
                    let si = crate::rich_text::runs_to_si(&runs);
                    let key = rich_key(&si);
                    (table.add_rich_text(&runs), (text.to_string(), Some(key)))
                }
            };
            assert_eq!(actual, reference_index(&mut entries, entry));
        }
        assert_eq!(table.len(), entries.len());
    }

    #[test]
    fn read_snapshot_is_o1_and_copy_on_write() {
        let mut table = SharedStringTable::new();
        table.add("original");
        let snapshot = table.clone_for_read();
        assert!(table.shares_read_storage_with(&snapshot));

        table.add("later");
        assert!(!table.shares_read_storage_with(&snapshot));
        assert_eq!(snapshot.len(), 1);
        assert_eq!(snapshot.get(0), Some("original"));
        assert_eq!(snapshot.get(1), None);
    }

    #[test]
    fn only_new_items_change_a_loaded_table() {
        let part = r#"<sst><si><t>plain</t></si><si><r><rPr><b/></rPr><t>rich</t></r></si><si><t>plain</t></si></sst>"#;
        let rich = |text: &str| RichTextRun {
            text: text.to_string(),
            font: None,
            size: None,
            bold: true,
            italic: false,
            color: None,
        };
        let load = || SharedStringTable::from_sst(quick_xml::de::from_str(part).unwrap());

        let mut table = load();
        assert!(table.is_as_loaded());
        assert_eq!(table.add("plain"), 0);
        assert_eq!(table.add_owned("plain".to_string()), 0);
        assert_eq!(table.add_rich_text(&[rich("rich")]), 1);
        assert!(table.is_as_loaded());
        assert!(table.clone_for_read().is_as_loaded());

        table.add("new");
        assert!(!table.is_as_loaded());
        assert!(!table.clone_for_read().is_as_loaded());
        let mut table = load();
        table.add_owned("new".to_string());
        assert!(!table.is_as_loaded());
        let mut table = load();
        table.add_rich_text(&[rich("new")]);
        assert!(!table.is_as_loaded());
    }

    #[test]
    fn test_sst_add_deduplicates() {
        let mut table = SharedStringTable::new();
        assert_eq!(table.add("hello"), 0);
        assert_eq!(table.add("world"), 1);
        assert_eq!(table.add("hello"), 0); // duplicate -> same index
        assert_eq!(table.len(), 2); // only 2 unique strings
    }

    #[test]
    fn test_sst_add_owned() {
        let mut table = SharedStringTable::new();
        assert_eq!(table.add_owned("hello".to_string()), 0);
        assert_eq!(table.add_owned("world".to_string()), 1);
        assert_eq!(table.add_owned("hello".to_string()), 0); // dedup
        assert_eq!(table.len(), 2);
        assert_eq!(table.get(0), Some("hello"));
        assert_eq!(table.get(1), Some("world"));
    }

    #[test]
    fn test_sst_get() {
        let mut table = SharedStringTable::new();
        table.add("alpha");
        table.add("beta");

        assert_eq!(table.get(0), Some("alpha"));
        assert_eq!(table.get(1), Some("beta"));
        assert_eq!(table.get(2), None);
    }

    #[test]
    fn test_sst_from_xml_and_back() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(3),
            unique_count: Some(3),
            items: vec![
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Name".to_string(),
                    }),
                    ..Default::default()
                },
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Age".to_string(),
                    }),
                    ..Default::default()
                },
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "City".to_string(),
                    }),
                    ..Default::default()
                },
            ],
        };

        let table = SharedStringTable::from_sst(xml_sst);
        assert_eq!(table.len(), 3);
        assert_eq!(table.get(0), Some("Name"));
        assert_eq!(table.get(1), Some("Age"));
        assert_eq!(table.get(2), Some("City"));

        // Convert back
        let back = table.to_sst();
        assert_eq!(back.items.len(), 3);
        assert_eq!(back.items[0].t.as_ref().unwrap().value, "Name");
        assert_eq!(back.items[1].t.as_ref().unwrap().value, "Age");
        assert_eq!(back.items[2].t.as_ref().unwrap().value, "City");
        assert_eq!(back.count, Some(3));
        assert_eq!(back.unique_count, Some(3));
    }

    #[test]
    fn test_sst_from_xml_rich_text() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(1),
            unique_count: Some(1),
            items: vec![Si {
                r: vec![
                    R {
                        t: T {
                            xml_space: None,
                            value: "Bold".to_string(),
                        },
                        ..Default::default()
                    },
                    R {
                        t: T {
                            xml_space: None,
                            value: " Normal".to_string(),
                        },
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
        };

        let table = SharedStringTable::from_sst(xml_sst);
        assert_eq!(table.len(), 1);
        assert_eq!(table.get(0), Some("Bold Normal"));
    }

    #[test]
    fn test_sst_default() {
        let table = SharedStringTable::default();
        assert!(table.is_empty());
    }

    #[test]
    fn test_add_rich_text() {
        let mut table = SharedStringTable::new();
        let runs = vec![
            RichTextRun {
                text: "Hello ".to_string(),
                font: None,
                size: None,
                bold: true,
                italic: false,
                color: None,
            },
            RichTextRun {
                text: "World".to_string(),
                font: None,
                size: None,
                bold: false,
                italic: false,
                color: None,
            },
        ];
        let idx = table.add_rich_text(&runs);
        assert_eq!(idx, 0);
        assert_eq!(table.get(0), Some("Hello World"));
        assert!(table.get_rich_text(0).is_some());
    }

    fn bold_run(text: &str) -> RichTextRun {
        RichTextRun {
            text: text.to_string(),
            font: None,
            size: None,
            bold: true,
            italic: false,
            color: None,
        }
    }

    #[test]
    fn plain_then_rich_with_same_text_keep_separate_entries() {
        let mut table = SharedStringTable::new();
        let plain = table.add("Hello");
        let rich = table.add_rich_text(&[bold_run("Hello")]);
        assert_ne!(plain, rich);
        assert!(table.get_rich_text(plain).is_none());
        let runs = table.get_rich_text(rich).unwrap();
        assert!(runs[0].bold);
        assert_eq!(table.len(), 2);

        let sst = table.to_sst();
        assert_eq!(sst.unique_count, Some(2));
        assert!(sst.items[plain].r.is_empty());
        assert_eq!(sst.items[rich].r.len(), 1);
    }

    #[test]
    fn rich_then_plain_with_same_text_keep_separate_entries() {
        let mut table = SharedStringTable::new();
        let rich = table.add_rich_text(&[bold_run("Hello")]);
        let plain = table.add("Hello");
        let plain_owned = table.add_owned("Hello".to_string());
        assert_ne!(plain, rich);
        assert_eq!(plain, plain_owned);
        assert!(table.get_rich_text(plain).is_none());
        assert!(table.get_rich_text(rich).is_some());
        assert_eq!(table.len(), 2);
    }

    #[test]
    fn rich_text_dedupes_on_formatting_not_just_text() {
        let mut table = SharedStringTable::new();
        let bold = table.add_rich_text(&[bold_run("Hi")]);
        let mut italic_run = bold_run("Hi");
        italic_run.bold = false;
        italic_run.italic = true;
        let italic = table.add_rich_text(&[italic_run]);
        assert_ne!(bold, italic);
        assert_eq!(table.add_rich_text(&[bold_run("Hi")]), bold);
        assert_eq!(table.len(), 2);
    }

    #[test]
    fn loaded_rich_item_does_not_capture_plain_add() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(1),
            unique_count: Some(1),
            items: vec![Si {
                r: vec![R {
                    t: T {
                        xml_space: None,
                        value: "Hello".to_string(),
                    },
                    ..Default::default()
                }],
                ..Default::default()
            }],
        };
        let mut table = SharedStringTable::from_sst(xml_sst);
        let plain = table.add("Hello");
        assert_eq!(plain, 1);
        assert!(table.get_rich_text(plain).is_none());
    }

    #[test]
    fn test_get_rich_text_none_for_plain() {
        let mut table = SharedStringTable::new();
        table.add("plain");
        assert!(table.get_rich_text(0).is_none());
    }

    #[test]
    fn test_rich_text_roundtrip_through_sst() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(1),
            unique_count: Some(1),
            items: vec![Si {
                r: vec![
                    R {
                        t: T {
                            xml_space: None,
                            value: "Bold".to_string(),
                        },
                        ..Default::default()
                    },
                    R {
                        t: T {
                            xml_space: None,
                            value: " Normal".to_string(),
                        },
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
        };
        let table = SharedStringTable::from_sst(xml_sst);
        let back = table.to_sst();
        assert!(back.items[0].t.is_none());
        assert_eq!(back.items[0].r.len(), 2);
    }

    #[test]
    fn test_space_preserve_roundtrip() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(1),
            unique_count: Some(1),
            items: vec![Si {
                t: Some(T {
                    xml_space: Some("preserve".to_string()),
                    value: " leading space".to_string(),
                }),
                ..Default::default()
            }],
        };
        let table = SharedStringTable::from_sst(xml_sst);
        let back = table.to_sst();
        assert_eq!(
            back.items[0].t.as_ref().unwrap().xml_space,
            Some("preserve".to_string())
        );
    }

    #[test]
    fn test_add_owned_then_to_sst() {
        let mut table = SharedStringTable::new();
        table.add_owned("test".to_string());
        let sst = table.to_sst();
        assert_eq!(sst.items.len(), 1);
        assert_eq!(sst.items[0].t.as_ref().unwrap().value, "test");
    }

    #[test]
    fn test_from_sst_zero_copy_plain_text() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(3),
            unique_count: Some(3),
            items: vec![
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Alpha".to_string(),
                    }),
                    ..Default::default()
                },
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Beta".to_string(),
                    }),
                    ..Default::default()
                },
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Gamma".to_string(),
                    }),
                    ..Default::default()
                },
            ],
        };
        let table = SharedStringTable::from_sst(xml_sst);
        assert_eq!(table.len(), 3);
        assert_eq!(table.get(0), Some("Alpha"));
        assert_eq!(table.get(1), Some("Beta"));
        assert_eq!(table.get(2), Some("Gamma"));
        let back = table.to_sst();
        assert_eq!(back.items[0].t.as_ref().unwrap().value, "Alpha");
        assert_eq!(back.items[1].t.as_ref().unwrap().value, "Beta");
        assert_eq!(back.items[2].t.as_ref().unwrap().value, "Gamma");
    }

    #[test]
    fn test_from_sst_mixed_plain_and_rich_text() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(3),
            unique_count: Some(3),
            items: vec![
                Si {
                    t: Some(T {
                        xml_space: None,
                        value: "Plain".to_string(),
                    }),
                    ..Default::default()
                },
                Si {
                    r: vec![
                        R {
                            t: T {
                                xml_space: None,
                                value: "Rich".to_string(),
                            },
                            ..Default::default()
                        },
                        R {
                            t: T {
                                xml_space: None,
                                value: " Text".to_string(),
                            },
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                },
                Si {
                    t: Some(T {
                        xml_space: Some("preserve".to_string()),
                        value: " spaced ".to_string(),
                    }),
                    ..Default::default()
                },
            ],
        };
        let table = SharedStringTable::from_sst(xml_sst);
        assert_eq!(table.len(), 3);
        assert_eq!(table.get(0), Some("Plain"));
        assert_eq!(table.get(1), Some("Rich Text"));
        assert_eq!(table.get(2), Some(" spaced "));
        assert!(table.get_rich_text(0).is_none());
        assert!(table.get_rich_text(1).is_some());
    }

    #[test]
    fn test_from_sst_empty_items() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(0),
            unique_count: Some(0),
            items: vec![],
        };
        let table = SharedStringTable::from_sst(xml_sst);
        assert!(table.is_empty());
    }

    #[test]
    fn test_from_sst_preserves_mixed_direct_and_rich_text() {
        let xml_sst = Sst {
            xmlns: sheetkit_xml::namespaces::SPREADSHEET_ML.to_string(),
            count: Some(1),
            unique_count: Some(1),
            items: vec![Si {
                t: Some(T {
                    xml_space: Some("preserve".to_string()),
                    value: " direct ".to_string(),
                }),
                r: vec![R {
                    t: T {
                        xml_space: Some("preserve".to_string()),
                        value: " rich ".to_string(),
                    },
                    ..Default::default()
                }],
                ..Default::default()
            }],
        };

        let table = SharedStringTable::from_sst(xml_sst);
        assert_eq!(table.get(0), Some(" direct  rich "));
        let roundtripped = table.to_sst();
        assert_eq!(roundtripped.items[0].t.as_ref().unwrap().value, " direct ");
        assert_eq!(roundtripped.items[0].r[0].t.value, " rich ");
    }

    /// A saved workbook whose shared string part is replaced by one holding
    /// `items`, with A1, A2, ... of Sheet1 showing them in order.
    pub(crate) fn package_with_shared_strings(items: &str, count: u32) -> Vec<u8> {
        use std::io::{Read as _, Write as _};

        let mut workbook = crate::workbook::Workbook::new();
        for row in 1..=count {
            let value = crate::cell::CellValue::String(format!("text {row}"));
            workbook
                .set_cell_value("Sheet1", &format!("A{row}"), value)
                .unwrap();
        }
        let saved = workbook.save_to_buffer().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(saved)).unwrap();
        let mut output = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).unwrap();
            let name = entry.name().to_string();
            let mut data = Vec::new();
            entry.read_to_end(&mut data).unwrap();
            if name == "xl/sharedStrings.xml" {
                data = format!(
                    "<sst xmlns=\"{}\">{items}</sst>",
                    sheetkit_xml::namespaces::SPREADSHEET_ML
                )
                .into_bytes();
            }
            output
                .start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            output.write_all(&data).unwrap();
        }
        output.finish().unwrap().into_inner()
    }

    /// The shared string part of a saved workbook.
    pub(crate) fn shared_strings_part(package: &[u8]) -> String {
        use std::io::Read as _;

        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(package)).unwrap();
        let mut part = archive.by_name("xl/sharedStrings.xml").unwrap();
        let mut xml = String::new();
        part.read_to_string(&mut xml).unwrap();
        xml
    }

    #[test]
    fn phonetic_guides_stay_out_of_the_value_and_survive_an_edit() {
        const TOKYO: &str = "\u{6771}\u{4eac}";
        let furigana = format!(
            r#"<si><t>{TOKYO}</t><rPh sb="0" eb="2"><t xml:space="preserve"> toukyou</t></rPh><phoneticPr fontId="1" type="Hiragana"/></si>"#
        );
        let package = package_with_shared_strings(&furigana, 1);
        let mut workbook = crate::workbook::Workbook::open_from_buffer(&package).unwrap();
        let text = crate::cell::CellValue::String(TOKYO.to_string());
        assert_eq!(workbook.get_cell_value("Sheet1", "A1").unwrap(), text);

        // The same text without a guide is a separate item.
        workbook
            .set_cell_value("Sheet1", "B1", text.clone())
            .unwrap();
        let saved = workbook.save_to_buffer().unwrap();
        let xml = shared_strings_part(&saved);
        assert!(xml.contains(&furigana), "{xml}");
        assert!(xml.contains(&format!("<si><t>{TOKYO}</t></si>")), "{xml}");

        let reopened = crate::workbook::Workbook::open_from_buffer(&saved).unwrap();
        for cell in ["A1", "B1"] {
            assert_eq!(reopened.get_cell_value("Sheet1", cell).unwrap(), text);
        }
    }

    #[test]
    fn malformed_phonetic_guides_do_not_prevent_opening() {
        for guide in [
            r#"<rPh sb="0" eb="1"/>"#,
            r#"<rPh sb="-1" eb="x"><t>p</t></rPh>"#,
            r#"<rPh><u/><t>p<b/>q</t><t>r</t>s</rPh>"#,
            r#"<phoneticPr/><phoneticPr fontId="x"/>"#,
        ] {
            let items = format!("<si><t>a</t>{guide}</si><si><r><t>b</t></r>{guide}</si>");
            let package = package_with_shared_strings(&items, 2);
            let workbook = crate::workbook::Workbook::open_from_buffer(&package)
                .unwrap_or_else(|error| panic!("{guide}: {error}"));
            for (cell, text) in [("A1", "a"), ("A2", "b")] {
                let value = workbook.get_cell_value("Sheet1", cell).unwrap();
                assert_eq!(value.to_string(), text, "{guide}");
            }
            let saved = workbook.save_to_buffer().unwrap();
            crate::workbook::Workbook::open_from_buffer(&saved)
                .unwrap_or_else(|error| panic!("{guide}: {error}"));
        }
    }

    #[test]
    fn dedup_separates_guides_but_reuses_items_with_settings_only() {
        let part = concat!(
            r#"<sst><si><t>a</t><rPh sb="0" eb="1"><t>x</t></rPh></si>"#,
            r#"<si><t>b</t><phoneticPr fontId="1"/></si></sst>"#
        );
        let mut table = SharedStringTable::from_sst(quick_xml::de::from_str(part).unwrap());
        assert_eq!(table.add("b"), 1);
        assert_eq!(table.add("a"), 2);
        assert_eq!(table.get(0), Some("a"));
        assert_eq!(table.to_sst().items[0].r_ph[0].t.value, "x");
    }
}
