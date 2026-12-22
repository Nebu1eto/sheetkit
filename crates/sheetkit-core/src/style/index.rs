//! Finds equal entries in the style tables without comparing them all.
//!
//! [`StyleTables`] keeps the index beside the style sheet. The functions that
//! get both only append to the tables, and the index reads what a table gained
//! before each search. All other mutable access drops the index.

use std::collections::BTreeSet;
use std::hash::{BuildHasher, DefaultHasher, Hash, Hasher, RandomState};
use std::ops::{Deref, DerefMut};

use sheetkit_xml::styles::{
    Alignment, Border, BorderSide, Color, Dxf, Fill, Font, GradientFill, NumFmt, PatternFill,
    Protection, StyleSheet, Xf,
};

use super::{
    borders_equal, fills_equal, flag_is_on, fonts_equal, has_other_code, lowest_free_num_fmt_id,
    theme_scheme, underline_kind, vertical_position, xfs_equal, CUSTOM_NUM_FMT_BASE,
};

/// Tables of at most this many entries are searched one by one, which costs
/// less than an index. Tests index every table.
const SHORT_TABLE: usize = if cfg!(test) { 0 } else { 16 };

/// The style sheet of a workbook and the index of its tables.
#[derive(Default)]
pub(crate) struct StyleTables {
    sheet: StyleSheet,
    index: Option<Box<StyleIndex>>,
}

impl StyleTables {
    /// The style sheet and its index, for a function that only appends to the
    /// tables.
    pub(crate) fn indexed(&mut self) -> (&mut StyleSheet, &mut StyleIndex) {
        (&mut self.sheet, self.index.get_or_insert_default())
    }
}

impl From<StyleSheet> for StyleTables {
    fn from(sheet: StyleSheet) -> Self {
        Self { sheet, index: None }
    }
}

impl Deref for StyleTables {
    type Target = StyleSheet;

    fn deref(&self) -> &StyleSheet {
        &self.sheet
    }
}

impl DerefMut for StyleTables {
    fn deref_mut(&mut self) -> &mut StyleSheet {
        self.index = None;
        &mut self.sheet
    }
}

/// Where equal entries of the style tables are. Every search returns what a
/// search from the start of the table returns.
pub(crate) struct StyleIndex {
    /// Longest table that is searched one by one.
    scan_up_to: usize,
    fonts: TableIndex,
    fills: TableIndex,
    borders: TableIndex,
    cell_xfs: TableIndex,
    dxfs: TableIndex,
    num_fmt_codes: TableIndex,
    num_fmt_ids: TableIndex,
    dxf_codes: TableIndex,
    used_ids: UsedNumFmtIds,
}

impl Default for StyleIndex {
    fn default() -> Self {
        Self {
            scan_up_to: SHORT_TABLE,
            fonts: TableIndex::default(),
            fills: TableIndex::default(),
            borders: TableIndex::default(),
            cell_xfs: TableIndex::default(),
            dxfs: TableIndex::default(),
            num_fmt_codes: TableIndex::default(),
            num_fmt_ids: TableIndex::default(),
            dxf_codes: TableIndex::default(),
            used_ids: UsedNumFmtIds::default(),
        }
    }
}

impl StyleIndex {
    /// An index for a single call on a style sheet without one: it searches
    /// every table from its start.
    pub(crate) fn scanning() -> Self {
        Self {
            scan_up_to: usize::MAX,
            ..Self::default()
        }
    }

    /// Position of the first font that looks like `wanted`.
    pub(super) fn font(&mut self, fonts: &[Font], wanted: &Font) -> Option<usize> {
        self.fonts.find(
            self.scan_up_to,
            fonts,
            |state| hash_font(wanted, state),
            hash_font,
            |font| fonts_equal(font, wanted),
        )
    }

    /// Position of the first fill equal to `wanted`.
    pub(super) fn fill(&mut self, fills: &[Fill], wanted: &Fill) -> Option<usize> {
        self.fills.find(
            self.scan_up_to,
            fills,
            |state| hash_fill(wanted, state),
            hash_fill,
            |fill| fills_equal(fill, wanted),
        )
    }

    /// Position of the first border that looks like `wanted`.
    pub(super) fn border(&mut self, borders: &[Border], wanted: &Border) -> Option<usize> {
        self.borders.find(
            self.scan_up_to,
            borders,
            |state| hash_border(wanted, state),
            hash_border,
            |border| borders_equal(border, wanted),
        )
    }

    /// Position of the first cell format that `is_wanted` accepts, which must be
    /// one that [`xfs_equal`] finds equal to `wanted`.
    pub(super) fn cell_xf(
        &mut self,
        xfs: &[Xf],
        wanted: &Xf,
        is_wanted: impl Fn(&Xf) -> bool,
    ) -> Option<usize> {
        self.cell_xfs.find(
            self.scan_up_to,
            xfs,
            |state| hash_xf(wanted, state),
            hash_xf,
            |xf| xfs_equal(xf, wanted) && is_wanted(xf),
        )
    }

    /// Position of the first differential format equal to `wanted`.
    pub(crate) fn dxf(&mut self, dxfs: &[Dxf], wanted: &Dxf) -> Option<usize> {
        self.dxfs.find(
            self.scan_up_to,
            dxfs,
            |state| hash_dxf(wanted, state),
            hash_dxf,
            |dxf| dxf == wanted,
        )
    }

    /// The first number format of `numFmts` that shows `code` in every version
    /// of Excel.
    pub(crate) fn num_fmt_by_code<'s>(
        &mut self,
        stylesheet: &'s StyleSheet,
        code: &str,
    ) -> Option<&'s NumFmt> {
        let formats = num_fmts(stylesheet);
        let position = self.num_fmt_codes.find(
            self.scan_up_to,
            formats,
            |state| code.hash(state),
            |format, state| format.format_code.hash(state),
            |format| format.format_code == code && !has_other_code(format),
        );
        formats.get(position?)
    }

    /// The definition of number format `id` in `numFmts`. The first one wins.
    pub(crate) fn num_fmt_by_id<'s>(
        &mut self,
        stylesheet: &'s StyleSheet,
        id: u32,
    ) -> Option<&'s NumFmt> {
        let formats = num_fmts(stylesheet);
        let position = self.num_fmt_ids.find(
            self.scan_up_to,
            formats,
            |state| id.hash(state),
            |format, state| format.num_fmt_id.hash(state),
            |format| format.num_fmt_id == id,
        );
        formats.get(position?)
    }

    /// The number format of the first differential format that shows `code` in
    /// every version of Excel.
    pub(crate) fn dxf_num_fmt_by_code<'s>(
        &mut self,
        stylesheet: &'s StyleSheet,
        code: &str,
    ) -> Option<&'s NumFmt> {
        let dxfs = dxfs(stylesheet);
        let position = self.dxf_codes.find(
            self.scan_up_to,
            dxfs,
            |state| Some(code).hash(state),
            |dxf, state| {
                let format = dxf.num_fmt.as_ref();
                format.map(|format| format.format_code.as_str()).hash(state);
            },
            |dxf| {
                let format = dxf.num_fmt.as_ref();
                format.is_some_and(|format| format.format_code == code && !has_other_code(format))
            },
        );
        dxfs.get(position?)?.num_fmt.as_ref()
    }

    /// The lowest ID >= 164 that no number format defines and no cell,
    /// cell-style, or differential format refers to.
    pub(super) fn lowest_free_num_fmt_id(&mut self, stylesheet: &StyleSheet) -> Option<u32> {
        if self.scan_up_to == usize::MAX {
            return lowest_free_num_fmt_id(stylesheet);
        }
        self.used_ids.read(stylesheet);
        let id = self.used_ids.lowest_free();
        debug_assert_eq!(id, lowest_free_num_fmt_id(stylesheet), "stale style index");
        id
    }

    /// The highest ID that a number format or a differential format defines.
    pub(crate) fn highest_num_fmt_id(&mut self, stylesheet: &StyleSheet) -> Option<u32> {
        let scan = || {
            let dxf_formats = dxfs(stylesheet).iter();
            let dxf_formats = dxf_formats.filter_map(|dxf| dxf.num_fmt.as_ref());
            let formats = num_fmts(stylesheet).iter().chain(dxf_formats);
            formats.map(|format| format.num_fmt_id).max()
        };
        if self.scan_up_to == usize::MAX {
            return scan();
        }
        self.used_ids.read(stylesheet);
        let id = self.used_ids.highest_defined;
        debug_assert_eq!(id, scan(), "stale style index");
        id
    }
}

fn num_fmts(stylesheet: &StyleSheet) -> &[NumFmt] {
    let formats = stylesheet.num_fmts.as_ref();
    formats.map_or(&[], |formats| &formats.num_fmts)
}

fn dxfs(stylesheet: &StyleSheet) -> &[Dxf] {
    let dxfs = stylesheet.dxfs.as_ref();
    dxfs.map_or(&[], |dxfs| &dxfs.dxfs)
}

/// The entries of one append-only table by the hash of what they are compared by.
#[derive(Default)]
struct TableIndex {
    hasher: RandomState,
    /// Hash and position.
    entries: BTreeSet<(u64, usize)>,
    /// How many entries of the table `entries` covers.
    covered: usize,
}

impl TableIndex {
    /// Position of the first entry of `table` that `is_wanted` accepts. Such an
    /// entry must have the hash of `wanted`.
    fn find<T>(
        &mut self,
        scan_up_to: usize,
        table: &[T],
        wanted: impl Fn(&mut DefaultHasher),
        hash: impl Fn(&T, &mut DefaultHasher),
        is_wanted: impl Fn(&T) -> bool,
    ) -> Option<usize> {
        if table.len() <= scan_up_to {
            return table.iter().position(is_wanted);
        }
        debug_assert!(self.covered <= table.len(), "a style table lost entries");
        for (position, entry) in table.iter().enumerate().skip(self.covered) {
            count_visit();
            let mut state = self.hasher.build_hasher();
            hash(entry, &mut state);
            self.entries.insert((state.finish(), position));
        }
        self.covered = table.len();

        let mut state = self.hasher.build_hasher();
        wanted(&mut state);
        let key = state.finish();
        let same_hash = self.entries.range((key, 0)..=(key, usize::MAX));
        let found = same_hash
            .map(|(_, position)| *position)
            .inspect(|_| count_visit())
            .find(|position| table.get(*position).is_some_and(&is_wanted));
        debug_assert_eq!(found, table.iter().position(is_wanted), "stale style index");
        found
    }
}

/// The number format IDs in use, from the four tables that name them.
#[derive(Default)]
struct UsedNumFmtIds {
    /// How many number formats, cell formats, cell style formats and
    /// differential formats are read.
    covered: [usize; 4],
    /// Custom IDs in use, except those below `first_unchecked`.
    used: BTreeSet<u32>,
    /// How many IDs from the first custom one on are known to be in use.
    first_unchecked: u32,
    /// The highest ID that a number format or a differential format defines.
    highest_defined: Option<u32>,
}

impl UsedNumFmtIds {
    /// Read the entries that the tables gained.
    fn read(&mut self, stylesheet: &StyleSheet) {
        let style_xfs = stylesheet.cell_style_xfs.as_ref();
        let style_xfs = style_xfs.map_or(&[][..], |styles| &styles.xfs);
        let (num_fmts, cell_xfs) = (num_fmts(stylesheet), &stylesheet.cell_xfs.xfs);
        let dxfs = dxfs(stylesheet);
        let [read_num_fmts, read_cell_xfs, read_style_xfs, read_dxfs] = self.covered;
        self.covered = [num_fmts.len(), cell_xfs.len(), style_xfs.len(), dxfs.len()];

        let defined = num_fmts.iter().skip(read_num_fmts);
        let dxf_formats = dxfs.iter().skip(read_dxfs);
        let defined = defined.chain(dxf_formats.filter_map(|dxf| dxf.num_fmt.as_ref()));
        for format in defined {
            count_visit();
            self.highest_defined = self.highest_defined.max(Some(format.num_fmt_id));
            self.add(format.num_fmt_id);
        }
        let cell_xfs = cell_xfs.iter().skip(read_cell_xfs);
        for xf in cell_xfs.chain(style_xfs.iter().skip(read_style_xfs)) {
            count_visit();
            self.add(xf.num_fmt_id.unwrap_or(0));
        }
    }

    fn add(&mut self, id: u32) {
        let offset = id.checked_sub(CUSTOM_NUM_FMT_BASE);
        if offset.is_some_and(|offset| offset >= self.first_unchecked) {
            self.used.insert(id);
        }
    }

    /// The lowest custom ID that is not in use.
    fn lowest_free(&mut self) -> Option<u32> {
        loop {
            let id = CUSTOM_NUM_FMT_BASE.checked_add(self.first_unchecked)?;
            // An entry that is still to come may use this ID, so it stays the
            // next one to check.
            if !self.used.remove(&id) {
                return Some(id);
            }
            count_visit();
            self.first_unchecked += 1;
        }
    }
}

// The functions below hash only what the comparisons in `style.rs` look at, in
// the form in which they compare it, so equal entries have equal hashes. A
// property that is left out here only makes a search slower.

fn hash_number(number: Option<f64>, state: &mut DefaultHasher) {
    // Zero and minus zero are equal.
    number.map(|number| (number + 0.0).to_bits()).hash(state);
}

fn hash_color(color: &Option<Color>, state: &mut DefaultHasher) {
    color.is_some().hash(state);
    let Some(Color {
        auto,
        indexed,
        rgb,
        theme,
        tint,
    }) = color
    else {
        return;
    };
    (auto, indexed, rgb, theme).hash(state);
    hash_number(*tint, state);
}

fn hash_font(font: &Font, state: &mut DefaultHasher) {
    let Font {
        b,
        i,
        strike,
        condense,
        extend,
        outline,
        shadow,
        u,
        vert_align,
        sz,
        color,
        name,
        family,
        charset,
        scheme,
    } = font;
    [b, i, strike, condense, extend, outline, shadow]
        .map(flag_is_on)
        .hash(state);
    underline_kind(u).hash(state);
    vertical_position(vert_align).hash(state);
    hash_number(sz.as_ref().map(|size| size.val), state);
    hash_color(color, state);
    name.as_ref().map(|name| &name.val).hash(state);
    family.as_ref().map_or(0, |family| family.val).hash(state);
    charset.as_ref().map(|charset| charset.val).hash(state);
    theme_scheme(scheme).hash(state);
}

fn hash_fill(fill: &Fill, state: &mut DefaultHasher) {
    let Fill {
        pattern_fill,
        gradient_fill,
    } = fill;
    (pattern_fill.is_some(), gradient_fill.is_some()).hash(state);
    if let Some(PatternFill {
        pattern_type,
        fg_color,
        bg_color,
    }) = pattern_fill
    {
        pattern_type.hash(state);
        hash_color(fg_color, state);
        hash_color(bg_color, state);
    }
    if let Some(GradientFill {
        gradient_type,
        degree,
        left,
        right,
        top,
        bottom,
        stops,
    }) = gradient_fill
    {
        gradient_type.hash(state);
        for number in [degree, left, right, top, bottom] {
            hash_number(*number, state);
        }
        for stop in stops {
            hash_number(Some(stop.position), state);
            (&stop.color.rgb, stop.color.theme, stop.color.indexed).hash(state);
        }
    }
}

fn hash_border(border: &Border, state: &mut DefaultHasher) {
    let Border {
        diagonal_up,
        diagonal_down,
        outline,
        start,
        end,
        left,
        right,
        top,
        bottom,
        diagonal,
        vertical,
        horizontal,
    } = border;
    diagonal_up.unwrap_or(false).hash(state);
    diagonal_down.unwrap_or(false).hash(state);
    outline.unwrap_or(true).hash(state);
    for side in [
        start, end, left, right, top, bottom, diagonal, vertical, horizontal,
    ] {
        side.is_some().hash(state);
        if let Some(BorderSide { style, color }) = side {
            style.hash(state);
            hash_color(color, state);
        }
    }
}

fn hash_xf(xf: &Xf, state: &mut DefaultHasher) {
    let Xf {
        num_fmt_id,
        font_id,
        fill_id,
        border_id,
        xf_id: _,
        apply_number_format: _,
        apply_font: _,
        apply_fill: _,
        apply_border: _,
        apply_alignment: _,
        apply_protection,
        quote_prefix,
        pivot_button,
        alignment,
        protection,
        ext_lst,
    } = xf;
    (num_fmt_id, font_id, fill_id, border_id).hash(state);
    (apply_protection, quote_prefix).hash(state);
    pivot_button.unwrap_or(false).hash(state);
    hash_alignment(alignment, state);
    hash_protection(protection, state);
    ext_lst.is_some().hash(state);
}

fn hash_alignment(alignment: &Option<Alignment>, state: &mut DefaultHasher) {
    alignment.is_some().hash(state);
    if let Some(Alignment {
        horizontal,
        vertical,
        wrap_text,
        text_rotation,
        indent,
        shrink_to_fit,
        relative_indent,
        justify_last_line,
        reading_order,
    }) = alignment
    {
        (horizontal, vertical, wrap_text, text_rotation, indent).hash(state);
        (shrink_to_fit, relative_indent).hash(state);
        (justify_last_line, reading_order).hash(state);
    }
}

fn hash_protection(protection: &Option<Protection>, state: &mut DefaultHasher) {
    let values = protection.as_ref();
    let values = values.map(|Protection { locked, hidden }| (locked, hidden));
    values.hash(state);
}

fn hash_dxf(dxf: &Dxf, state: &mut DefaultHasher) {
    let Dxf {
        font,
        num_fmt,
        fill,
        alignment,
        border,
        protection,
        ext_lst,
    } = dxf;
    (font.is_some(), fill.is_some(), border.is_some()).hash(state);
    if let Some(font) = font {
        hash_font(font, state);
    }
    if let Some(fill) = fill {
        hash_fill(fill, state);
    }
    if let Some(border) = border {
        hash_border(border, state);
    }
    let num_fmt = num_fmt.as_ref();
    num_fmt
        .map(|format| (format.num_fmt_id, &format.format_code))
        .hash(state);
    hash_alignment(alignment, state);
    hash_protection(protection, state);
    ext_lst.is_some().hash(state);
}

#[cfg(test)]
thread_local! {
    /// How many table entries this thread has compared or indexed.
    static VISITED: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Count one entry for the tests that bound the work.
fn count_visit() {
    #[cfg(test)]
    VISITED.with(|visited| visited.set(visited.get() + 1));
}

#[cfg(test)]
mod reference;
#[cfg(test)]
mod tests;
