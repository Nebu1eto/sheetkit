//! SVG renderer for worksheet visual output.
//!
//! Generates an SVG string from worksheet data including cell values,
//! column widths, row heights, cell styles (fonts, fills, borders),
//! optional gridlines, and optional row/column headers.

use std::collections::HashMap;

use crate::cell::MAX_EXACT_INTEGER_F64;
use crate::error::{Error, Result};
use crate::resource::{
    ResourceCategory, ResourceDimension, ResourceLimitError, ResourceOperation, ResourceStage,
};
use crate::row::get_row_height;
use crate::sst::SharedStringTable;
use crate::style::{
    border_style_at, fill_style_at, font_style_at, xf_alignment_style, AlignmentStyle,
    BorderLineStyle, BorderStyle, FillStyle, FontStyle, HorizontalAlign, PatternType, StyleColor,
    VerticalAlign,
};
use crate::theme::{default_theme_colors, resolve_theme_color};
use crate::traversal::{CheckedRect, TraversalLimits};
use crate::utils::cell_ref::{cell_name_to_coordinates, column_number_to_name};
use sheetkit_xml::styles::{Color, StyleSheet, Xf};
use sheetkit_xml::theme::ThemeColors;
use sheetkit_xml::worksheet::{Cell, CellTypeTag, InlineString, Row, WorksheetXml};

/// Default column width in pixels (approximately 8.43 characters at 7px each).
const DEFAULT_COL_WIDTH_PX: f64 = 64.0;

/// Default row height in pixels (15 points).
const DEFAULT_ROW_HEIGHT_PX: f64 = 20.0;

/// Pixel width of the row/column header gutter area.
const HEADER_WIDTH: f64 = 40.0;
const HEADER_HEIGHT: f64 = 20.0;

const HEADER_BG_COLOR: &str = "#F0F0F0";
const HEADER_TEXT_COLOR: &str = "#666666";
const GRIDLINE_COLOR: &str = "#D0D0D0";

/// Maximum size of one non-streaming SVG result.
pub const MAX_SVG_OUTPUT_BYTES: u64 = 64 * 1024 * 1024;

struct SvgOutput {
    value: String,
    limit: u64,
    base_offset: u64,
}

impl SvgOutput {
    const fn new(limit: u64) -> Self {
        Self {
            value: String::new(),
            limit,
            base_offset: 0,
        }
    }

    fn stage(&self) -> Self {
        Self {
            value: String::new(),
            limit: self.limit,
            base_offset: self.observed_len(),
        }
    }

    /// Like [`Self::stage`], reusing `buffer`'s allocation.
    fn stage_with(&self, mut buffer: String) -> Self {
        buffer.clear();
        Self {
            value: buffer,
            limit: self.limit,
            base_offset: self.observed_len(),
        }
    }

    /// Return `true` when `additional` more bytes stay within the limit.
    fn fits(&self, additional: usize) -> bool {
        self.observed_len()
            .saturating_add(u64::try_from(additional).unwrap_or(u64::MAX))
            <= self.limit
    }

    /// Push formatted text as one piece, formatting into a reusable buffer
    /// instead of allocating a new `String` per call.
    fn push_fmt(&mut self, scratch: &mut String, args: std::fmt::Arguments<'_>) -> Result<()> {
        use std::fmt::Write as _;
        scratch.clear();
        scratch
            .write_fmt(args)
            .map_err(|_| Error::Internal("SVG formatting failed".to_string()))?;
        self.push_str(scratch)
    }

    fn push_str(&mut self, value: &str) -> Result<()> {
        let additional = u64::try_from(value.len()).unwrap_or(u64::MAX);
        self.ensure_additional(additional)?;

        self.value
            .try_reserve(value.len())
            .map_err(|_| Error::Internal("SVG output allocation failed".to_string()))?;
        self.value.push_str(value);
        Ok(())
    }

    /// Push a run of unescaped characters with the same limit outcome as
    /// pushing them one character at a time: a run that fits is pushed
    /// whole; otherwise characters are pushed individually so the error
    /// reports the same observed length.
    fn push_chars(&mut self, run: &str) -> Result<()> {
        let observed = self
            .observed_len()
            .saturating_add(u64::try_from(run.len()).unwrap_or(u64::MAX));
        if observed <= self.limit {
            return self.push_str(run);
        }
        for c in run.chars() {
            let mut encoded = [0; 4];
            self.push_str(c.encode_utf8(&mut encoded))?;
        }
        Ok(())
    }

    /// Push `value`, replacing each character for which `escape` returns a
    /// replacement. Equivalent to pushing every character or replacement
    /// individually, including the limit error.
    fn push_escaped(
        &mut self,
        value: &str,
        escape: impl Fn(char) -> Option<&'static str>,
    ) -> Result<()> {
        let mut start = 0;
        for (index, c) in value.char_indices() {
            if let Some(replacement) = escape(c) {
                if start < index {
                    self.push_chars(&value[start..index])?;
                }
                self.push_str(replacement)?;
                start = index + c.len_utf8();
            }
        }
        if start < value.len() {
            self.push_chars(&value[start..])?;
        }
        Ok(())
    }

    fn ensure_additional(&self, additional: u64) -> Result<()> {
        let observed = self.observed_len().saturating_add(additional);
        if observed > self.limit {
            return Err(svg_output_limit_error(self.limit, observed));
        }
        Ok(())
    }

    fn observed_len(&self) -> u64 {
        self.base_offset
            .saturating_add(u64::try_from(self.value.len()).unwrap_or(u64::MAX))
    }

    fn finish(self) -> String {
        self.value
    }
}

fn svg_output_limit_error(limit: u64, observed: u64) -> Error {
    let observed = observed.max(limit.saturating_add(1));
    match ResourceLimitError::exceeded(
        ResourceOperation::Render,
        ResourceCategory::Output,
        ResourceDimension::OutputBytes,
        limit,
        observed,
        Some(ResourceStage::Render),
    ) {
        Some(metadata) => metadata.into(),
        None => Error::Internal("invalid SVG output limit".to_string()),
    }
}

/// Conversion factor from Excel column width units to pixels.
/// Excel column width is in "number of characters" based on the default font.
/// The approximate conversion is: pixels = width * 7 + 5 (for padding).
fn col_width_to_px(width: f64) -> f64 {
    width * 7.0 + 5.0
}

/// Conversion factor from Excel row height (points) to pixels.
/// 1 point = 4/3 pixels at 96 DPI.
fn row_height_to_px(height: f64) -> f64 {
    height * 4.0 / 3.0
}

/// Options for rendering a worksheet to SVG.
pub struct RenderOptions {
    /// Name of the sheet to render. Required.
    pub sheet_name: String,
    /// Optional cell range to render (e.g. "A1:F20"). None renders the used range.
    pub range: Option<String>,
    /// Whether to draw gridlines between cells.
    pub show_gridlines: bool,
    /// Whether to draw row and column headers (A, B, C... and 1, 2, 3...).
    pub show_headers: bool,
    /// Scale factor for the output (1.0 = 100%).
    pub scale: f64,
    /// Default font family for cell text.
    pub default_font_family: String,
    /// Default font size in points for cell text.
    pub default_font_size: f64,
}

impl Default for RenderOptions {
    fn default() -> Self {
        Self {
            sheet_name: String::new(),
            range: None,
            show_gridlines: true,
            show_headers: true,
            scale: 1.0,
            default_font_family: "Arial".to_string(),
            default_font_size: 11.0,
        }
    }
}

/// Computed layout for a single cell during rendering.
struct CellLayout {
    x: f64,
    y: f64,
    width: f64,
    height: f64,
}

struct ColumnMetadataIndex {
    widths: Vec<f64>,
    styles: Vec<u32>,
}

impl ColumnMetadataIndex {
    fn build(ws: &WorksheetXml, min_col: u32, max_col: u32) -> Result<Self> {
        let count = usize::try_from(u64::from(max_col - min_col) + 1)
            .map_err(|_| Error::Internal("render column count is not addressable".to_string()))?;

        let mut widths = Vec::new();
        widths
            .try_reserve_exact(count)
            .map_err(|_| Error::Internal("render column layout allocation failed".to_string()))?;
        widths.resize(count, DEFAULT_COL_WIDTH_PX);

        let mut styles = Vec::new();
        styles
            .try_reserve_exact(count)
            .map_err(|_| Error::Internal("render column layout allocation failed".to_string()))?;
        styles.resize(count, 0);

        let parent_count = count.checked_add(1).ok_or_else(|| {
            Error::Internal("render column metadata index is too large".to_string())
        })?;
        let mut next_unresolved = Vec::new();
        next_unresolved
            .try_reserve_exact(parent_count)
            .map_err(|_| {
                Error::Internal("render column metadata index allocation failed".to_string())
            })?;
        next_unresolved.extend(0..parent_count);

        if let Some(columns) = ws.cols.as_ref() {
            // Resolve in source order to preserve the renderer's first-match semantics.
            for column in &columns.cols {
                if column.min > column.max || column.max < min_col || column.min > max_col {
                    continue;
                }

                let start = usize::try_from(column.min.max(min_col) - min_col).map_err(|_| {
                    Error::Internal("render column start is not addressable".to_string())
                })?;
                let end = usize::try_from(column.max.min(max_col) - min_col).map_err(|_| {
                    Error::Internal("render column end is not addressable".to_string())
                })?;
                let mut offset = find_next_unresolved(&mut next_unresolved, start);
                while offset <= end {
                    widths[offset] = column
                        .width
                        .map(col_width_to_px)
                        .unwrap_or(DEFAULT_COL_WIDTH_PX);
                    styles[offset] = column.style.unwrap_or(0);

                    let next = find_next_unresolved(&mut next_unresolved, offset + 1);
                    next_unresolved[offset] = next;
                    offset = next;
                }
            }
        }

        Ok(Self { widths, styles })
    }
}

fn find_next_unresolved(parent: &mut [usize], index: usize) -> usize {
    let mut root = index;
    while parent[root] != root {
        root = parent[root];
    }

    let mut current = index;
    while parent[current] != current {
        let next = parent[current];
        parent[current] = root;
        current = next;
    }
    root
}

/// Per-render memo of the style components the renderer reads. Fonts, fills
/// and borders are converted once per in-range stylesheet index, so retained
/// memory is bounded by the stylesheet rather than by the number of distinct
/// cell style ids. Number formats and protection are never resolved.
///
/// Tinted theme colors are stored as the resolved RGB color, because
/// `StyleColor` cannot hold a tint.
struct StyleCache<'s> {
    stylesheet: &'s StyleSheet,
    theme: &'s ThemeColors,
    fonts: HashMap<u32, Option<FontStyle>>,
    fills: HashMap<u32, Option<FillStyle>>,
    borders: HashMap<u32, Option<BorderStyle>>,
}

impl<'s> StyleCache<'s> {
    fn new(stylesheet: &'s StyleSheet, theme: &'s ThemeColors) -> Self {
        Self {
            stylesheet,
            theme,
            fonts: HashMap::new(),
            fills: HashMap::new(),
            borders: HashMap::new(),
        }
    }

    fn xf(&self, style_id: u32) -> Option<&'s Xf> {
        self.stylesheet.cell_xfs.xfs.get(style_id as usize)
    }

    /// Fill of the cell format `style_id`, as `get_style(..).fill`.
    fn fill(&mut self, style_id: u32) -> Option<&FillStyle> {
        let (stylesheet, theme) = (self.stylesheet, self.theme);
        let fill_id = self.xf(style_id)?.fill_id?;
        if fill_id as usize >= stylesheet.fills.fills.len() {
            return None;
        }
        self.fills
            .entry(fill_id)
            .or_insert_with(|| {
                let mut fill = fill_style_at(stylesheet, fill_id)?;
                let source = stylesheet.fills.fills[fill_id as usize]
                    .pattern_fill
                    .as_ref();
                apply_theme_tint(
                    &mut fill.fg_color,
                    source.and_then(|pattern| pattern.fg_color.as_ref()),
                    theme,
                );
                Some(fill)
            })
            .as_ref()
    }

    /// Border of the cell format `style_id`, as `get_style(..).border`.
    fn border(&mut self, style_id: u32) -> Option<&BorderStyle> {
        let (stylesheet, theme) = (self.stylesheet, self.theme);
        let border_id = self.xf(style_id)?.border_id?;
        if border_id as usize >= stylesheet.borders.borders.len() {
            return None;
        }
        self.borders
            .entry(border_id)
            .or_insert_with(|| {
                let mut border = border_style_at(stylesheet, border_id)?;
                let source = &stylesheet.borders.borders[border_id as usize];
                for (side, source) in [
                    (&mut border.left, &source.left),
                    (&mut border.right, &source.right),
                    (&mut border.top, &source.top),
                    (&mut border.bottom, &source.bottom),
                ] {
                    if let (Some(side), Some(source)) = (side, source) {
                        apply_theme_tint(&mut side.color, source.color.as_ref(), theme);
                    }
                }
                Some(border)
            })
            .as_ref()
    }

    /// Font and alignment of the cell format `style_id`, as the `font` and
    /// `alignment` fields of `get_style`.
    fn font_and_alignment(
        &mut self,
        style_id: u32,
    ) -> (Option<&FontStyle>, Option<AlignmentStyle>) {
        let (stylesheet, theme) = (self.stylesheet, self.theme);
        let Some(xf) = self.xf(style_id) else {
            return (None, None);
        };
        let alignment = xf_alignment_style(xf);
        let font = match xf.font_id {
            Some(font_id) if (font_id as usize) < stylesheet.fonts.fonts.len() => self
                .fonts
                .entry(font_id)
                .or_insert_with(|| {
                    let mut font = font_style_at(stylesheet, font_id)?;
                    let source = &stylesheet.fonts.fonts[font_id as usize];
                    apply_theme_tint(&mut font.color, source.color.as_ref(), theme);
                    Some(font)
                })
                .as_ref(),
            _ => None,
        };
        (font, alignment)
    }
}

/// Replace the theme color in `color` by its tinted RGB value when `source`,
/// the stylesheet color it was read from, has a tint. Resolved the same way as
/// `Workbook::get_theme_color`.
fn apply_theme_tint(color: &mut Option<StyleColor>, source: Option<&Color>, theme: &ThemeColors) {
    let Some(StyleColor::Theme(index)) = *color else {
        return;
    };
    let Some(tint) = source.and_then(|source| source.tint) else {
        return;
    };
    if let Some(tinted) = resolve_theme_color(theme, index, Some(tint)) {
        *color = Some(StyleColor::Rgb(tinted));
    }
}

fn layout_allocation_error() -> Error {
    Error::Internal("render layout allocation failed".to_string())
}

/// Row heights of the rendered range without one entry per row: every row
/// has the default height except those in `custom`, sorted by row number.
struct RowAxis {
    min_row: u32,
    max_row: u32,
    custom: Vec<(u32, f64)>,
}

impl RowAxis {
    fn build(ws: &WorksheetXml, min_row: u32, max_row: u32) -> Result<Self> {
        let mut rows = Vec::new();
        for row in &ws.sheet_data.rows {
            if row.ht.is_some() && (min_row..=max_row).contains(&row.r) {
                rows.try_reserve(1).map_err(|_| layout_allocation_error())?;
                rows.push(row.r);
            }
        }
        rows.sort_unstable();
        rows.dedup();
        let mut custom = Vec::new();
        custom
            .try_reserve_exact(rows.len())
            .map_err(|_| layout_allocation_error())?;
        // The same lookup as the per-row height query, so duplicate rows
        // resolve to the same height.
        for row in rows {
            if let Some(height) = get_row_height(ws, row) {
                custom.push((row, row_height_to_px(height)));
            }
        }
        Ok(Self {
            min_row,
            max_row,
            custom,
        })
    }

    /// Cursor positioned at the top edge of `row`, whose top is `y`.
    fn cursor(&self, row: u64, y: f64) -> RowCursor<'_> {
        RowCursor {
            custom: &self.custom,
            index: self
                .custom
                .partition_point(|&(custom_row, _)| u64::from(custom_row) < row),
            next_row: row,
            y,
        }
    }

    /// Pixel height of every row in the range, in order.
    fn heights(&self) -> impl Iterator<Item = f64> + '_ {
        let mut index = 0;
        (self.min_row..=self.max_row).map(move |row| match self.custom.get(index) {
            Some(&(custom_row, height)) if custom_row == row => {
                index += 1;
                height
            }
            _ => DEFAULT_ROW_HEIGHT_PX,
        })
    }

    /// Sum of all row heights, bit-identical to `Iterator::sum` over
    /// `heights` but proportional to the custom rows in the common case.
    fn total(&self) -> f64 {
        let first = self
            .cursor(u64::from(self.min_row), 0.0)
            .height(self.min_row);
        let start = [first].iter().sum::<f64>();
        self.cursor(u64::from(self.min_row) + 1, start)
            .seek(u64::from(self.max_row) + 1)
    }
}

/// Running top edge while walking rows forward. Accumulates heights in row
/// order, so every position equals the sequential sum of the rows above.
struct RowCursor<'a> {
    custom: &'a [(u32, f64)],
    /// First entry of `custom` at or after `next_row`.
    index: usize,
    next_row: u64,
    y: f64,
}

impl RowCursor<'_> {
    /// Advance to `row` (not before the current row) and return its top edge.
    fn seek(&mut self, row: u64) -> f64 {
        while self.next_row < row {
            match self.custom.get(self.index) {
                Some(&(custom_row, height)) if u64::from(custom_row) == self.next_row => {
                    self.y += height;
                    self.index += 1;
                    self.next_row += 1;
                }
                next => {
                    let end = next.map_or(row, |&(custom_row, _)| u64::from(custom_row).min(row));
                    self.y = advance_default_rows(self.y, end - self.next_row);
                    self.next_row = end;
                }
            }
        }
        self.y
    }

    /// Height of `row`, which must be the row the cursor stands on.
    fn height(&self, row: u32) -> f64 {
        match self.custom.get(self.index) {
            Some(&(custom_row, height)) if custom_row == row => height,
            _ => DEFAULT_ROW_HEIGHT_PX,
        }
    }
}

/// Return `y` after adding the default row height `count` times, one
/// addition at a time, with the same rounding as that loop.
fn advance_default_rows(y: f64, count: u64) -> f64 {
    if let Some(total) = exact_default_advance(y, count) {
        return total;
    }
    let mut y = y;
    for _ in 0..count {
        y += DEFAULT_ROW_HEIGHT_PX;
    }
    y
}

/// One-step result of `count` default-height additions when none of them
/// rounds. With `y >= 0`, every partial sum lies in `[y, z]`; when `y` and
/// the step are multiples of `ulp(z)`, each partial sum is representable,
/// so the sequential additions are exact and equal `z`.
fn exact_default_advance(y: f64, count: u64) -> Option<f64> {
    const MAX_EXACT_COUNT: u64 = 1 << 40;
    if count == 0 {
        return Some(y);
    }
    if y.is_nan() || y < 0.0 || count > MAX_EXACT_COUNT {
        return None;
    }
    let z = y + DEFAULT_ROW_HEIGHT_PX * count as f64;
    if !z.is_finite() || z == f64::MAX {
        return None;
    }
    let ulp = f64::from_bits(z.to_bits() + 1) - z;
    // DEFAULT_ROW_HEIGHT_PX is 20 = 4 * 5, a multiple of every power of two up to 4.
    if ulp > 4.0 || (y / ulp).fract() != 0.0 {
        return None;
    }
    Some(z)
}

/// Cell geometry of the rendered range. Passes visit only positions that
/// can draw: rows present in the sheet data, plus every row of a column
/// whose style draws.
struct RenderGrid<'a> {
    ws: &'a WorksheetXml,
    rows: &'a RowAxis,
    widths: &'a [f64],
    column_styles: &'a [u32],
    /// Left edge of each column.
    lefts: Vec<f64>,
    /// Sheet-data row numbers inside the range, ascending and unique.
    data_rows: Vec<u32>,
    min_col: u32,
    max_col: u32,
    y_offset: f64,
}

impl<'a> RenderGrid<'a> {
    fn build(
        ws: &'a WorksheetXml,
        columns: &'a ColumnMetadataIndex,
        rows: &'a RowAxis,
        min_col: u32,
        max_col: u32,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<Self> {
        let mut lefts = Vec::new();
        lefts
            .try_reserve_exact(columns.widths.len())
            .map_err(|_| layout_allocation_error())?;
        let mut x = x_offset;
        for width in &columns.widths {
            lefts.push(x);
            x += width;
        }

        let mut data_rows = Vec::new();
        for row in &ws.sheet_data.rows {
            if (rows.min_row..=rows.max_row).contains(&row.r) {
                data_rows
                    .try_reserve(1)
                    .map_err(|_| layout_allocation_error())?;
                data_rows.push(row.r);
            }
        }
        data_rows.sort_unstable();
        data_rows.dedup();

        Ok(Self {
            ws,
            rows,
            widths: &columns.widths,
            column_styles: &columns.styles,
            lefts,
            data_rows,
            min_col,
            max_col,
            y_offset,
        })
    }

    fn layout(&self, index: usize, y: f64, height: f64) -> CellLayout {
        CellLayout {
            x: self.lefts[index],
            y,
            width: self.widths[index],
            height,
        }
    }

    /// Write the in-range cell columns of `row` to `out` as ascending,
    /// unique offsets from `min_col`.
    fn cell_columns(&self, row: &Row, out: &mut Vec<usize>) -> Result<()> {
        out.clear();
        for cell in &row.cells {
            if (self.min_col..=self.max_col).contains(&cell.col) {
                out.try_reserve(1).map_err(|_| layout_allocation_error())?;
                out.push((cell.col - self.min_col) as usize);
            }
        }
        out.sort_unstable();
        out.dedup();
        Ok(())
    }

    /// Visit in row-major order every position whose effective style may
    /// draw according to `draws`, passing its layout and style id. Every
    /// skipped position has a style for which `draws` is false.
    fn for_each_styled(
        &self,
        styles: &mut StyleCache<'_>,
        draws: fn(&mut StyleCache<'_>, u32) -> bool,
        mut visitor: impl FnMut(&mut StyleCache<'_>, &CellLayout, u32) -> Result<()>,
    ) -> Result<()> {
        let mut drawing_columns = Vec::new();
        for (index, &style) in self.column_styles.iter().enumerate() {
            if draws(styles, style) {
                drawing_columns
                    .try_reserve(1)
                    .map_err(|_| layout_allocation_error())?;
                drawing_columns.push(index);
            }
        }

        let mut cursor = self
            .rows
            .cursor(u64::from(self.rows.min_row), self.y_offset);
        let mut cells = Vec::new();
        let mut columns = Vec::new();
        let mut visit_row = |row: u32, row_data: Option<&Row>| -> Result<()> {
            let y = cursor.seek(u64::from(row));
            let height = cursor.height(row);
            columns.clear();
            match (row_data, row_data.and_then(|data| data.s)) {
                (Some(data), Some(row_style)) => {
                    if draws(styles, row_style) {
                        columns
                            .try_reserve(self.widths.len())
                            .map_err(|_| layout_allocation_error())?;
                        columns.extend(0..self.widths.len());
                    } else {
                        self.cell_columns(data, &mut columns)?;
                    }
                }
                (Some(data), None) => {
                    self.cell_columns(data, &mut cells)?;
                    merge_sorted_unique(&cells, &drawing_columns, &mut columns)?;
                }
                (None, _) => {
                    columns
                        .try_reserve(drawing_columns.len())
                        .map_err(|_| layout_allocation_error())?;
                    columns.extend_from_slice(&drawing_columns);
                }
            }
            for &index in &columns {
                let col = self.min_col + index as u32;
                let style = cell_style_in_row(row_data, col, self.column_styles[index]);
                visitor(styles, &self.layout(index, y, height), style)?;
            }
            Ok(())
        };

        if drawing_columns.is_empty() {
            for &row in &self.data_rows {
                visit_row(row, find_row(self.ws, row))?;
            }
        } else {
            let mut next_data = 0;
            for row in self.rows.min_row..=self.rows.max_row {
                let row_data = if self.data_rows.get(next_data) == Some(&row) {
                    next_data += 1;
                    find_row(self.ws, row)
                } else {
                    None
                };
                visit_row(row, row_data)?;
            }
        }
        Ok(())
    }
}

/// Merge two ascending, unique lists into `out`, keeping it unique.
fn merge_sorted_unique(left: &[usize], right: &[usize], out: &mut Vec<usize>) -> Result<()> {
    out.clear();
    out.try_reserve(left.len() + right.len())
        .map_err(|_| layout_allocation_error())?;
    let (mut i, mut j) = (0, 0);
    while i < left.len() && j < right.len() {
        match left[i].cmp(&right[j]) {
            std::cmp::Ordering::Less => {
                out.push(left[i]);
                i += 1;
            }
            std::cmp::Ordering::Greater => {
                out.push(right[j]);
                j += 1;
            }
            std::cmp::Ordering::Equal => {
                out.push(left[i]);
                i += 1;
                j += 1;
            }
        }
    }
    out.extend_from_slice(&left[i..]);
    out.extend_from_slice(&right[j..]);
    Ok(())
}

/// Whether a cell with style `style_id` draws a fill.
fn style_draws_fill(styles: &mut StyleCache<'_>, style_id: u32) -> bool {
    style_id != 0
        && styles
            .fill(style_id)
            .is_some_and(|fill| fill.pattern == PatternType::Solid && fill.fg_color.is_some())
}

/// Whether a cell with style `style_id` draws at least one border line.
fn style_draws_border(styles: &mut StyleCache<'_>, style_id: u32) -> bool {
    style_id != 0
        && styles.border(style_id).is_some_and(|border| {
            border.left.is_some()
                || border.right.is_some()
                || border.top.is_some()
                || border.bottom.is_some()
        })
}

/// Render a worksheet to an SVG string.
///
/// Uses the worksheet XML, shared string table, and stylesheet to produce
/// a visual representation of the sheet as SVG. The `options` parameter
/// controls which sheet, range, and visual features to include.
pub fn render_to_svg(
    ws: &WorksheetXml,
    sst: &SharedStringTable,
    stylesheet: &StyleSheet,
    options: &RenderOptions,
) -> Result<String> {
    render_to_svg_with_limits(ws, sst, stylesheet, options, TraversalLimits::default())
}

/// Renders a worksheet using explicit finite dense traversal limits.
pub fn render_to_svg_with_limits(
    ws: &WorksheetXml,
    sst: &SharedStringTable,
    stylesheet: &StyleSheet,
    options: &RenderOptions,
    limits: TraversalLimits,
) -> Result<String> {
    render_to_svg_with_theme_and_limits(
        ws,
        sst,
        stylesheet,
        &default_theme_colors(),
        options,
        limits,
        MAX_SVG_OUTPUT_BYTES,
    )
}

/// Render a worksheet to SVG using the supplied theme colors.
#[cfg(test)]
pub(crate) fn render_to_svg_with_theme(
    ws: &WorksheetXml,
    sst: &SharedStringTable,
    stylesheet: &StyleSheet,
    theme: &ThemeColors,
    options: &RenderOptions,
) -> Result<String> {
    render_to_svg_with_theme_and_limits(
        ws,
        sst,
        stylesheet,
        theme,
        options,
        TraversalLimits::default(),
        MAX_SVG_OUTPUT_BYTES,
    )
}

/// Renders with explicit traversal limits and an SVG size limit
/// (`svg_limit`, [`MAX_SVG_OUTPUT_BYTES`] for untrusted workbooks); the
/// smaller of `svg_limit` and `limits.max_output_bytes()` applies.
pub(crate) fn render_to_svg_with_theme_and_limits(
    ws: &WorksheetXml,
    sst: &SharedStringTable,
    stylesheet: &StyleSheet,
    theme: &ThemeColors,
    options: &RenderOptions,
    limits: TraversalLimits,
    svg_limit: u64,
) -> Result<String> {
    validate_positive_finite(options.scale, "render scale must be positive and finite")?;
    validate_positive_finite(
        options.default_font_size,
        "default font size must be positive and finite",
    )?;
    let output_limit = svg_limit.min(limits.max_output_bytes());
    let mut svg = SvgOutput::new(output_limit);
    let default_font_family = css_font_family_attribute(&options.default_font_family, &svg)?;

    let (min_col, min_row, max_col, max_row) = compute_range(ws, options, limits)?;
    let _rect = render_checked_rect(min_col, min_row, max_col, max_row, limits)?;

    let column_metadata = ColumnMetadataIndex::build(ws, min_col, max_col)?;
    let col_widths = column_metadata.widths.as_slice();
    let rows = RowAxis::build(ws, min_row, max_row)?;

    let total_width: f64 = col_widths.iter().sum();
    let total_height = rows.total();
    validate_finite_nonnegative(total_width, "render width must be finite and non-negative")?;
    validate_finite_nonnegative(
        total_height,
        "render height must be finite and non-negative",
    )?;

    let header_x_offset = if options.show_headers {
        HEADER_WIDTH
    } else {
        0.0
    };
    let header_y_offset = if options.show_headers {
        HEADER_HEIGHT
    } else {
        0.0
    };

    let svg_width = (total_width + header_x_offset) * options.scale;
    let svg_height = (total_height + header_y_offset) * options.scale;
    validate_finite_nonnegative(svg_width, "SVG width must be finite and non-negative")?;
    validate_finite_nonnegative(svg_height, "SVG height must be finite and non-negative")?;

    svg.push_str(&format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg" width="{svg_width}" height="{svg_height}" viewBox="0 0 {} {}" font-family=""#,
        total_width + header_x_offset,
        total_height + header_y_offset,
    ))?;
    svg.push_str(&default_font_family)?;
    svg.push_str(&format!(r#"" font-size="{}">"#, options.default_font_size))?;

    // White background
    svg.push_str(&format!(
        r#"<rect width="{}" height="{}" fill="white"/>"#,
        total_width + header_x_offset,
        total_height + header_y_offset,
    ))?;

    // Render column headers
    if options.show_headers {
        render_column_headers(&mut svg, col_widths, min_col, header_x_offset)?;
        render_row_headers(&mut svg, &rows, total_height, header_y_offset)?;
    }

    let grid = RenderGrid::build(
        ws,
        &column_metadata,
        &rows,
        min_col,
        max_col,
        header_x_offset,
        header_y_offset,
    )?;

    // Render cell fills
    let mut styles = StyleCache::new(stylesheet, theme);
    render_cell_fills(&mut svg, &mut styles, theme, &grid)?;

    // Render gridlines
    if options.show_gridlines {
        render_gridlines(
            &mut svg,
            col_widths,
            &rows,
            total_width,
            total_height,
            header_x_offset,
            header_y_offset,
        )?;
    }

    // Render cell borders
    render_cell_borders(&mut svg, &mut styles, theme, &grid)?;

    // Render cell text
    render_cell_text(&mut svg, sst, &mut styles, theme, &grid, options)?;

    svg.push_str("</svg>")?;
    Ok(svg.finish())
}

fn render_checked_rect(
    min_col: u32,
    min_row: u32,
    max_col: u32,
    max_row: u32,
    limits: TraversalLimits,
) -> Result<CheckedRect> {
    CheckedRect::new(min_row, max_row, min_col, max_col, limits).map_err(|error| match error {
        Error::ResourceLimitExceeded(metadata) => ResourceLimitError::exceeded(
            ResourceOperation::Render,
            ResourceCategory::Traversal,
            metadata.dimension(),
            metadata.limit(),
            metadata.observed(),
            Some(ResourceStage::Render),
        )
        .map(Error::from)
        .unwrap_or_else(|| Error::Internal("invalid render resource limit".to_string())),
        other => other,
    })
}

/// Determine the range of cells to render.
fn compute_range(
    ws: &WorksheetXml,
    options: &RenderOptions,
    limits: TraversalLimits,
) -> Result<(u32, u32, u32, u32)> {
    if let Some(ref range) = options.range {
        let parts: Vec<&str> = range.split(':').collect();
        if parts.len() != 2 {
            return Err(Error::InvalidCellReference(format!(
                "expected range like 'A1:F20', got '{range}'"
            )));
        }
        let (c1, r1) = cell_name_to_coordinates(parts[0])?;
        let (c2, r2) = cell_name_to_coordinates(parts[1])?;
        Ok((c1.min(c2), r1.min(r2), c1.max(c2), r1.max(r2)))
    } else {
        // Rendering computes bounds from cell presence only, so date
        // promotion is not relevant here. Skip the lookup.
        if ws.sheet_data.rows.is_empty() {
            return Ok((1, 1, 1, 1));
        }
        let mut min_col = u32::MAX;
        let mut max_col = 0u32;
        let mut min_row = u32::MAX;
        let mut max_row = 0;
        let mut visited_rows = 0u64;
        let mut visited_cells = 0u64;
        for row in &ws.sheet_data.rows {
            visited_rows = visited_rows.saturating_add(1);
            check_render_visit_limit(ResourceDimension::RowCount, limits.max_rows(), visited_rows)?;
            if row.cells.is_empty() {
                continue;
            }
            min_row = min_row.min(row.r);
            max_row = max_row.max(row.r);
            for cell in &row.cells {
                visited_cells = visited_cells.saturating_add(1);
                check_render_visit_limit(
                    ResourceDimension::CellCount,
                    limits.max_cells(),
                    visited_cells,
                )?;
                let col = if cell.col > 0 {
                    cell.col
                } else {
                    cell_name_to_coordinates(cell.r.as_str())?.0
                };
                min_col = min_col.min(col);
                max_col = max_col.max(col);
            }
        }
        if min_row == u32::MAX {
            return Ok((1, 1, 1, 1));
        }
        if min_col == u32::MAX {
            min_col = 1;
        }
        if max_col == 0 {
            max_col = 1;
        }
        Ok((min_col, min_row, max_col, max_row))
    }
}

fn check_render_visit_limit(dimension: ResourceDimension, limit: u64, observed: u64) -> Result<()> {
    if observed <= limit {
        return Ok(());
    }
    let metadata = ResourceLimitError::exceeded(
        ResourceOperation::Render,
        ResourceCategory::Traversal,
        dimension,
        limit,
        observed,
        Some(ResourceStage::Render),
    )
    .ok_or_else(|| Error::Internal("invalid render traversal limit".to_string()))?;
    Err(metadata.into())
}

/// Render column header labels (A, B, C, ...).
fn render_column_headers(
    svg: &mut SvgOutput,
    col_widths: &[f64],
    min_col: u32,
    x_offset: f64,
) -> Result<()> {
    let total_w: f64 = col_widths.iter().sum();
    svg.push_str(&format!(
        "<rect x=\"{x_offset}\" y=\"0\" width=\"{total_w}\" height=\"{HEADER_HEIGHT}\" fill=\"{HEADER_BG_COLOR}\"/>",
    ))?;

    let mut x = x_offset;
    for (i, &w) in col_widths.iter().enumerate() {
        let col_num = min_col + i as u32;
        let col_name = column_number_to_name(col_num).unwrap_or_default();
        let text_x = x + w / 2.0;
        let text_y = HEADER_HEIGHT / 2.0 + 4.0;
        svg.push_str(&format!(
            "<text x=\"{text_x}\" y=\"{text_y}\" text-anchor=\"middle\" fill=\"{HEADER_TEXT_COLOR}\" font-size=\"10\">{col_name}</text>",
        ))?;
        x += w;
    }
    Ok(())
}

/// Render row header labels (1, 2, 3, ...).
fn render_row_headers(
    svg: &mut SvgOutput,
    rows: &RowAxis,
    total_h: f64,
    y_offset: f64,
) -> Result<()> {
    svg.push_str(&format!(
        "<rect x=\"0\" y=\"{y_offset}\" width=\"{HEADER_WIDTH}\" height=\"{total_h}\" fill=\"{HEADER_BG_COLOR}\"/>",
    ))?;

    let mut y = y_offset;
    for (i, h) in rows.heights().enumerate() {
        let row_num = rows.min_row + i as u32;
        let text_x = HEADER_WIDTH / 2.0;
        let text_y = y + h / 2.0 + 4.0;
        svg.push_str(&format!(
            "<text x=\"{text_x}\" y=\"{text_y}\" text-anchor=\"middle\" fill=\"{HEADER_TEXT_COLOR}\" font-size=\"10\">{row_num}</text>",
        ))?;
        y += h;
    }
    Ok(())
}

/// Render cell background fills.
fn render_cell_fills(
    svg: &mut SvgOutput,
    styles: &mut StyleCache<'_>,
    theme: &ThemeColors,
    grid: &RenderGrid<'_>,
) -> Result<()> {
    let mut scratch = String::new();
    grid.for_each_styled(styles, style_draws_fill, |styles, layout, style_id| {
        if style_id == 0 {
            return Ok(());
        }
        if let Some(fill) = styles.fill(style_id) {
            if fill.pattern == PatternType::Solid {
                if let Some(ref color) = fill.fg_color {
                    let hex = style_color_to_hex(color, theme)?;
                    svg.push_fmt(
                        &mut scratch,
                        format_args!(
                            r#"<rect x="{}" y="{}" width="{}" height="{}" fill="{}"/>"#,
                            layout.x, layout.y, layout.width, layout.height, hex
                        ),
                    )?;
                }
            }
        }
        Ok(())
    })
}

/// Render gridlines.
fn render_gridlines(
    svg: &mut SvgOutput,
    col_widths: &[f64],
    rows: &RowAxis,
    total_width: f64,
    total_height: f64,
    x_offset: f64,
    y_offset: f64,
) -> Result<()> {
    let mut y = y_offset;
    for h in rows.heights() {
        y += h;
        let x2 = x_offset + total_width;
        svg.push_str(&format!(
            "<line x1=\"{x_offset}\" y1=\"{y}\" x2=\"{x2}\" y2=\"{y}\" stroke=\"{GRIDLINE_COLOR}\" stroke-width=\"0.5\"/>",
        ))?;
    }

    let mut x = x_offset;
    for w in col_widths {
        x += w;
        let y2 = y_offset + total_height;
        svg.push_str(&format!(
            "<line x1=\"{x}\" y1=\"{y_offset}\" x2=\"{x}\" y2=\"{y2}\" stroke=\"{GRIDLINE_COLOR}\" stroke-width=\"0.5\"/>",
        ))?;
    }
    Ok(())
}

/// Render cell borders.
fn render_cell_borders(
    svg: &mut SvgOutput,
    styles: &mut StyleCache<'_>,
    theme: &ThemeColors,
    grid: &RenderGrid<'_>,
) -> Result<()> {
    let mut scratch = String::new();
    grid.for_each_styled(styles, style_draws_border, |styles, layout, style_id| {
        if style_id == 0 {
            return Ok(());
        }
        let border = match styles.border(style_id) {
            Some(b) => b,
            None => return Ok(()),
        };

        let x1 = layout.x;
        let y1 = layout.y;
        let x2 = layout.x + layout.width;
        let y2 = layout.y + layout.height;

        if let Some(ref left) = border.left {
            let (sw, color) = border_line_attrs(left.style, left.color.as_ref(), theme)?;
            svg.push_fmt(&mut scratch, format_args!(
                r#"<line x1="{x1}" y1="{y1}" x2="{x1}" y2="{y2}" stroke="{color}" stroke-width="{sw}"/>"#,
            ))?;
        }
        if let Some(ref right) = border.right {
            let (sw, color) = border_line_attrs(right.style, right.color.as_ref(), theme)?;
            svg.push_fmt(&mut scratch, format_args!(
                r#"<line x1="{x2}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{color}" stroke-width="{sw}"/>"#,
            ))?;
        }
        if let Some(ref top) = border.top {
            let (sw, color) = border_line_attrs(top.style, top.color.as_ref(), theme)?;
            svg.push_fmt(&mut scratch, format_args!(
                r#"<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y1}" stroke="{color}" stroke-width="{sw}"/>"#,
            ))?;
        }
        if let Some(ref bottom) = border.bottom {
            let (sw, color) = border_line_attrs(bottom.style, bottom.color.as_ref(), theme)?;
            svg.push_fmt(&mut scratch, format_args!(
                r#"<line x1="{x1}" y1="{y2}" x2="{x2}" y2="{y2}" stroke="{color}" stroke-width="{sw}"/>"#,
            ))?;
        }
        Ok(())
    })
}

/// Render cell text values.
fn render_cell_text(
    svg: &mut SvgOutput,
    sst: &SharedStringTable,
    styles: &mut StyleCache<'_>,
    theme: &ThemeColors,
    grid: &RenderGrid<'_>,
    options: &RenderOptions,
) -> Result<()> {
    let mut scratch = String::new();
    let mut staged = String::new();
    // Escaped font-family attribute values keyed by font name.
    let mut font_families: HashMap<String, String> = HashMap::new();
    let mut draw = |layout: &CellLayout, cell: &Cell, style_id: u32| -> Result<()> {
        let cell_text = CellText::from_cell(cell, sst);
        if cell_text.is_empty() {
            return Ok(());
        }

        let (font, alignment) = styles.font_and_alignment(style_id);
        let alignment = alignment.as_ref();

        let (text_x, anchor) = compute_text_x(layout, alignment);
        let text_y = compute_text_y(layout, alignment, font, options)?;

        let mut attrs = svg.stage_with(std::mem::take(&mut staged));
        attrs.push_fmt(&mut scratch, format_args!(r#" x="{text_x}" y="{text_y}""#))?;
        attrs.push_fmt(&mut scratch, format_args!(r#" text-anchor="{anchor}""#))?;

        if let Some(f) = font {
            if f.bold {
                attrs.push_str(r#" font-weight="bold""#)?;
            }
            if f.italic {
                attrs.push_str(r#" font-style="italic""#)?;
            }
            if let Some(ref name) = f.name {
                attrs.push_str(r#" font-family=""#)?;
                // A cached value that fits cannot hit any intermediate limit
                // in css_font_family_attribute (its staged lengths never
                // exceed the final escaped length); otherwise recompute so
                // the outcome, including any error, is unchanged.
                match font_families.get(name.as_str()) {
                    Some(escaped) if attrs.fits(escaped.len()) => attrs.push_str(escaped)?,
                    _ => {
                        let escaped = css_font_family_attribute(name, &attrs)?;
                        attrs.push_str(&escaped)?;
                        font_families.insert(name.clone(), escaped);
                    }
                }
                attrs.push_str("\"")?;
            }
            if let Some(size) = f.size {
                validate_positive_finite(size, "font size must be positive and finite")?;
                attrs.push_fmt(&mut scratch, format_args!(r#" font-size="{size}""#))?;
            }
            if let Some(ref color) = f.color {
                let hex = style_color_to_hex(color, theme)?;
                attrs.push_fmt(&mut scratch, format_args!(r#" fill="{hex}""#))?;
            }
            let mut decorations = Vec::new();
            if f.underline {
                decorations.push("underline");
            }
            if f.strikethrough {
                decorations.push("line-through");
            }
            if !decorations.is_empty() {
                attrs.push_str(&format!(r#" text-decoration="{}""#, decorations.join(" ")))?;
            }
        }

        svg.push_str("<text")?;
        let attrs = attrs.finish();
        svg.push_str(&attrs)?;
        staged = attrs;
        svg.push_str(">")?;
        cell_text.write_escaped(svg)?;
        svg.push_str("</text>")?;
        Ok(())
    };

    // Text comes only from cells, so only sheet-data rows are visited.
    let mut cursor = grid
        .rows
        .cursor(u64::from(grid.rows.min_row), grid.y_offset);
    let mut columns = Vec::new();
    for &row in &grid.data_rows {
        let y = cursor.seek(u64::from(row));
        let height = cursor.height(row);
        let Some(row_data) = find_row(grid.ws, row) else {
            continue;
        };
        grid.cell_columns(row_data, &mut columns)?;
        for &index in &columns {
            let col = grid.min_col + index as u32;
            let Some(cell) = find_cell_in_row(row_data, col) else {
                continue;
            };
            let style_id = cell_style_in_row(Some(row_data), col, grid.column_styles[index]);
            draw(&grid.layout(index, y, height), cell, style_id)?;
        }
    }
    Ok(())
}

enum CellText<'a> {
    Empty,
    Borrowed(&'a str),
    Inline(&'a InlineString),
    Formula(&'a str),
    Static(&'static str),
    Number(f64),
}

impl<'a> CellText<'a> {
    fn from_cell(cell: &'a Cell, sst: &'a SharedStringTable) -> Self {
        if let Some(formula) = cell.f.as_deref() {
            let expression = formula.value.as_deref().unwrap_or("");
            return match (cell.t, cell.v.as_deref()) {
                (CellTypeTag::Boolean, Some(value)) => {
                    Self::Static(if value == "1" { "TRUE" } else { "FALSE" })
                }
                (CellTypeTag::Error | CellTypeTag::FormulaString, Some(value)) => {
                    Self::Borrowed(value)
                }
                (CellTypeTag::SharedString, Some(value)) => sst_text(sst, value),
                (CellTypeTag::InlineString, _) => {
                    cell.is.as_deref().map(Self::Inline).unwrap_or(Self::Empty)
                }
                (CellTypeTag::None | CellTypeTag::Number | CellTypeTag::Date, Some(value)) => value
                    .parse::<f64>()
                    .map(Self::Number)
                    .unwrap_or(Self::Formula(expression)),
                _ => Self::Formula(expression),
            };
        }

        match (cell.t, cell.v.as_deref()) {
            (CellTypeTag::SharedString, Some(value)) => sst_text(sst, value),
            (CellTypeTag::Boolean, Some(value)) => {
                Self::Static(if value == "1" { "TRUE" } else { "FALSE" })
            }
            (CellTypeTag::Error | CellTypeTag::FormulaString, Some(value)) => Self::Borrowed(value),
            (CellTypeTag::InlineString, _) => {
                cell.is.as_deref().map(Self::Inline).unwrap_or(Self::Empty)
            }
            (CellTypeTag::None | CellTypeTag::Number, Some(value)) => value
                .parse::<f64>()
                .map(Self::Number)
                .unwrap_or(Self::Empty),
            _ => Self::Empty,
        }
    }

    fn is_empty(&self) -> bool {
        match self {
            Self::Empty => true,
            Self::Borrowed(value) | Self::Static(value) => value.is_empty(),
            Self::Inline(value) => {
                value.t.as_deref().is_none_or(str::is_empty)
                    && value.r.iter().all(|run| run.t.value.is_empty())
            }
            Self::Formula(_) | Self::Number(_) => false,
        }
    }

    fn write_escaped(&self, output: &mut SvgOutput) -> Result<()> {
        match self {
            Self::Empty => Ok(()),
            Self::Borrowed(value) | Self::Static(value) => push_xml_text(output, value),
            Self::Inline(value) => {
                let escaped_len = value
                    .t
                    .as_deref()
                    .map(xml_text_escaped_len)
                    .transpose()?
                    .unwrap_or(0);
                let escaped_len = value.r.iter().try_fold(escaped_len, |total, run| {
                    Ok::<_, Error>(total.saturating_add(xml_text_escaped_len(&run.t.value)?))
                })?;
                output.ensure_additional(escaped_len)?;
                if let Some(text) = value.t.as_deref() {
                    push_xml_text_unchecked(output, text)?;
                }
                for run in &value.r {
                    push_xml_text_unchecked(output, &run.t.value)?;
                }
                Ok(())
            }
            Self::Formula(expression) => {
                let escaped_len = 1u64.saturating_add(xml_text_escaped_len(expression)?);
                output.ensure_additional(escaped_len)?;
                output.push_str("=")?;
                push_xml_text_unchecked(output, expression)
            }
            Self::Number(number) => push_xml_text(output, &display_number(*number)),
        }
    }
}

fn sst_text<'a>(sst: &'a SharedStringTable, index: &str) -> CellText<'a> {
    index
        .parse::<usize>()
        .ok()
        .and_then(|index| sst.get(index))
        .map(CellText::Borrowed)
        .unwrap_or(CellText::Empty)
}

fn display_number(number: f64) -> String {
    if number.fract() == 0.0 && number.abs() < MAX_EXACT_INTEGER_F64 {
        (number as i64).to_string()
    } else {
        number.to_string()
    }
}

/// Compute the x position and text-anchor for a cell's text based on alignment.
fn compute_text_x(layout: &CellLayout, alignment: Option<&AlignmentStyle>) -> (f64, &'static str) {
    let padding = 3.0;
    match alignment.and_then(|a| a.horizontal) {
        Some(HorizontalAlign::Center) | Some(HorizontalAlign::CenterContinuous) => {
            (layout.x + layout.width / 2.0, "middle")
        }
        Some(HorizontalAlign::Right) => (layout.x + layout.width - padding, "end"),
        _ => (layout.x + padding, "start"),
    }
}

/// Compute the y position for a cell's text based on vertical alignment.
fn compute_text_y(
    layout: &CellLayout,
    alignment: Option<&AlignmentStyle>,
    font: Option<&FontStyle>,
    options: &RenderOptions,
) -> Result<f64> {
    let font_size = font
        .and_then(|f| f.size)
        .unwrap_or(options.default_font_size);
    validate_positive_finite(font_size, "font size must be positive and finite")?;
    Ok(match alignment.and_then(|a| a.vertical) {
        Some(VerticalAlign::Top) => layout.y + font_size + 2.0,
        Some(VerticalAlign::Center) => layout.y + layout.height / 2.0 + font_size / 3.0,
        _ => layout.y + layout.height - 4.0,
    })
}

/// Find the sheet-data row `row` by binary search.
fn find_row(ws: &WorksheetXml, row: u32) -> Option<&Row> {
    ws.sheet_data
        .rows
        .binary_search_by_key(&row, |r| r.r)
        .ok()
        .map(|idx| &ws.sheet_data.rows[idx])
}

/// Find the cell in column `col` of `row_data` by binary search.
fn find_cell_in_row(row_data: &Row, col: u32) -> Option<&Cell> {
    row_data
        .cells
        .binary_search_by_key(&col, |c| c.col)
        .ok()
        .map(|idx| &row_data.cells[idx])
}

/// Style ID of column `col` in `row_data` (`None` when the row has no
/// sheet data): the cell style, else the row style, else `column_style`.
fn cell_style_in_row(row_data: Option<&Row>, col: u32, column_style: u32) -> u32 {
    if let Some(row_data) = row_data {
        if let Some(style) = find_cell_in_row(row_data, col).and_then(|cell| cell.s) {
            return style;
        }
        if let Some(style) = row_data.s {
            return style;
        }
    }
    column_style
}

/// Convert a StyleColor to a validated SVG hex color string.
fn style_color_to_hex(color: &StyleColor, theme: &ThemeColors) -> Result<String> {
    match color {
        StyleColor::Rgb(rgb) => rgb_to_svg_hex(rgb),
        StyleColor::Theme(index) => match resolve_theme_color(theme, *index, None) {
            Some(color) => rgb_to_svg_hex(&color),
            None => Ok("#000000".to_string()),
        },
        StyleColor::Indexed(_) => Ok("#000000".to_string()),
    }
}

fn rgb_to_svg_hex(rgb: &str) -> Result<String> {
    let digits = rgb.strip_prefix('#').unwrap_or(rgb);
    if !matches!(digits.len(), 6 | 8) || !digits.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return Err(Error::InvalidArgument("invalid SVG color".to_string()));
    }

    let digits = if digits.len() == 8 {
        digits
            .get(2..)
            .ok_or_else(|| Error::InvalidArgument("invalid SVG color".to_string()))?
    } else {
        digits
    };
    Ok(format!("#{digits}"))
}

/// Convert a border line style to SVG stroke-width and color.
fn border_line_attrs(
    style: BorderLineStyle,
    color: Option<&StyleColor>,
    theme: &ThemeColors,
) -> Result<(f64, String)> {
    let stroke_width = match style {
        BorderLineStyle::Thin | BorderLineStyle::Hair => 1.0,
        BorderLineStyle::Medium
        | BorderLineStyle::MediumDashed
        | BorderLineStyle::MediumDashDot
        | BorderLineStyle::MediumDashDotDot => 2.0,
        BorderLineStyle::Thick => 3.0,
        _ => 1.0,
    };
    let color_str = color
        .map(|color| style_color_to_hex(color, theme))
        .transpose()?
        .unwrap_or_else(|| "#000000".to_string());
    Ok((stroke_width, color_str))
}

fn validate_positive_finite(value: f64, message: &'static str) -> Result<()> {
    if !value.is_finite() || value <= 0.0 {
        return Err(Error::InvalidArgument(message.to_string()));
    }
    Ok(())
}

fn validate_finite_nonnegative(value: f64, message: &'static str) -> Result<()> {
    if !value.is_finite() || value < 0.0 {
        return Err(Error::InvalidArgument(message.to_string()));
    }
    Ok(())
}

fn is_xml_char(c: char) -> bool {
    matches!(c, '\u{9}' | '\u{A}' | '\u{D}')
        || ('\u{20}'..='\u{D7FF}').contains(&c)
        || ('\u{E000}'..='\u{FFFD}').contains(&c)
        || ('\u{10000}'..='\u{10FFFF}').contains(&c)
}

fn validate_xml_chars(value: &str, message: &'static str) -> Result<()> {
    if value.chars().any(|c| !is_xml_char(c)) {
        return Err(Error::InvalidArgument(message.to_string()));
    }
    Ok(())
}

/// Escape XML text while preserving printable Unicode.
#[cfg(test)]
fn xml_text_escape(s: &str) -> Result<String> {
    let mut out = SvgOutput::new(MAX_SVG_OUTPUT_BYTES);
    push_xml_text(&mut out, s)?;
    Ok(out.finish())
}

fn push_xml_text(output: &mut SvgOutput, value: &str) -> Result<()> {
    output.ensure_additional(xml_text_escaped_len(value)?)?;
    push_xml_text_unchecked(output, value)
}

/// Validate XML characters and return the escaped text length in one pass.
fn xml_text_escaped_len(value: &str) -> Result<u64> {
    let mut length = 0u64;
    for c in value.chars() {
        if !is_xml_char(c) {
            return Err(Error::InvalidArgument(
                "SVG text contains an XML-forbidden character".to_string(),
            ));
        }
        length = length.saturating_add(match c {
            '&' => 5,
            '<' | '>' => 4,
            _ => u64::from(c.len_utf8() as u32),
        });
    }
    Ok(length)
}

fn xml_text_escape_char(c: char) -> Option<&'static str> {
    match c {
        '&' => Some("&amp;"),
        '<' => Some("&lt;"),
        '>' => Some("&gt;"),
        _ => None,
    }
}

fn push_xml_text_unchecked(out: &mut SvgOutput, s: &str) -> Result<()> {
    out.push_escaped(s, xml_text_escape_char)
}

/// Escape one XML attribute after its CSS value has been encoded.
fn xml_attribute_escape(s: &str, parent: &SvgOutput) -> Result<String> {
    validate_xml_chars(s, "SVG attribute contains an XML-forbidden character")?;
    let mut out = parent.stage();
    out.push_escaped(s, |c| match c {
        '&' => Some("&amp;"),
        '<' => Some("&lt;"),
        '>' => Some("&gt;"),
        '"' => Some("&quot;"),
        '\'' => Some("&apos;"),
        _ => None,
    })?;
    Ok(out.finish())
}

/// Encode a font family as one CSS string, then as one XML attribute value.
fn css_font_family_attribute(value: &str, parent: &SvgOutput) -> Result<String> {
    validate_xml_chars(value, "SVG font family contains an XML-forbidden character")?;
    let mut css = parent.stage();
    css.push_str("\"")?;
    css.push_escaped(value, |c| match c {
        '"' => Some("\\\""),
        '\\' => Some("\\\\"),
        '\n' => Some("\\A "),
        '\r' => Some("\\D "),
        '\t' => Some("\\9 "),
        '<' => Some("\\3C "),
        '>' => Some("\\3E "),
        '&' => Some("\\26 "),
        _ => None,
    })?;
    css.push_str("\"")?;
    xml_attribute_escape(&css.finish(), parent)
}

/// Verbatim copy of the renderer before sparse traversal, kept as the
/// differential reference for the current renderer.
#[cfg(test)]
mod reference {
    use super::*;

    /// Computed layout for a single cell during rendering.
    struct CellLayout {
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        col: u32,
        row: u32,
        column_style: u32,
    }

    struct LayoutGrid<'a> {
        col_widths: &'a [f64],
        col_styles: &'a [u32],
        row_heights: &'a [f64],
        min_col: u32,
        min_row: u32,
        x_offset: f64,
        y_offset: f64,
    }

    impl LayoutGrid<'_> {
        fn for_each(&self, mut visitor: impl FnMut(&CellLayout) -> Result<()>) -> Result<()> {
            let mut y = self.y_offset;
            for (row_index, height) in self.row_heights.iter().copied().enumerate() {
                let row = self.min_row + row_index as u32;
                let mut x = self.x_offset;
                for (column_index, width) in self.col_widths.iter().copied().enumerate() {
                    let col = self.min_col + column_index as u32;
                    visitor(&CellLayout {
                        x,
                        y,
                        width,
                        height,
                        col,
                        row,
                        column_style: self.col_styles[column_index],
                    })?;
                    x += width;
                }
                y += height;
            }
            Ok(())
        }
    }

    /// Renders with explicit traversal limits and an SVG size limit
    /// (`svg_limit`, [`MAX_SVG_OUTPUT_BYTES`] for untrusted workbooks); the
    /// smaller of `svg_limit` and `limits.max_output_bytes()` applies.
    pub(crate) fn render_to_svg_with_theme_and_limits(
        ws: &WorksheetXml,
        sst: &SharedStringTable,
        stylesheet: &StyleSheet,
        theme: &ThemeColors,
        options: &RenderOptions,
        limits: TraversalLimits,
        svg_limit: u64,
    ) -> Result<String> {
        validate_positive_finite(options.scale, "render scale must be positive and finite")?;
        validate_positive_finite(
            options.default_font_size,
            "default font size must be positive and finite",
        )?;
        let output_limit = svg_limit.min(limits.max_output_bytes());
        let mut svg = SvgOutput::new(output_limit);
        let default_font_family = css_font_family_attribute(&options.default_font_family, &svg)?;

        let (min_col, min_row, max_col, max_row) = compute_range(ws, options, limits)?;
        let _rect = render_checked_rect(min_col, min_row, max_col, max_row, limits)?;

        let column_metadata = ColumnMetadataIndex::build(ws, min_col, max_col)?;
        let col_widths = column_metadata.widths.as_slice();
        let row_heights = compute_row_heights(ws, min_row, max_row)?;

        let total_width: f64 = col_widths.iter().sum();
        let total_height: f64 = row_heights.iter().sum();
        validate_finite_nonnegative(total_width, "render width must be finite and non-negative")?;
        validate_finite_nonnegative(
            total_height,
            "render height must be finite and non-negative",
        )?;

        let header_x_offset = if options.show_headers {
            HEADER_WIDTH
        } else {
            0.0
        };
        let header_y_offset = if options.show_headers {
            HEADER_HEIGHT
        } else {
            0.0
        };

        let svg_width = (total_width + header_x_offset) * options.scale;
        let svg_height = (total_height + header_y_offset) * options.scale;
        validate_finite_nonnegative(svg_width, "SVG width must be finite and non-negative")?;
        validate_finite_nonnegative(svg_height, "SVG height must be finite and non-negative")?;

        svg.push_str(&format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg" width="{svg_width}" height="{svg_height}" viewBox="0 0 {} {}" font-family=""#,
        total_width + header_x_offset,
        total_height + header_y_offset,
    ))?;
        svg.push_str(&default_font_family)?;
        svg.push_str(&format!(r#"" font-size="{}">"#, options.default_font_size))?;

        // White background
        svg.push_str(&format!(
            r#"<rect width="{}" height="{}" fill="white"/>"#,
            total_width + header_x_offset,
            total_height + header_y_offset,
        ))?;

        // Render column headers
        if options.show_headers {
            render_column_headers(&mut svg, col_widths, min_col, header_x_offset, options)?;
            render_row_headers(&mut svg, &row_heights, min_row, header_y_offset, options)?;
        }

        let layouts = LayoutGrid {
            col_widths,
            col_styles: &column_metadata.styles,
            row_heights: &row_heights,
            min_col,
            min_row,
            x_offset: header_x_offset,
            y_offset: header_y_offset,
        };

        // Render cell fills
        let mut styles = StyleCache::new(stylesheet, theme);
        render_cell_fills(&mut svg, ws, &mut styles, theme, &layouts)?;

        // Render gridlines
        if options.show_gridlines {
            render_gridlines(
                &mut svg,
                col_widths,
                &row_heights,
                total_width,
                total_height,
                header_x_offset,
                header_y_offset,
            )?;
        }

        // Render cell borders
        render_cell_borders(&mut svg, ws, &mut styles, theme, &layouts, min_col, min_row)?;

        // Render cell text
        render_cell_text(
            &mut svg,
            ws,
            &mut styles,
            &layouts,
            (min_col, min_row),
            (sst, theme, options),
        )?;

        svg.push_str("</svg>")?;
        Ok(svg.finish())
    }

    /// Compute pixel heights for each row in the range.
    fn compute_row_heights(ws: &WorksheetXml, min_row: u32, max_row: u32) -> Result<Vec<f64>> {
        let count = usize::try_from(u64::from(max_row - min_row) + 1)
            .map_err(|_| Error::Internal("render row count is not addressable".to_string()))?;
        let mut heights = Vec::new();
        heights
            .try_reserve_exact(count)
            .map_err(|_| Error::Internal("render row layout allocation failed".to_string()))?;
        for row_num in min_row..=max_row {
            heights.push(match get_row_height(ws, row_num) {
                Some(h) => row_height_to_px(h),
                None => DEFAULT_ROW_HEIGHT_PX,
            });
        }
        Ok(heights)
    }

    /// Render column header labels (A, B, C, ...).
    fn render_column_headers(
        svg: &mut SvgOutput,
        col_widths: &[f64],
        min_col: u32,
        x_offset: f64,
        _options: &RenderOptions,
    ) -> Result<()> {
        let total_w: f64 = col_widths.iter().sum();
        svg.push_str(&format!(
        "<rect x=\"{x_offset}\" y=\"0\" width=\"{total_w}\" height=\"{HEADER_HEIGHT}\" fill=\"{HEADER_BG_COLOR}\"/>",
    ))?;

        let mut x = x_offset;
        for (i, &w) in col_widths.iter().enumerate() {
            let col_num = min_col + i as u32;
            let col_name = column_number_to_name(col_num).unwrap_or_default();
            let text_x = x + w / 2.0;
            let text_y = HEADER_HEIGHT / 2.0 + 4.0;
            svg.push_str(&format!(
            "<text x=\"{text_x}\" y=\"{text_y}\" text-anchor=\"middle\" fill=\"{HEADER_TEXT_COLOR}\" font-size=\"10\">{col_name}</text>",
        ))?;
            x += w;
        }
        Ok(())
    }

    /// Render row header labels (1, 2, 3, ...).
    fn render_row_headers(
        svg: &mut SvgOutput,
        row_heights: &[f64],
        min_row: u32,
        y_offset: f64,
        _options: &RenderOptions,
    ) -> Result<()> {
        let total_h: f64 = row_heights.iter().sum();
        svg.push_str(&format!(
        "<rect x=\"0\" y=\"{y_offset}\" width=\"{HEADER_WIDTH}\" height=\"{total_h}\" fill=\"{HEADER_BG_COLOR}\"/>",
    ))?;

        let mut y = y_offset;
        for (i, &h) in row_heights.iter().enumerate() {
            let row_num = min_row + i as u32;
            let text_x = HEADER_WIDTH / 2.0;
            let text_y = y + h / 2.0 + 4.0;
            svg.push_str(&format!(
            "<text x=\"{text_x}\" y=\"{text_y}\" text-anchor=\"middle\" fill=\"{HEADER_TEXT_COLOR}\" font-size=\"10\">{row_num}</text>",
        ))?;
            y += h;
        }
        Ok(())
    }

    /// Render cell background fills.
    fn render_cell_fills(
        svg: &mut SvgOutput,
        ws: &WorksheetXml,
        styles: &mut StyleCache<'_>,
        theme: &ThemeColors,
        layouts: &LayoutGrid<'_>,
    ) -> Result<()> {
        let mut scratch = String::new();
        layouts.for_each(|layout| {
            let style_id = find_cell_style(ws, layout.col, layout.row, layout.column_style);
            if style_id == 0 {
                return Ok(());
            }
            if let Some(fill) = styles.fill(style_id) {
                if fill.pattern == PatternType::Solid {
                    if let Some(ref color) = fill.fg_color {
                        let hex = style_color_to_hex(color, theme)?;
                        svg.push_fmt(
                            &mut scratch,
                            format_args!(
                                r#"<rect x="{}" y="{}" width="{}" height="{}" fill="{}"/>"#,
                                layout.x, layout.y, layout.width, layout.height, hex
                            ),
                        )?;
                    }
                }
            }
            Ok(())
        })
    }

    /// Render gridlines.
    fn render_gridlines(
        svg: &mut SvgOutput,
        col_widths: &[f64],
        row_heights: &[f64],
        total_width: f64,
        total_height: f64,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let mut y = y_offset;
        for h in row_heights {
            y += h;
            let x2 = x_offset + total_width;
            svg.push_str(&format!(
            "<line x1=\"{x_offset}\" y1=\"{y}\" x2=\"{x2}\" y2=\"{y}\" stroke=\"{GRIDLINE_COLOR}\" stroke-width=\"0.5\"/>",
        ))?;
        }

        let mut x = x_offset;
        for w in col_widths {
            x += w;
            let y2 = y_offset + total_height;
            svg.push_str(&format!(
            "<line x1=\"{x}\" y1=\"{y_offset}\" x2=\"{x}\" y2=\"{y2}\" stroke=\"{GRIDLINE_COLOR}\" stroke-width=\"0.5\"/>",
        ))?;
        }
        Ok(())
    }

    /// Render cell borders.
    fn render_cell_borders(
        svg: &mut SvgOutput,
        ws: &WorksheetXml,
        styles: &mut StyleCache<'_>,
        theme: &ThemeColors,
        layouts: &LayoutGrid<'_>,
        _min_col: u32,
        _min_row: u32,
    ) -> Result<()> {
        let mut scratch = String::new();
        layouts.for_each(|layout| {
        let style_id = find_cell_style(ws, layout.col, layout.row, layout.column_style);
        if style_id == 0 {
            return Ok(());
        }
        let border = match styles.border(style_id) {
            Some(b) => b,
            None => return Ok(()),
        };

        let x1 = layout.x;
        let y1 = layout.y;
        let x2 = layout.x + layout.width;
        let y2 = layout.y + layout.height;

        if let Some(ref left) = border.left {
            let (sw, color) = border_line_attrs(left.style, left.color.as_ref(), theme)?;
            svg.push_fmt(&mut scratch, format_args!(
                r#"<line x1="{x1}" y1="{y1}" x2="{x1}" y2="{y2}" stroke="{color}" stroke-width="{sw}"/>"#,
            ))?;
        }
        if let Some(ref right) = border.right {
            let (sw, color) = border_line_attrs(right.style, right.color.as_ref(), theme)?;
            svg.push_fmt(&mut scratch, format_args!(
                r#"<line x1="{x2}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{color}" stroke-width="{sw}"/>"#,
            ))?;
        }
        if let Some(ref top) = border.top {
            let (sw, color) = border_line_attrs(top.style, top.color.as_ref(), theme)?;
            svg.push_fmt(&mut scratch, format_args!(
                r#"<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y1}" stroke="{color}" stroke-width="{sw}"/>"#,
            ))?;
        }
        if let Some(ref bottom) = border.bottom {
            let (sw, color) = border_line_attrs(bottom.style, bottom.color.as_ref(), theme)?;
            svg.push_fmt(&mut scratch, format_args!(
                r#"<line x1="{x1}" y1="{y2}" x2="{x2}" y2="{y2}" stroke="{color}" stroke-width="{sw}"/>"#,
            ))?;
        }
        Ok(())
    })
    }

    /// Render cell text values.
    fn render_cell_text(
        svg: &mut SvgOutput,
        ws: &WorksheetXml,
        styles: &mut StyleCache<'_>,
        layouts: &LayoutGrid<'_>,
        _origin: (u32, u32),
        context: (&SharedStringTable, &ThemeColors, &RenderOptions),
    ) -> Result<()> {
        // Grouped arguments of the original signature; the body is unchanged.
        let (sst, theme, options) = context;
        let mut scratch = String::new();
        let mut staged = String::new();
        // Escaped font-family attribute values keyed by font name.
        let mut font_families: HashMap<String, String> = HashMap::new();
        layouts.for_each(|layout| {
            let Some(cell) = find_cell(ws, layout.col, layout.row) else {
                return Ok(());
            };
            let cell_text = CellText::from_cell(cell, sst);
            if cell_text.is_empty() {
                return Ok(());
            }

            let style_id = find_cell_style(ws, layout.col, layout.row, layout.column_style);
            let (font, alignment) = styles.font_and_alignment(style_id);
            let alignment = alignment.as_ref();

            let (text_x, anchor) = compute_text_x(layout, alignment);
            let text_y = compute_text_y(layout, alignment, font, options)?;

            let mut attrs = svg.stage_with(std::mem::take(&mut staged));
            attrs.push_fmt(&mut scratch, format_args!(r#" x="{text_x}" y="{text_y}""#))?;
            attrs.push_fmt(&mut scratch, format_args!(r#" text-anchor="{anchor}""#))?;

            if let Some(f) = font {
                if f.bold {
                    attrs.push_str(r#" font-weight="bold""#)?;
                }
                if f.italic {
                    attrs.push_str(r#" font-style="italic""#)?;
                }
                if let Some(ref name) = f.name {
                    attrs.push_str(r#" font-family=""#)?;
                    // A cached value that fits cannot hit any intermediate limit
                    // in css_font_family_attribute (its staged lengths never
                    // exceed the final escaped length); otherwise recompute so
                    // the outcome, including any error, is unchanged.
                    match font_families.get(name.as_str()) {
                        Some(escaped) if attrs.fits(escaped.len()) => attrs.push_str(escaped)?,
                        _ => {
                            let escaped = css_font_family_attribute(name, &attrs)?;
                            attrs.push_str(&escaped)?;
                            font_families.insert(name.clone(), escaped);
                        }
                    }
                    attrs.push_str("\"")?;
                }
                if let Some(size) = f.size {
                    validate_positive_finite(size, "font size must be positive and finite")?;
                    attrs.push_fmt(&mut scratch, format_args!(r#" font-size="{size}""#))?;
                }
                if let Some(ref color) = f.color {
                    let hex = style_color_to_hex(color, theme)?;
                    attrs.push_fmt(&mut scratch, format_args!(r#" fill="{hex}""#))?;
                }
                let mut decorations = Vec::new();
                if f.underline {
                    decorations.push("underline");
                }
                if f.strikethrough {
                    decorations.push("line-through");
                }
                if !decorations.is_empty() {
                    attrs.push_str(&format!(r#" text-decoration="{}""#, decorations.join(" ")))?;
                }
            }

            svg.push_str("<text")?;
            let attrs = attrs.finish();
            svg.push_str(&attrs)?;
            staged = attrs;
            svg.push_str(">")?;
            cell_text.write_escaped(svg)?;
            svg.push_str("</text>")?;
            Ok(())
        })
    }

    /// Compute the x position and text-anchor for a cell's text based on alignment.
    fn compute_text_x(
        layout: &CellLayout,
        alignment: Option<&AlignmentStyle>,
    ) -> (f64, &'static str) {
        let padding = 3.0;
        match alignment.and_then(|a| a.horizontal) {
            Some(HorizontalAlign::Center) | Some(HorizontalAlign::CenterContinuous) => {
                (layout.x + layout.width / 2.0, "middle")
            }
            Some(HorizontalAlign::Right) => (layout.x + layout.width - padding, "end"),
            _ => (layout.x + padding, "start"),
        }
    }

    /// Compute the y position for a cell's text based on vertical alignment.
    fn compute_text_y(
        layout: &CellLayout,
        alignment: Option<&AlignmentStyle>,
        font: Option<&FontStyle>,
        options: &RenderOptions,
    ) -> Result<f64> {
        let font_size = font
            .and_then(|f| f.size)
            .unwrap_or(options.default_font_size);
        validate_positive_finite(font_size, "font size must be positive and finite")?;
        Ok(match alignment.and_then(|a| a.vertical) {
            Some(VerticalAlign::Top) => layout.y + font_size + 2.0,
            Some(VerticalAlign::Center) => layout.y + layout.height / 2.0 + font_size / 3.0,
            _ => layout.y + layout.height - 4.0,
        })
    }

    /// Find the style ID for a cell at the given coordinates.
    fn find_cell_style(ws: &WorksheetXml, col: u32, row: u32, column_style: u32) -> u32 {
        let row_data = ws
            .sheet_data
            .rows
            .binary_search_by_key(&row, |r| r.r)
            .ok()
            .map(|idx| &ws.sheet_data.rows[idx]);

        if let Some(row_data) = row_data {
            if let Some(cell) = row_data
                .cells
                .binary_search_by_key(&col, |c| c.col)
                .ok()
                .map(|idx| &row_data.cells[idx])
            {
                if let Some(style) = cell.s {
                    return style;
                }
            }
            if let Some(style) = row_data.s {
                return style;
            }
        }

        column_style
    }

    /// Find a cell at the given coordinates without cloning its value.
    fn find_cell(ws: &WorksheetXml, col: u32, row: u32) -> Option<&Cell> {
        ws.sheet_data
            .rows
            .binary_search_by_key(&row, |r| r.r)
            .ok()
            .and_then(|idx| {
                let row_data = &ws.sheet_data.rows[idx];
                row_data
                    .cells
                    .binary_search_by_key(&col, |c| c.col)
                    .ok()
                    .map(|ci| &row_data.cells[ci])
            })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::sst::SharedStringTable;
    use crate::style::{add_style, BorderSideStyle, Style};
    use sheetkit_xml::styles::StyleSheet;
    use sheetkit_xml::worksheet::{Cell, CellTypeTag, Col, Cols, Row, SheetData, WorksheetXml};

    fn rgb(color: &str) -> StyleColor {
        StyleColor::Rgb(color.to_string())
    }

    fn font_style(font: FontStyle) -> Style {
        Style {
            font: Some(font),
            ..Default::default()
        }
    }

    fn pattern_style(pattern: PatternType, color: StyleColor) -> Style {
        Style {
            fill: Some(FillStyle {
                pattern,
                fg_color: Some(color),
                bg_color: None,
                gradient: None,
            }),
            ..Default::default()
        }
    }

    fn solid_style(color: &str) -> Style {
        pattern_style(PatternType::Solid, rgb(color))
    }

    fn border_side(style: BorderLineStyle, color: StyleColor) -> Option<BorderSideStyle> {
        Some(BorderSideStyle {
            style,
            color: Some(color),
        })
    }

    fn border_box(style: BorderLineStyle, color: StyleColor) -> Option<BorderStyle> {
        Some(BorderStyle {
            left: border_side(style, color.clone()),
            right: border_side(style, color.clone()),
            top: border_side(style, color.clone()),
            bottom: border_side(style, color),
            diagonal: None,
        })
    }

    fn aligned_style(horizontal: HorizontalAlign) -> Style {
        Style {
            alignment: Some(AlignmentStyle {
                horizontal: Some(horizontal),
                ..Default::default()
            }),
            ..Default::default()
        }
    }

    /// Solid fill, font and border in the theme colors 4, 5 and 6.
    fn theme_colored_style() -> Style {
        Style {
            font: Some(FontStyle {
                color: Some(StyleColor::Theme(5)),
                ..Default::default()
            }),
            border: border_box(BorderLineStyle::Thin, StyleColor::Theme(6)),
            ..pattern_style(PatternType::Solid, StyleColor::Theme(4))
        }
    }

    fn default_options(sheet: &str) -> RenderOptions {
        RenderOptions {
            sheet_name: sheet.to_string(),
            ..RenderOptions::default()
        }
    }

    fn make_num_cell(r: &str, col: u32, v: &str) -> Cell {
        Cell {
            r: r.try_into().unwrap(),
            col,
            v: Some(v.to_string()),
            ..Default::default()
        }
    }

    fn make_sst_cell(r: &str, col: u32, sst_idx: u32) -> Cell {
        Cell {
            r: r.try_into().unwrap(),
            col,
            t: CellTypeTag::SharedString,
            v: Some(sst_idx.to_string()),
            ..Default::default()
        }
    }

    fn simple_ws_and_sst() -> (WorksheetXml, SharedStringTable) {
        let mut sst = SharedStringTable::new();
        sst.add("Name"); // 0
        sst.add("Score"); // 1
        sst.add("Alice"); // 2

        let sheet_data = SheetData {
            rows: vec![
                Row {
                    r: 1,
                    cells: vec![make_sst_cell("A1", 1, 0), make_sst_cell("B1", 2, 1)],
                    ..Default::default()
                },
                Row {
                    r: 2,
                    cells: vec![make_sst_cell("A2", 1, 2), make_num_cell("B2", 2, "95")],
                    ..Default::default()
                },
            ],
        };
        let ws = WorksheetXml {
            sheet_data,
            ..Default::default()
        };
        (ws, sst)
    }

    /// Per-character reference for `SvgOutput::push_escaped`.
    fn push_escaped_per_char(
        out: &mut SvgOutput,
        value: &str,
        escape: impl Fn(char) -> Option<&'static str>,
    ) -> Result<()> {
        for c in value.chars() {
            match escape(c) {
                Some(replacement) => out.push_str(replacement)?,
                None => {
                    let mut encoded = [0; 4];
                    out.push_str(c.encode_utf8(&mut encoded))?;
                }
            }
        }
        Ok(())
    }

    fn outcome(result: Result<()>, out: SvgOutput) -> std::result::Result<String, (u64, u64)> {
        match result {
            Ok(()) => Ok(out.finish()),
            Err(error) => {
                let metadata = error.resource_metadata().unwrap();
                Err((metadata.limit(), metadata.observed()))
            }
        }
    }

    #[test]
    fn push_escaped_matches_per_char_output_and_limit_errors() {
        let value = "ab&c<d>e\"f'g\u{e9}\u{d55c}\u{1F600}hij";
        for limit in 0..48 {
            for prefix in [0usize, 3] {
                let mut fast = SvgOutput::new(limit);
                let mut slow = SvgOutput::new(limit);
                let prefix = "x".repeat(prefix);
                let fast_prefix = fast.push_str(&prefix);
                let slow_prefix = slow.push_str(&prefix);
                assert_eq!(fast_prefix.is_ok(), slow_prefix.is_ok());
                if fast_prefix.is_err() {
                    continue;
                }
                let fast_result = fast.push_escaped(value, xml_text_escape_char);
                let slow_result = push_escaped_per_char(&mut slow, value, xml_text_escape_char);
                assert_eq!(
                    outcome(fast_result, fast),
                    outcome(slow_result, slow),
                    "limit {limit}"
                );
            }
        }
    }

    #[test]
    fn repeated_font_family_matches_first_rendering() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();
        let style = add_style(
            &mut ss,
            &font_style(FontStyle {
                name: Some("My \"Font\" & <Co>".to_string()),
                size: Some(12.0),
                ..Default::default()
            }),
        )
        .unwrap();
        for row in &mut ws.sheet_data.rows {
            for cell in &mut row.cells {
                cell.s = Some(style);
            }
        }
        let svg = render_to_svg(&ws, &sst, &ss, &default_options("Sheet1")).unwrap();
        let expected = r#" font-family="&quot;My \&quot;Font\&quot; \26  \3C Co\3E &quot;""#;
        assert_eq!(svg.matches(expected).count(), 4, "{svg}");
    }

    #[test]
    fn test_render_produces_valid_svg() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(svg.starts_with("<svg"));
        assert!(svg.ends_with("</svg>"));
        assert!(svg.contains("xmlns=\"http://www.w3.org/2000/svg\""));
    }

    #[test]
    fn render_dense_area_accepts_exact_limit_and_rejects_plus_one() {
        let (ws, sst) = simple_ws_and_sst();
        let stylesheet = StyleSheet::default();
        let mut options = default_options("Sheet1");
        options.range = Some("A1:B2".to_string());
        let exact = TraversalLimits::new(2, 2, 4, 1024 * 1024).unwrap();
        render_to_svg_with_limits(&ws, &sst, &stylesheet, &options, exact).unwrap();

        let plus_one = TraversalLimits::new(2, 2, 3, 1024 * 1024).unwrap();
        let error =
            render_to_svg_with_limits(&ws, &sst, &stylesheet, &options, plus_one).unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.operation(), ResourceOperation::Render);
        assert_eq!(metadata.dimension(), ResourceDimension::CellCount);
        assert_eq!(metadata.limit(), 3);
        assert_eq!(metadata.observed(), 4);
    }

    #[test]
    fn range_discovery_charges_duplicate_cell_visits() {
        let mut ws = WorksheetXml::default();
        ws.sheet_data.rows = vec![Row {
            r: 1,
            cells: vec![make_num_cell("A1", 1, "1"), make_num_cell("A1", 1, "2")],
            ..Default::default()
        }];
        let options = default_options("Sheet1");
        let exact = TraversalLimits::new(1, 1, 2, 1024 * 1024).unwrap();
        render_to_svg_with_limits(
            &ws,
            &SharedStringTable::new(),
            &StyleSheet::default(),
            &options,
            exact,
        )
        .unwrap();

        let plus_one = TraversalLimits::new(1, 1, 1, 1024 * 1024).unwrap();
        let error = render_to_svg_with_limits(
            &ws,
            &SharedStringTable::new(),
            &StyleSheet::default(),
            &options,
            plus_one,
        )
        .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.dimension(), ResourceDimension::CellCount);
        assert_eq!(metadata.limit(), 1);
        assert_eq!(metadata.observed(), 2);
    }

    #[test]
    fn range_discovery_charges_duplicate_row_visits() {
        let mut ws = WorksheetXml::default();
        let duplicate_row = Row {
            r: 1,
            cells: vec![make_num_cell("A1", 1, "1")],
            ..Default::default()
        };
        ws.sheet_data.rows = vec![duplicate_row.clone(), duplicate_row];
        let options = default_options("Sheet1");
        let exact = TraversalLimits::new(2, 1, 2, 1024 * 1024).unwrap();
        render_to_svg_with_limits(
            &ws,
            &SharedStringTable::new(),
            &StyleSheet::default(),
            &options,
            exact,
        )
        .unwrap();

        let plus_one = TraversalLimits::new(1, 1, 2, 1024 * 1024).unwrap();
        let error = render_to_svg_with_limits(
            &ws,
            &SharedStringTable::new(),
            &StyleSheet::default(),
            &options,
            plus_one,
        )
        .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.dimension(), ResourceDimension::RowCount);
        assert_eq!(metadata.limit(), 1);
        assert_eq!(metadata.observed(), 2);
    }

    #[test]
    fn bounded_text_escape_rejects_before_growing_output() {
        let text = "<&>".repeat(1_000_000);
        let mut output = SvgOutput::new(16);

        let error = push_xml_text(&mut output, &text).unwrap_err();

        assert!(matches!(error, Error::ResourceLimitExceeded(_)));
        assert_eq!(output.value.capacity(), 0);
    }

    #[test]
    fn font_family_helper_uses_the_caller_output_limit() {
        let font_family = "<&>".repeat(1_000_000);
        let output = SvgOutput::new(16);

        let error = css_font_family_attribute(&font_family, &output).unwrap_err();

        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.dimension(), ResourceDimension::OutputBytes);
        assert_eq!(metadata.limit(), 16);
    }

    #[test]
    fn render_admits_far_rows_before_layout_allocation() {
        let mut ws = WorksheetXml::default();
        ws.sheet_data.rows = vec![
            Row {
                r: 1,
                cells: vec![make_num_cell("A1", 1, "1")],
                ..Default::default()
            },
            Row {
                r: 1_048_576,
                cells: vec![make_num_cell("A1048576", 1, "2")],
                ..Default::default()
            },
        ];
        let options = default_options("Sheet1");
        let limits = TraversalLimits::new(1_048_576, 1, 2, 1024).unwrap();
        let error = render_to_svg_with_limits(
            &ws,
            &SharedStringTable::new(),
            &StyleSheet::default(),
            &options,
            limits,
        )
        .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.dimension(), ResourceDimension::CellCount);
        assert_eq!(metadata.observed(), 1_048_576);
    }

    #[test]
    fn explicit_default_limits_preserve_svg_output() {
        let (ws, sst) = simple_ws_and_sst();
        let stylesheet = StyleSheet::default();
        let options = default_options("Sheet1");
        let default_svg = render_to_svg(&ws, &sst, &stylesheet, &options).unwrap();
        let explicit_svg =
            render_to_svg_with_limits(&ws, &sst, &stylesheet, &options, TraversalLimits::default())
                .unwrap();
        assert_eq!(default_svg, explicit_svg);

        let exact = TraversalLimits::new(2, 2, 4, default_svg.len() as u64).unwrap();
        assert_eq!(
            render_to_svg_with_limits(&ws, &sst, &stylesheet, &options, exact).unwrap(),
            default_svg
        );
        let too_small = TraversalLimits::new(2, 2, 4, default_svg.len() as u64 - 1).unwrap();
        let error =
            render_to_svg_with_limits(&ws, &sst, &stylesheet, &options, too_small).unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.dimension(), ResourceDimension::OutputBytes);
    }

    #[test]
    fn test_render_contains_cell_text() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains(">Name<"),
            "SVG should contain cell text 'Name'"
        );
        assert!(
            svg.contains(">Score<"),
            "SVG should contain cell text 'Score'"
        );
        assert!(
            svg.contains(">Alice<"),
            "SVG should contain cell text 'Alice'"
        );
        assert!(svg.contains(">95<"), "SVG should contain cell text '95'");
    }

    #[test]
    fn test_render_contains_headers() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(svg.contains(">A<"), "SVG should contain column header 'A'");
        assert!(svg.contains(">B<"), "SVG should contain column header 'B'");
        assert!(svg.contains(">1<"), "SVG should contain row header '1'");
        assert!(svg.contains(">2<"), "SVG should contain row header '2'");
    }

    #[test]
    fn test_render_no_headers() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut opts = default_options("Sheet1");
        opts.show_headers = false;

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        // With headers off, the header background rects should not appear
        assert!(
            !svg.contains("fill=\"#F0F0F0\""),
            "SVG should not contain header backgrounds"
        );
    }

    #[test]
    fn test_render_no_gridlines() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut opts = default_options("Sheet1");
        opts.show_gridlines = false;

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            !svg.contains("stroke=\"#D0D0D0\""),
            "SVG should not contain gridlines"
        );
    }

    #[test]
    fn test_render_with_gridlines() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("stroke=\"#D0D0D0\""),
            "SVG should contain gridlines"
        );
    }

    #[test]
    fn test_render_custom_col_widths() {
        let (mut ws, sst) = simple_ws_and_sst();
        crate::col::set_col_width(&mut ws, "A", 20.0).unwrap();

        let ss = StyleSheet::default();
        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(svg.starts_with("<svg"));
        assert!(svg.contains(">Name<"));
    }

    #[test]
    fn column_metadata_index_resolves_overlaps_with_first_definition_winning() {
        let mut ws = WorksheetXml::default();
        let definition_count = 4_096usize;
        let visible_columns = 64usize;
        let mut definitions = Vec::with_capacity(definition_count);
        for index in 0..definition_count {
            definitions.push(Col {
                min: 1,
                max: visible_columns as u32,
                width: Some(10.0 + index as f64),
                style: Some(index as u32),
                custom_width: Some(true),
                ..Default::default()
            });
        }
        ws.cols = Some(Cols { cols: definitions });

        let metadata = ColumnMetadataIndex::build(&ws, 1, visible_columns as u32).unwrap();

        assert_eq!(metadata.widths.len(), visible_columns);
        assert_eq!(metadata.styles.len(), visible_columns);
        assert!(metadata
            .widths
            .iter()
            .all(|width| *width == col_width_to_px(10.0)));
        assert!(metadata.styles.iter().all(|style| *style == 0));

        let mut options = default_options("Sheet1");
        let last_column = column_number_to_name(visible_columns as u32).unwrap();
        options.range = Some(format!("A1:{last_column}64"));
        let svg = render_to_svg(
            &ws,
            &SharedStringTable::new(),
            &StyleSheet::default(),
            &options,
        )
        .unwrap();
        assert!(svg.ends_with("</svg>"));
    }

    #[test]
    fn test_render_custom_row_heights() {
        let (mut ws, sst) = simple_ws_and_sst();
        crate::row::set_row_height(&mut ws, 1, 30.0).unwrap();

        let ss = StyleSheet::default();
        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(svg.starts_with("<svg"));
        assert!(svg.contains(">Name<"));
    }

    #[test]
    fn test_render_with_range() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut opts = default_options("Sheet1");
        opts.range = Some("A1:A2".to_string());

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(svg.contains(">Name<"));
        assert!(svg.contains(">Alice<"));
        // B column should not appear if the range is just A1:A2
        assert!(!svg.contains(">Score<"));
    }

    #[test]
    fn test_render_empty_sheet() {
        let ws = WorksheetXml::default();
        let sst = SharedStringTable::new();
        let ss = StyleSheet::default();
        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(svg.starts_with("<svg"));
        assert!(svg.ends_with("</svg>"));
    }

    #[test]
    fn test_render_bold_text() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let bold_style = font_style(FontStyle {
            bold: true,
            ..Default::default()
        });
        let style_id = add_style(&mut ss, &bold_style).unwrap();

        // Apply style to cell A1
        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("font-weight=\"bold\""),
            "SVG should contain bold font attribute"
        );
    }

    #[test]
    fn test_render_colored_fill() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let fill_style = solid_style("FFFFFF00");
        let style_id = add_style(&mut ss, &fill_style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("fill=\"#FFFF00\""),
            "SVG should contain yellow fill color"
        );
    }

    #[test]
    fn test_render_applies_row_style_when_cell_has_no_style() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();
        let style_id = add_style(&mut ss, &solid_style("FFFF0000")).unwrap();
        ws.sheet_data.rows[0].s = Some(style_id);

        let svg = render_to_svg(&ws, &sst, &ss, &default_options("Sheet1")).unwrap();

        assert!(svg.contains("fill=\"#FF0000\""));
    }

    #[test]
    fn test_render_applies_column_style_when_cell_and_row_have_no_style() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();
        let style_id = add_style(&mut ss, &solid_style("FF00FF00")).unwrap();
        ws.cols = Some(Cols {
            cols: vec![Col {
                min: 1,
                max: 1,
                style: Some(style_id),
                ..Default::default()
            }],
        });

        let svg = render_to_svg(&ws, &sst, &ss, &default_options("Sheet1")).unwrap();

        assert!(svg.contains("fill=\"#00FF00\""));
    }

    #[test]
    fn test_cell_style_precedence_includes_explicit_default_style() {
        let (mut ws, _sst) = simple_ws_and_sst();
        ws.sheet_data.rows[0].s = Some(2);
        ws.sheet_data.rows[0].cells[0].s = Some(0);
        ws.cols = Some(Cols {
            cols: vec![Col {
                min: 1,
                max: 2,
                style: Some(3),
                ..Default::default()
            }],
        });

        assert_eq!(cell_style_in_row(find_row(&ws, 1), 1, 3), 0);
        assert_eq!(cell_style_in_row(find_row(&ws, 1), 2, 3), 2);
        assert_eq!(cell_style_in_row(find_row(&ws, 3), 1, 3), 3);
    }

    #[test]
    fn test_render_resolves_theme_colors_with_default_theme() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();
        let style_id = add_style(&mut ss, &theme_colored_style()).unwrap();
        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let svg = render_to_svg(&ws, &sst, &ss, &default_options("Sheet1")).unwrap();

        assert!(svg.contains("fill=\"#4472C4\""));
        assert!(svg.contains("fill=\"#ED7D31\""));
        assert!(svg.contains("stroke=\"#A5A5A5\""));
    }

    #[test]
    fn test_render_resolves_theme_colors_with_supplied_theme() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();
        let style_id = add_style(&mut ss, &theme_colored_style()).unwrap();
        ws.sheet_data.rows[0].cells[0].s = Some(style_id);
        let mut theme = crate::theme::default_theme_colors();
        theme.colors[4] = "FF112233".to_string();
        theme.colors[5] = "FF445566".to_string();
        theme.colors[6] = "FF778899".to_string();

        let svg =
            render_to_svg_with_theme(&ws, &sst, &ss, &theme, &default_options("Sheet1")).unwrap();

        assert!(svg.contains("fill=\"#112233\""));
        assert!(svg.contains("fill=\"#445566\""));
        assert!(svg.contains("stroke=\"#778899\""));
    }

    #[test]
    fn test_render_font_color() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let style = font_style(FontStyle {
            color: Some(rgb("FFFF0000")),
            ..Default::default()
        });
        let style_id = add_style(&mut ss, &style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("fill=\"#FF0000\""),
            "SVG should contain red font color"
        );
    }

    #[test]
    fn test_render_with_shared_strings() {
        let mut sst = SharedStringTable::new();
        sst.add("Hello");
        sst.add("World");

        let sheet_data = SheetData {
            rows: vec![Row {
                r: 1,
                cells: vec![
                    Cell {
                        r: "A1".try_into().unwrap(),
                        col: 1,
                        t: CellTypeTag::SharedString,
                        v: Some("0".to_string()),
                        ..Default::default()
                    },
                    Cell {
                        r: "B1".try_into().unwrap(),
                        col: 2,
                        t: CellTypeTag::SharedString,
                        v: Some("1".to_string()),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
        };
        let ws = WorksheetXml {
            sheet_data,
            ..Default::default()
        };

        let ss = StyleSheet::default();
        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(svg.contains(">Hello<"));
        assert!(svg.contains(">World<"));
    }

    #[test]
    fn test_render_xml_escaping() {
        let text = "</text><script>a & b</script>";
        let mut sst = SharedStringTable::new();
        sst.add(text);
        let mut ws = WorksheetXml::default();
        ws.sheet_data.rows = vec![Row {
            r: 1,
            cells: vec![make_sst_cell("A1", 1, 0)],
            ..Default::default()
        }];

        let svg = render_to_svg(
            &ws,
            &sst,
            &StyleSheet::default(),
            &default_options("Sheet1"),
        )
        .unwrap();

        assert!(!svg.contains("<script>"));
        assert!(
            svg.contains(">&lt;/text&gt;&lt;script&gt;a &amp; b&lt;/script&gt;</text>"),
            "{svg}"
        );
    }

    #[test]
    fn test_xml_escape_special_chars() {
        assert_eq!(xml_text_escape("a&b").unwrap(), "a&amp;b");
        assert_eq!(xml_text_escape("a<b").unwrap(), "a&lt;b");
        assert_eq!(xml_text_escape("a>b").unwrap(), "a&gt;b");
        assert_eq!(xml_text_escape("a\"b").unwrap(), "a\"b");
        assert_eq!(xml_text_escape("a'b").unwrap(), "a'b");
        assert_eq!(xml_text_escape("normal").unwrap(), "normal");
    }

    #[test]
    fn test_style_color_to_hex_argb() {
        let color = StyleColor::Rgb("FFFF0000".to_string());
        assert_eq!(
            style_color_to_hex(&color, &default_theme_colors()).unwrap(),
            "#FF0000"
        );
    }

    #[test]
    fn test_style_color_to_hex_rgb() {
        let color = StyleColor::Rgb("00FF00".to_string());
        assert_eq!(
            style_color_to_hex(&color, &default_theme_colors()).unwrap(),
            "#00FF00"
        );
    }

    #[test]
    fn test_style_color_to_hex_theme_uses_default_theme() {
        let color = StyleColor::Theme(4);
        assert_eq!(
            style_color_to_hex(&color, &default_theme_colors()).unwrap(),
            "#4472C4"
        );
    }

    #[test]
    fn test_border_line_attrs_thin() {
        let (sw, color) =
            border_line_attrs(BorderLineStyle::Thin, None, &default_theme_colors()).unwrap();
        assert_eq!(sw, 1.0);
        assert_eq!(color, "#000000");
    }

    #[test]
    fn test_border_line_attrs_thick_with_color() {
        let c = StyleColor::Rgb("FF0000FF".to_string());
        let (sw, color) =
            border_line_attrs(BorderLineStyle::Thick, Some(&c), &default_theme_colors()).unwrap();
        assert_eq!(sw, 3.0);
        assert_eq!(color, "#0000FF");
    }

    #[test]
    fn test_render_center_aligned_text() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let style = aligned_style(HorizontalAlign::Center);
        let style_id = add_style(&mut ss, &style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("text-anchor=\"middle\""),
            "SVG should contain centered text"
        );
    }

    #[test]
    fn test_render_right_aligned_text() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let style = aligned_style(HorizontalAlign::Right);
        let style_id = add_style(&mut ss, &style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("text-anchor=\"end\""),
            "SVG should contain right-aligned text"
        );
    }

    #[test]
    fn test_render_italic_text() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let style = font_style(FontStyle {
            italic: true,
            ..Default::default()
        });
        let style_id = add_style(&mut ss, &style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("font-style=\"italic\""),
            "SVG should contain italic text"
        );
    }

    #[test]
    fn test_render_border_lines() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let style = Style {
            border: border_box(BorderLineStyle::Thin, rgb("FF000000")),
            ..Default::default()
        };
        let style_id = add_style(&mut ss, &style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("stroke=\"#000000\""),
            "SVG should contain border lines"
        );
    }

    #[test]
    fn test_render_invalid_range_returns_error() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut opts = default_options("Sheet1");
        opts.range = Some("INVALID".to_string());

        let result = render_to_svg(&ws, &sst, &ss, &opts);
        assert!(result.is_err());
    }

    #[test]
    fn test_render_scale_affects_dimensions() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();

        let mut opts1 = default_options("Sheet1");
        opts1.scale = 1.0;
        let svg1 = render_to_svg(&ws, &sst, &ss, &opts1).unwrap();

        let mut opts2 = default_options("Sheet1");
        opts2.scale = 2.0;
        let svg2 = render_to_svg(&ws, &sst, &ss, &opts2).unwrap();

        // Extract width from the SVG tag
        fn extract_width(svg: &str) -> f64 {
            let start = svg.find("width=\"").unwrap() + 7;
            let end = svg[start..].find('"').unwrap() + start;
            svg[start..end].parse().unwrap()
        }

        let w1 = extract_width(&svg1);
        let w2 = extract_width(&svg2);
        assert!(
            (w2 - w1 * 2.0).abs() < 0.01,
            "scale=2.0 should double the width: {w1} vs {w2}"
        );
    }

    #[test]
    fn test_render_underline_text() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let style = font_style(FontStyle {
            underline: true,
            ..Default::default()
        });
        let style_id = add_style(&mut ss, &style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("text-decoration=\"underline\""),
            "SVG should contain underlined text"
        );
    }

    #[test]
    fn test_render_strikethrough_text() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let style = font_style(FontStyle {
            strikethrough: true,
            ..Default::default()
        });
        let style_id = add_style(&mut ss, &style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");

        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains("text-decoration=\"line-through\""),
            "SVG should contain strikethrough text"
        );
    }

    #[test]
    fn test_style_color_to_hex_already_prefixed() {
        let color = StyleColor::Rgb("#FF0000".to_string());
        assert_eq!(
            style_color_to_hex(&color, &default_theme_colors()).unwrap(),
            "#FF0000"
        );
    }

    #[test]
    fn test_style_color_to_hex_prefixed_argb() {
        let color = StyleColor::Rgb("#FFFF0000".to_string());
        assert_eq!(
            style_color_to_hex(&color, &default_theme_colors()).unwrap(),
            "#FF0000"
        );
    }

    #[test]
    fn test_render_underline_and_strikethrough_merged() {
        let (mut ws, sst) = simple_ws_and_sst();
        let mut ss = StyleSheet::default();

        let style = font_style(FontStyle {
            underline: true,
            strikethrough: true,
            ..Default::default()
        });
        let style_id = add_style(&mut ss, &style).unwrap();

        ws.sheet_data.rows[0].cells[0].s = Some(style_id);

        let opts = default_options("Sheet1");
        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();

        assert!(
            svg.contains(r#"text-decoration="underline line-through""#),
            "both decorations should be merged in one attribute"
        );
        let count = svg.matches("text-decoration=").count();
        // Only one text-decoration attribute for the cell A1 text element
        assert_eq!(
            count, 1,
            "text-decoration should appear exactly once, found {count}"
        );
    }

    #[test]
    fn test_render_scale_zero_returns_error() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut opts = default_options("Sheet1");
        opts.scale = 0.0;

        let result = render_to_svg(&ws, &sst, &ss, &opts);
        assert!(result.is_err(), "scale=0 should return an error");
        let err_msg = result.unwrap_err().to_string();
        assert!(
            err_msg.contains("scale must be positive"),
            "error should mention scale: {err_msg}"
        );
    }

    #[test]
    fn test_render_scale_negative_returns_error() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut opts = default_options("Sheet1");
        opts.scale = -1.0;

        let result = render_to_svg(&ws, &sst, &ss, &opts);
        assert!(result.is_err(), "negative scale should return an error");
        let err_msg = result.unwrap_err().to_string();
        assert!(
            err_msg.contains("scale must be positive"),
            "error should mention scale: {err_msg}"
        );
    }

    #[test]
    fn svg_output_limit_accepts_exact_bytes_and_rejects_plus_one() {
        let mut exact = SvgOutput::new(3);
        exact.push_str("abc").unwrap();
        assert_eq!(exact.finish(), "abc");

        let mut over = SvgOutput::new(3);
        over.push_str("abc").unwrap();
        let error = over.push_str("d").unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.operation(), ResourceOperation::Render);
        assert_eq!(metadata.category(), ResourceCategory::Output);
        assert_eq!(metadata.dimension(), ResourceDimension::OutputBytes);
        assert_eq!(metadata.limit(), 3);
        assert_eq!(metadata.observed(), 4);
        assert_eq!(metadata.stage(), Some(ResourceStage::Render));
        assert_eq!(over.finish(), "abc");
    }

    /// Stylesheet with one long-named font and `count` extra cellXfs that all
    /// reference it, so every xf is a distinct style id with the same font.
    fn shared_font_stylesheet(name_len: usize, count: usize) -> StyleSheet {
        let mut ss = StyleSheet::default();
        let style = Style {
            font: Some(FontStyle {
                name: Some("F".repeat(name_len)),
                ..Default::default()
            }),
            ..solid_style("FF00FF00")
        };
        let id = add_style(&mut ss, &style).unwrap() as usize;
        let xf = ss.cell_xfs.xfs[id].clone();
        for _ in 0..count {
            ss.cell_xfs.xfs.push(xf.clone());
        }
        ss
    }

    #[test]
    fn style_cache_retains_one_entry_per_stylesheet_component() {
        let ss = shared_font_stylesheet(4096, 1000);
        let style_count = ss.cell_xfs.xfs.len() as u32;
        let theme = default_theme_colors();
        let mut cache = StyleCache::new(&ss, &theme);
        let mut first_name = None;
        for style_id in 0..style_count + 10 {
            let name = cache
                .font_and_alignment(style_id)
                .0
                .and_then(|font| font.name.as_ref())
                .map(|name| (name.as_ptr(), name.len()));
            cache.fill(style_id);
            cache.border(style_id);
            if let Some((ptr, len)) = name.filter(|(_, len)| *len == 4096) {
                // Every style id resolves to the same retained font name.
                assert_eq!(*first_name.get_or_insert(ptr), ptr);
                assert_eq!(len, 4096);
            }
        }
        assert!(first_name.is_some());
        assert!(cache.fonts.len() <= ss.fonts.fonts.len());
        assert!(cache.fills.len() <= ss.fills.fills.len());
        assert!(cache.borders.len() <= ss.borders.borders.len());
    }

    #[test]
    fn style_cache_does_not_cache_out_of_range_component_ids() {
        let mut ss = StyleSheet::default();
        for id in 0..100u32 {
            let mut xf = ss.cell_xfs.xfs[0].clone();
            xf.font_id = Some(1_000 + id);
            xf.fill_id = Some(1_000 + id);
            xf.border_id = Some(1_000 + id);
            xf.num_fmt_id = Some(100_000 + id);
            ss.cell_xfs.xfs.push(xf);
        }
        let theme = default_theme_colors();
        let mut cache = StyleCache::new(&ss, &theme);
        for style_id in 1..=100 {
            assert!(cache.font_and_alignment(style_id).0.is_none());
            assert!(cache.fill(style_id).is_none());
            assert!(cache.border(style_id).is_none());
        }
        assert!(cache.fonts.is_empty());
        assert!(cache.fills.is_empty());
        assert!(cache.borders.is_empty());
    }

    #[test]
    fn render_many_style_ids_sharing_a_font_matches_single_style() {
        let ss = shared_font_stylesheet(64, 200);
        let base_id = ss.cell_xfs.xfs.len() as u32 - 201;
        let mut ws = WorksheetXml::default();
        let mut shared = ws.clone();
        let mut cells = Vec::new();
        let mut shared_cells = Vec::new();
        for col in 1..=200u32 {
            let r = format!("{}1", column_number_to_name(col).unwrap());
            let mut cell = make_num_cell(&r, col, "1");
            cell.s = Some(base_id + col);
            cells.push(cell.clone());
            cell.s = Some(base_id);
            shared_cells.push(cell);
        }
        ws.sheet_data = SheetData {
            rows: vec![Row {
                r: 1,
                cells,
                ..Default::default()
            }],
        };
        shared.sheet_data = SheetData {
            rows: vec![Row {
                cells: shared_cells,
                ..ws.sheet_data.rows[0].clone()
            }],
        };
        let sst = SharedStringTable::new();
        let opts = default_options("Sheet1");
        let svg = render_to_svg(&ws, &sst, &ss, &opts).unwrap();
        assert_eq!(svg, render_to_svg(&shared, &sst, &ss, &opts).unwrap());
        assert_eq!(svg.matches(&"F".repeat(64)).count(), 200);
    }

    #[test]
    fn display_number_keeps_integers_beyond_i64_range() {
        assert_eq!(display_number(42.0), "42");
        assert_eq!(display_number(-0.0), "0");
        assert_eq!(display_number(9_007_199_254_740_991.0), "9007199254740991");
        assert_eq!(display_number(9_007_199_254_740_992.0), "9007199254740992");
        assert_eq!(display_number(1e19), "10000000000000000000");
        assert_eq!(display_number(-1e19), "-10000000000000000000");
        assert_eq!(
            display_number(9_223_372_036_854_775_808.0),
            "9223372036854776000"
        );
        assert_eq!(
            display_number(12_345_678_901_234_567_890.0),
            "12345678901234567000"
        );
        assert_eq!(display_number(f64::INFINITY), "inf");
    }

    #[test]
    fn render_shows_large_integers_without_saturating() {
        let sheet_data = SheetData {
            rows: vec![Row {
                r: 1,
                cells: vec![
                    make_num_cell("A1", 1, "1E+19"),
                    make_num_cell("B1", 2, "9223372036854776000"),
                ],
                ..Default::default()
            }],
        };
        let ws = WorksheetXml {
            sheet_data,
            ..Default::default()
        };
        let svg = render_to_svg(
            &ws,
            &SharedStringTable::new(),
            &StyleSheet::default(),
            &default_options("Sheet1"),
        )
        .unwrap();
        assert!(svg.contains(">10000000000000000000</text>"));
        assert!(svg.contains(">9223372036854776000</text>"));
        assert!(!svg.contains("9223372036854775807"));
    }

    /// Deterministic xorshift generator for the differential tests.
    struct TestRng(u64);

    impl TestRng {
        fn next(&mut self) -> u64 {
            self.0 ^= self.0 << 13;
            self.0 ^= self.0 >> 7;
            self.0 ^= self.0 << 17;
            self.0
        }

        fn below(&mut self, bound: u64) -> u64 {
            self.next() % bound
        }

        fn chance(&mut self, percent: u64) -> bool {
            self.below(100) < percent
        }

        fn pick<T: Copy>(&mut self, values: &[T]) -> T {
            values[self.below(values.len() as u64) as usize]
        }
    }

    /// Styles covering every drawing path, plus two styles whose colors are
    /// invalid so that error positions are compared too.
    fn differential_stylesheet() -> (StyleSheet, Vec<u32>) {
        let mut ss = StyleSheet::default();
        let styles = [
            solid_style("FFFFFF00"),
            pattern_style(PatternType::Solid, StyleColor::Theme(4)),
            pattern_style(PatternType::Gray125, rgb("FF00FF00")),
            Style {
                border: border_box(BorderLineStyle::Thin, rgb("FF112233")),
                ..Default::default()
            },
            Style {
                border: Some(BorderStyle {
                    left: border_side(BorderLineStyle::Medium, StyleColor::Theme(6)),
                    ..Default::default()
                }),
                ..Default::default()
            },
            Style {
                font: Some(FontStyle {
                    bold: true,
                    italic: true,
                    size: Some(14.0),
                    ..Default::default()
                }),
                alignment: Some(AlignmentStyle {
                    horizontal: Some(HorizontalAlign::Center),
                    vertical: Some(VerticalAlign::Top),
                    ..Default::default()
                }),
                ..Default::default()
            },
            Style {
                font: Some(FontStyle {
                    underline: true,
                    strikethrough: true,
                    ..Default::default()
                }),
                alignment: Some(AlignmentStyle {
                    horizontal: Some(HorizontalAlign::Right),
                    vertical: Some(VerticalAlign::Center),
                    ..Default::default()
                }),
                ..Default::default()
            },
            font_style(FontStyle {
                color: Some(StyleColor::Theme(5)),
                name: Some("Odd \"Name\" & <Co>".to_string()),
                ..Default::default()
            }),
            Style {
                font: Some(FontStyle {
                    color: Some(rgb("FFFF0000")),
                    ..Default::default()
                }),
                border: Some(BorderStyle {
                    bottom: border_side(BorderLineStyle::Thick, rgb("FFABCDEF")),
                    ..Default::default()
                }),
                ..solid_style("FF0000FF")
            },
            aligned_style(HorizontalAlign::CenterContinuous),
            solid_style("FF123456"),
            Style {
                border: Some(BorderStyle {
                    top: border_side(BorderLineStyle::Hair, rgb("FF654321")),
                    ..Default::default()
                }),
                ..Default::default()
            },
        ];
        let mut ids = vec![0];
        for style in styles {
            ids.push(add_style(&mut ss, &style).unwrap());
        }
        // Corrupt the last fill and the last border colors after the fact.
        let bad_fill = ids[11];
        let fill_id = ss.cell_xfs.xfs[bad_fill as usize].fill_id.unwrap() as usize;
        let pattern = ss.fills.fills[fill_id].pattern_fill.as_mut().unwrap();
        pattern.fg_color.as_mut().unwrap().rgb = Some("not-a-color".to_string());
        let bad_border = ids[12];
        let border_id = ss.cell_xfs.xfs[bad_border as usize].border_id.unwrap() as usize;
        ss.borders.borders[border_id]
            .top
            .as_mut()
            .unwrap()
            .color
            .as_mut()
            .unwrap()
            .rgb = Some("zz".to_string());
        (ss, ids)
    }

    fn random_style(rng: &mut TestRng, ids: &[u32], allow_bad: bool) -> Option<u32> {
        if rng.chance(55) {
            return None;
        }
        if rng.chance(10) {
            return Some(0);
        }
        let usable = if allow_bad && rng.chance(8) {
            ids.len()
        } else {
            ids.len() - 2
        };
        Some(ids[rng.below(usable as u64) as usize])
    }

    fn random_cell(rng: &mut TestRng, col: u32, row: u32, ids: &[u32], allow_bad: bool) -> Cell {
        let name = crate::utils::cell_ref::coordinates_to_cell_name(col, row).unwrap();
        let mut cell = Cell {
            r: name.as_str().try_into().unwrap(),
            col,
            s: random_style(rng, ids, allow_bad),
            ..Default::default()
        };
        match rng.below(9) {
            0 => cell.v = Some(rng.pick(&["1", "-2.5", "1e300", "0.1", "abc"]).to_string()),
            1 => {
                cell.t = CellTypeTag::SharedString;
                cell.v = Some(rng.below(5).to_string());
            }
            2 => {
                cell.t = CellTypeTag::Boolean;
                cell.v = Some(rng.pick(&["0", "1"]).to_string());
            }
            3 => {
                cell.t = CellTypeTag::Error;
                cell.v = Some("#DIV/0!".to_string());
            }
            4 => {
                cell.t = CellTypeTag::InlineString;
                cell.is = Some(Box::new(InlineString {
                    t: Some("inline <b> & co".to_string()),
                    ..Default::default()
                }));
            }
            5 => {
                cell.f = Some(Box::new(sheetkit_xml::worksheet::CellFormula {
                    value: Some("SUM(A1:B2)".to_string()),
                    ..Default::default()
                }));
                if rng.chance(50) {
                    cell.v = Some("42".to_string());
                }
            }
            6 => {}
            _ => cell.v = Some(rng.below(1000).to_string()),
        }
        cell
    }

    /// Random sheet near (`origin_col`, `origin_row`) with sparse rows,
    /// custom and fractional heights, row and column styles, hidden rows and
    /// columns, and merged ranges.
    fn random_sheet(
        rng: &mut TestRng,
        ids: &[u32],
        origin_col: u32,
        origin_row: u32,
        col_span: u32,
        row_span: u32,
    ) -> WorksheetXml {
        let allow_bad = rng.chance(40);
        let mut ws = WorksheetXml::default();
        for row in origin_row..origin_row + row_span {
            if !rng.chance(45) {
                continue;
            }
            let mut cells = Vec::new();
            for col in origin_col..origin_col + col_span {
                if rng.chance(35) {
                    cells.push(random_cell(rng, col, row, ids, allow_bad));
                }
            }
            ws.sheet_data.rows.push(Row {
                r: row,
                s: random_style(rng, ids, allow_bad),
                ht: if rng.chance(40) {
                    Some(rng.pick(&[15.0, 14.4, 30.25, 0.0, 9.75, 100.0, 12.3]))
                } else {
                    None
                },
                hidden: rng.chance(10).then_some(true),
                cells,
                ..Default::default()
            });
        }
        if rng.chance(70) {
            let mut cols = Vec::new();
            for _ in 0..rng.below(4) {
                let low = origin_col.saturating_sub(2).max(1);
                let min = (low + rng.below(u64::from(col_span) + 4) as u32).min(16_384);
                let max = (min + rng.below(4) as u32).min(16_384);
                let (min, max) = if rng.chance(10) {
                    (max, min)
                } else {
                    (min, max)
                };
                cols.push(Col {
                    min,
                    max,
                    width: rng
                        .chance(60)
                        .then(|| rng.pick(&[3.5, 20.0, 0.0, 8.43, 13.7])),
                    style: random_style(rng, ids, allow_bad),
                    hidden: rng.chance(10).then_some(true),
                    ..Default::default()
                });
            }
            ws.cols = Some(Cols { cols });
        }
        if rng.chance(30) {
            let start =
                crate::utils::cell_ref::coordinates_to_cell_name(origin_col, origin_row).unwrap();
            let end = crate::utils::cell_ref::coordinates_to_cell_name(
                (origin_col + 1).min(16_384),
                (origin_row + 1).min(1_048_576),
            )
            .unwrap();
            ws.merge_cells = Some(sheetkit_xml::worksheet::MergeCells {
                count: Some(1),
                merge_cells: vec![sheetkit_xml::worksheet::MergeCell {
                    reference: format!("{start}:{end}"),
                }],
                cached_coords: Vec::new(),
            });
        }
        ws
    }

    fn differential_sst() -> SharedStringTable {
        let mut sst = SharedStringTable::new();
        sst.add("plain");
        sst.add("a & b < c");
        sst.add("");
        sst.add("\u{d55c}\u{ae00}");
        sst
    }

    fn range_name(min_col: u32, min_row: u32, max_col: u32, max_row: u32) -> String {
        let start = crate::utils::cell_ref::coordinates_to_cell_name(min_col, min_row).unwrap();
        let end = crate::utils::cell_ref::coordinates_to_cell_name(max_col, max_row).unwrap();
        format!("{start}:{end}")
    }

    fn render_outcome(result: Result<String>) -> std::result::Result<String, String> {
        result.map_err(|error| format!("{error:?}"))
    }

    /// Render with the current and the reference renderer and require equal
    /// outcomes, including every error field. Returns the shared outcome.
    fn assert_same_render(
        ws: &WorksheetXml,
        sst: &SharedStringTable,
        ss: &StyleSheet,
        options: &RenderOptions,
        limits: TraversalLimits,
        svg_limit: u64,
    ) -> std::result::Result<String, String> {
        let theme = default_theme_colors();
        let current = render_outcome(render_to_svg_with_theme_and_limits(
            ws, sst, ss, &theme, options, limits, svg_limit,
        ));
        let expected = render_outcome(super::reference::render_to_svg_with_theme_and_limits(
            ws, sst, ss, &theme, options, limits, svg_limit,
        ));
        assert_eq!(current, expected, "range {:?}", options.range);
        current
    }

    #[test]
    fn sparse_renderer_matches_reference_on_generated_sheets() {
        let (ss, ids) = differential_stylesheet();
        let sst = differential_sst();
        let mut rng = TestRng(0x9E37_79B9_7F4A_7C15);
        let mut rendered = 0usize;
        let mut failed = 0usize;
        for case in 0..240u32 {
            let (origin_col, origin_row) = match case % 4 {
                0 => (1, 1),
                1 => (1 + rng.below(30) as u32, 1 + rng.below(60) as u32),
                2 => (16_384 - 7, 1_048_576 - 11),
                _ => (16_380, 1),
            };
            let col_span = (1 + rng.below(8) as u32).min(16_385 - origin_col);
            let row_span = (1 + rng.below(12) as u32).min(1_048_577 - origin_row);
            let ws = random_sheet(&mut rng, &ids, origin_col, origin_row, col_span, row_span);

            let data_max_col = origin_col + col_span - 1;
            let data_max_row = origin_row + row_span - 1;
            let pad = |rng: &mut TestRng| rng.below(6) as u32;
            let mut ranges = vec![
                None,
                Some(range_name(
                    origin_col,
                    origin_row,
                    data_max_col,
                    data_max_row,
                )),
            ];
            let (lead_col, lead_row) = (pad(&mut rng), pad(&mut rng));
            let (trail_col, trail_row) = (pad(&mut rng), pad(&mut rng));
            ranges.push(Some(range_name(
                origin_col.saturating_sub(lead_col).max(1),
                origin_row.saturating_sub(lead_row).max(1),
                (data_max_col + trail_col).min(16_384),
                (data_max_row + trail_row).min(1_048_576),
            )));
            // Reversed corners, and a range that holds no data at all.
            ranges.push(Some(range_name(
                data_max_col,
                data_max_row,
                origin_col,
                origin_row,
            )));
            ranges.push(Some(range_name(
                origin_col,
                (data_max_row + 1).min(1_048_576),
                data_max_col,
                (data_max_row + 4).min(1_048_576),
            )));
            if case % 4 == 2 {
                ranges.push(Some("XFA1048560:XFD1048576".to_string()));
            }

            for range in ranges {
                let options = RenderOptions {
                    sheet_name: "Sheet1".to_string(),
                    range,
                    show_gridlines: rng.chance(50),
                    show_headers: rng.chance(50),
                    scale: rng.pick(&[1.0, 1.5]),
                    ..RenderOptions::default()
                };
                let outcome = assert_same_render(
                    &ws,
                    &sst,
                    &ss,
                    &options,
                    TraversalLimits::default(),
                    MAX_SVG_OUTPUT_BYTES,
                );
                let Ok(svg) = outcome else {
                    failed += 1;
                    continue;
                };
                rendered += 1;
                // Output limit boundaries: exact, one byte short, and midway.
                let length = svg.len() as u64;
                for limit in [length, length - 1, length / 2] {
                    assert_same_render(&ws, &sst, &ss, &options, TraversalLimits::default(), limit)
                        .ok();
                }
            }
        }
        // Both successful renders and error paths must be exercised.
        assert!(rendered > 500, "rendered {rendered}");
        assert!(failed > 10, "failed {failed}");
    }

    #[test]
    fn sparse_renderer_matches_reference_on_long_styled_axes() {
        let (ss, ids) = differential_stylesheet();
        let sst = differential_sst();
        let mut rng = TestRng(0xD1B5_4A32_D192_ED03);
        // Column and row styles that draw over thousands of empty positions,
        // with fractional heights that defeat the exact gap shortcut.
        let mut ws = random_sheet(&mut rng, &ids, 3, 50, 6, 400);
        let invalid = [ids[11], ids[12]];
        for row in &mut ws.sheet_data.rows {
            let styles = row
                .cells
                .iter_mut()
                .map(|cell| &mut cell.s)
                .chain(std::iter::once(&mut row.s));
            for style in styles {
                if style.is_some_and(|id| invalid.contains(&id)) {
                    *style = Some(ids[8]);
                }
            }
        }
        ws.cols = Some(Cols {
            cols: vec![
                Col {
                    min: 2,
                    max: 2,
                    width: Some(5.0),
                    style: Some(ids[1]),
                    ..Default::default()
                },
                Col {
                    min: 7,
                    max: 9,
                    style: Some(ids[4]),
                    hidden: Some(true),
                    ..Default::default()
                },
            ],
        });
        ws.sheet_data.rows.push(Row {
            r: 2_000,
            s: Some(ids[9]),
            ht: Some(14.4),
            ..Default::default()
        });
        for (range, headers) in [
            ("A1:J3000", false),
            ("B40:L2100", true),
            ("A1990:BZ2010", false),
        ] {
            let options = RenderOptions {
                sheet_name: "Sheet1".to_string(),
                range: Some(range.to_string()),
                show_headers: headers,
                ..RenderOptions::default()
            };
            assert_same_render(
                &ws,
                &sst,
                &ss,
                &options,
                TraversalLimits::default(),
                MAX_SVG_OUTPUT_BYTES,
            )
            .unwrap();
        }
    }

    #[test]
    fn sparse_renderer_matches_reference_on_unsorted_and_duplicate_rows() {
        let (ss, ids) = differential_stylesheet();
        let sst = differential_sst();
        let mut rng = TestRng(0x2545_F491_4F6C_DD1D);
        for _ in 0..40 {
            let mut ws = random_sheet(&mut rng, &ids, 1, 1, 6, 12);
            if let Some(row) = ws
                .sheet_data
                .rows
                .iter_mut()
                .find(|row| !row.cells.is_empty())
            {
                let mut cell = row.cells[0].clone();
                cell.t = CellTypeTag::None;
                cell.v = Some("7".to_string());
                cell.s = Some(ids[1]);
                row.cells.insert(0, cell);
            }
            let duplicate = ws.sheet_data.rows.first().cloned();
            if let Some(mut duplicate) = duplicate {
                duplicate.ht = Some(33.0);
                duplicate.s = Some(ids[1]);
                ws.sheet_data.rows.push(duplicate);
            }
            ws.sheet_data.rows.reverse();
            for row in &mut ws.sheet_data.rows {
                row.cells.reverse();
            }
            for range in [None, Some("A1:H14".to_string())] {
                let options = RenderOptions {
                    sheet_name: "Sheet1".to_string(),
                    range,
                    ..RenderOptions::default()
                };
                assert_same_render(
                    &ws,
                    &sst,
                    &ss,
                    &options,
                    TraversalLimits::default(),
                    MAX_SVG_OUTPUT_BYTES,
                )
                .ok();
            }
        }
    }

    #[test]
    fn sparse_renderer_keeps_traversal_limit_boundaries() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut options = default_options("Sheet1");
        options.range = Some("A1:D5".to_string());
        let cases = [
            (5, 4, 20, ResourceDimension::CellCount, None),
            (5, 4, 19, ResourceDimension::CellCount, Some((19, 20))),
            (4, 4, 20, ResourceDimension::RowCount, Some((4, 5))),
            (5, 3, 20, ResourceDimension::ColumnCount, Some((3, 4))),
        ];
        for (rows, cols, cells, dimension, expected) in cases {
            let limits = TraversalLimits::new(rows, cols, cells, 1024 * 1024).unwrap();
            let outcome =
                assert_same_render(&ws, &sst, &ss, &options, limits, MAX_SVG_OUTPUT_BYTES);
            let Some((limit, observed)) = expected else {
                outcome.unwrap();
                continue;
            };
            assert!(outcome.is_err());
            let error = render_to_svg_with_limits(&ws, &sst, &ss, &options, limits).unwrap_err();
            let metadata = error.resource_metadata().unwrap();
            assert_eq!(metadata.operation(), ResourceOperation::Render);
            assert_eq!(metadata.category(), ResourceCategory::Traversal);
            assert_eq!(metadata.dimension(), dimension);
            assert_eq!((metadata.limit(), metadata.observed()), (limit, observed));
            assert_eq!(metadata.stage(), Some(ResourceStage::Render));
        }
    }

    #[test]
    fn untrusted_full_sheet_range_keeps_its_traversal_error() {
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut options = default_options("Sheet1");
        options.range = Some("A1:XFD1048576".to_string());
        let limits = TraversalLimits::for_trust(crate::trust::Trust::Untrusted);
        assert!(
            assert_same_render(&ws, &sst, &ss, &options, limits, MAX_SVG_OUTPUT_BYTES).is_err()
        );
        let error = render_to_svg(&ws, &sst, &ss, &options).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.category(), ResourceCategory::Traversal);
        assert_eq!(metadata.dimension(), ResourceDimension::CellCount);
        assert_eq!(metadata.limit(), 10_000_000);
        assert_eq!(metadata.observed(), 16_384 * 1_048_576);
        assert_eq!(metadata.stage(), Some(ResourceStage::Render));
    }

    #[test]
    fn trusted_full_sheet_headers_hit_the_untrusted_svg_limit_identically() {
        // Row headers alone exceed 64 MiB, so the reference stops in the
        // header pass before any per-cell work.
        let (ws, sst) = simple_ws_and_sst();
        let ss = StyleSheet::default();
        let mut options = default_options("Sheet1");
        options.range = Some("A1:XFD1048576".to_string());
        let limits = TraversalLimits::for_trust(crate::trust::Trust::Trusted);
        let outcome = assert_same_render(&ws, &sst, &ss, &options, limits, MAX_SVG_OUTPUT_BYTES);
        assert!(outcome.is_err());
        let theme = default_theme_colors();
        let error = render_to_svg_with_theme_and_limits(
            &ws,
            &sst,
            &ss,
            &theme,
            &options,
            limits,
            MAX_SVG_OUTPUT_BYTES,
        )
        .unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.category(), ResourceCategory::Output);
        assert_eq!(metadata.dimension(), ResourceDimension::OutputBytes);
        assert_eq!(metadata.limit(), MAX_SVG_OUTPUT_BYTES);
        assert_eq!(metadata.stage(), Some(ResourceStage::Render));
    }

    #[test]
    fn default_row_advance_matches_sequential_addition() {
        let starts = [
            0.0,
            -0.0,
            20.0,
            40.0,
            20.0 + 4.0 / 3.0 * 14.4,
            0.1,
            1.0 / 3.0,
            200.0 / 3.0,
            1e-300,
            123_456.75,
            4_503_599_627_370_496.0,
            9_007_199_254_740_000.0,
            9_007_199_254_740_993.0,
            1e17,
            -5.0,
            f64::NAN,
            f64::INFINITY,
            f64::MAX,
        ];
        for start in starts {
            for count in [0u64, 1, 2, 3, 7, 1000, 65_537, 1 << 20] {
                let mut expected = start;
                for _ in 0..count {
                    expected += DEFAULT_ROW_HEIGHT_PX;
                }
                let actual = advance_default_rows(start, count);
                assert_eq!(
                    actual.to_bits(),
                    expected.to_bits(),
                    "start {start} count {count}"
                );
            }
        }
        // The shortcut applies to the usual integer pixel positions.
        assert_eq!(exact_default_advance(40.0, 1 << 20), Some(20_971_560.0));
        assert_eq!(exact_default_advance(17.0, 3), Some(77.0));
        assert_eq!(exact_default_advance(1.0 / 3.0, 2), None);
    }
}
