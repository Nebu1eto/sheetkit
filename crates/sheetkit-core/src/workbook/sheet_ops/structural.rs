use super::*;
use crate::cell_ref_shift::StructuralShift;

fn validate_anchor_shift<F>(col: u32, row: u32, shift_cell: F) -> Result<()>
where
    F: Fn(u32, u32) -> (u32, u32),
{
    let col = col.checked_add(1).ok_or(Error::InvalidColumnNumber(col))?;
    let row = row.checked_add(1).ok_or(Error::InvalidRowNumber(row))?;
    let (col, row) = shift_cell(col, row);
    if !(1..=crate::utils::constants::MAX_COLUMNS).contains(&col) {
        return Err(Error::InvalidColumnNumber(col));
    }
    if !(1..=crate::utils::constants::MAX_ROWS).contains(&row) {
        return Err(Error::InvalidRowNumber(row));
    }
    Ok(())
}

/// Shift formula references owned by `owner_sheet_idx` for a structural edit
/// of `target_sheet_idx`. Removed cells become `#REF!` and ranges shrink.
fn shift_references_for_owner(
    text: &str,
    owner_sheet_idx: usize,
    target_sheet_idx: usize,
    target_sheet_name_lowercase: &str,
    edit: StructuralShift,
) -> Result<String> {
    crate::cell_ref_shift::shift_references_structural(
        text,
        owner_sheet_idx == target_sheet_idx,
        |sheet_name| crate::sheet::sheet_names_equal(sheet_name, target_sheet_name_lowercase),
        edit,
    )
}

/// Shift positional references (selections, panes, hyperlink targets) that
/// must keep pointing at a surviving cell after a structural edit.
fn shift_point_references_for_owner(
    text: &str,
    owner_sheet_idx: usize,
    target_sheet_idx: usize,
    target_sheet_name_lowercase: &str,
    edit: StructuralShift,
) -> Result<String> {
    crate::cell_ref_shift::shift_cell_references_with_abs_and_scope(
        text,
        owner_sheet_idx == target_sheet_idx,
        |sheet_name| crate::sheet::sheet_names_equal(sheet_name, target_sheet_name_lowercase),
        |col, row, _, _| edit.shift_point(col, row),
    )
}

fn shift_duplicated_row_formula(
    formula: &str,
    target_sheet_name_lowercase: &str,
    target_row: u32,
) -> Result<String> {
    crate::cell_ref_shift::shift_duplicated_row_references(
        formula,
        |sheet_name| crate::sheet::sheet_names_equal(sheet_name, target_sheet_name_lowercase),
        target_row,
    )
}

/// The owner sheet of `chart_path` in an owner map, or the error that
/// rejects a structural edit when the chart has none.
fn chart_owner(owners: &HashMap<String, usize>, chart_path: &str) -> Result<usize> {
    owners.get(chart_path).copied().ok_or_else(|| {
        Error::InvalidArgument(format!(
            "cannot structurally edit a workbook with an unresolved chart owner '{chart_path}'"
        ))
    })
}

/// Shift a single-cell anchor such as a comment reference. Returns `None`
/// when the cell was removed; unparseable references are kept unchanged.
fn shift_cell_anchor(reference: &str, edit: StructuralShift) -> Result<Option<String>> {
    let Ok((col, row)) = crate::utils::cell_ref::cell_name_to_coordinates(reference) else {
        return Ok(Some(reference.to_string()));
    };
    match edit.shift_cell(col, row) {
        None => Ok(None),
        Some((col, row)) => crate::utils::cell_ref::coordinates_to_cell_name(col, row).map(Some),
    }
}

/// Formula state detached from a duplicated row while references shift.
#[derive(Debug, Default)]
struct DuplicatedFormula {
    text: Option<String>,
    array_ref: Option<String>,
}

fn offset_coordinate(value: u32, delta: i64) -> u32 {
    u32::try_from(i64::from(value) + delta).unwrap_or(0)
}

/// Map each shared-formula index to the reference and text of its master,
/// the first cell in sheet order that carries formula text for that index.
fn shared_formula_masters(ws: &WorksheetXml) -> HashMap<u32, (&str, &str)> {
    let mut masters = HashMap::new();
    for cell in ws.sheet_data.rows.iter().flat_map(|row| row.cells.iter()) {
        let Some(formula) = cell.f.as_ref() else {
            continue;
        };
        if let (Some("shared"), Some(si), Some(text)) =
            (formula.t.as_deref(), formula.si, formula.value.as_deref())
        {
            masters.entry(si).or_insert((cell.r.as_str(), text));
        }
    }
    masters
}

/// Expand a shared-formula child at `cell_ref` from its master formula.
fn expand_shared_formula(master: Option<(&str, &str)>, cell_ref: &str) -> Result<Option<String>> {
    let Some((master_ref, master_text)) = master else {
        return Ok(None);
    };
    let (master_col, master_row) = crate::utils::cell_ref::cell_name_to_coordinates(master_ref)?;
    let (col, row) = crate::utils::cell_ref::cell_name_to_coordinates(cell_ref)?;
    let col_delta = i64::from(col) - i64::from(master_col);
    let row_delta = i64::from(row) - i64::from(master_row);
    crate::cell_ref_shift::shift_cell_references_with_abs_and_scope(
        master_text,
        true,
        |_| true,
        |col, row, abs_col, abs_row| {
            (
                if abs_col {
                    col
                } else {
                    offset_coordinate(col, col_delta)
                },
                if abs_row {
                    row
                } else {
                    offset_coordinate(row, row_delta)
                },
            )
        },
    )
    .map(Some)
}

/// Resolve the formula text of every cell in `row`, expanding shared-formula
/// children from their master. Cells without a resolvable formula yield `None`.
fn duplicated_row_formula_sources(ws: &WorksheetXml, row: u32) -> Result<Vec<Option<String>>> {
    let Some(source) = ws
        .sheet_data
        .rows
        .iter()
        .find(|candidate| candidate.r == row)
    else {
        return Ok(Vec::new());
    };
    let mut texts = Vec::with_capacity(source.cells.len());
    let mut masters = None;
    for cell in &source.cells {
        let Some(formula) = &cell.f else {
            texts.push(None);
            continue;
        };
        if let Some(text) = &formula.value {
            texts.push(Some(text.clone()));
            continue;
        }
        texts.push(match (formula.t.as_deref(), formula.si) {
            (Some("shared"), Some(si)) => {
                let masters = masters.get_or_insert_with(|| shared_formula_masters(ws));
                expand_shared_formula(masters.get(&si).copied(), cell.r.as_str())?
            }
            _ => None,
        });
    }
    Ok(texts)
}

/// Shift page breaks on the edited axis. A break is attached to the row or
/// column that follows it and is dropped when that row or column is removed.
fn shift_page_breaks(
    breaks: &mut Option<sheetkit_xml::worksheet::RowBreaks>,
    edit: StructuralShift,
    max_index: u32,
) {
    let Some(container) = breaks.as_mut() else {
        return;
    };
    container.brk.retain_mut(|brk| {
        let Some(following) = brk.id.checked_add(1) else {
            return true;
        };
        match edit.shift_index(following) {
            Some(shifted) if shifted <= max_index => {
                brk.id = shifted - 1;
                true
            }
            Some(_) | None => false,
        }
    });
    if container.brk.is_empty() {
        *breaks = None;
        return;
    }
    let total = container.brk.len() as u32;
    let manual = container
        .brk
        .iter()
        .filter(|brk| brk.man == Some(true))
        .count() as u32;
    if container.count.is_some() {
        container.count = Some(total);
    }
    if container.manual_break_count.is_some() {
        container.manual_break_count = Some(manual);
    }
}

/// Compute a table definition after a structural edit of its owner sheet.
///
/// Removing a column inside the table drops the matching table column.
/// Removing the header row, the totals row, every data row, or the whole
/// table is rejected because the table part cannot be kept consistent.
fn shift_table_definition(
    table: &sheetkit_xml::table::TableXml,
    edit: StructuralShift,
) -> Result<sheetkit_xml::table::TableXml> {
    let mut shifted = table.clone();
    let reject = |reason: &str| {
        Error::InvalidArgument(format!(
            "cannot structurally edit table '{}': {reason}",
            table.name
        ))
    };
    let reference = crate::cell_ref_shift::shift_sqref_structural(&table.reference, edit)?
        .ok_or_else(|| reject("the edit removes the whole table"))?;
    if edit.is_removal() {
        let (start, end) = table
            .reference
            .split_once(':')
            .unwrap_or((&table.reference, &table.reference));
        let (first_col, first_row) = crate::utils::cell_ref::cell_name_to_coordinates(start)?;
        let (last_col, last_row) = crate::utils::cell_ref::cell_name_to_coordinates(end)?;
        if edit.is_row_axis() {
            let header_rows = table.header_row_count.unwrap_or(1);
            let totals_rows = table.totals_row_count.unwrap_or(0);
            if header_rows > 0 && edit.shift_index(first_row).is_none() {
                return Err(reject("the edit removes the header row"));
            }
            if totals_rows > 0 && edit.shift_index(last_row).is_none() {
                return Err(reject("the edit removes the totals row"));
            }
            let (new_start, new_end) = reference
                .split_once(':')
                .unwrap_or((&reference, &reference));
            let (_, new_first_row) = crate::utils::cell_ref::cell_name_to_coordinates(new_start)?;
            let (_, new_last_row) = crate::utils::cell_ref::cell_name_to_coordinates(new_end)?;
            let required = header_rows.saturating_add(totals_rows).saturating_add(1);
            if new_last_row.saturating_sub(new_first_row).saturating_add(1) < required {
                return Err(reject("the edit removes every data row"));
            }
        } else {
            for col in (first_col.min(last_col)..=first_col.max(last_col)).rev() {
                if edit.shift_index(col).is_none() {
                    let index = (col - first_col.min(last_col)) as usize;
                    if index < shifted.table_columns.columns.len() {
                        shifted.table_columns.columns.remove(index);
                    }
                }
            }
            if shifted.table_columns.columns.is_empty() {
                return Err(reject("the edit removes every table column"));
            }
            shifted.table_columns.count = shifted.table_columns.columns.len() as u32;
        }
    }
    shifted.reference = reference;
    if let Some(auto_filter) = &table.auto_filter {
        match crate::cell_ref_shift::shift_sqref_structural(&auto_filter.reference, edit)? {
            Some(reference) => {
                if let Some(shifted_filter) = &mut shifted.auto_filter {
                    shifted_filter.reference = reference;
                }
            }
            None => shifted.auto_filter = None,
        }
    }
    Ok(shifted)
}

fn replace_raw_text_once(raw: &[u8], old: &str, new: &str, path: &str) -> Result<Vec<u8>> {
    let raw =
        std::str::from_utf8(raw).map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
    let count = raw.matches(old).count();
    if count != 1 {
        return Err(Error::InvalidArgument(format!(
            "cannot safely patch retained raw XML for '{path}'"
        )));
    }
    Ok(raw.replacen(old, new, 1).into_bytes())
}

fn replace_raw_element_texts(
    raw: &[u8],
    replacements: impl IntoIterator<Item = (String, String, String)>,
    path: &str,
) -> Result<Vec<u8>> {
    let raw =
        std::str::from_utf8(raw).map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
    let replacements: std::collections::BTreeSet<_> = replacements.into_iter().collect();
    let mut patched = raw.to_string();
    let mut tokens = Vec::new();
    for (index, (tag, old, new)) in replacements.into_iter().enumerate() {
        if old == new {
            continue;
        }
        let old = quick_xml::escape::escape(&old);
        let needle = format!("<{tag}>{old}</{tag}>");
        let token = format!("__sheetkit_element_{index}__");
        if !patched.contains(&needle) || patched.contains(&token) {
            return Err(Error::InvalidArgument(format!(
                "cannot safely patch retained raw XML for '{path}'"
            )));
        }
        patched = patched.replace(&needle, &format!("<{tag}>{token}</{tag}>"));
        tokens.push((tag, token, new));
    }
    for (tag, token, new) in tokens {
        let new = quick_xml::escape::escape(&new);
        patched = patched.replace(
            &format!("<{tag}>{token}</{tag}>"),
            &format!("<{tag}>{new}</{tag}>"),
        );
    }
    Ok(patched.into_bytes())
}

fn patch_raw_drawing_coordinates<F>(
    raw: &[u8],
    drawing: &WsDr,
    shift_cell: F,
    path: &str,
) -> Result<Vec<u8>>
where
    F: Fn(u32, u32) -> (u32, u32) + Copy,
{
    let raw =
        std::str::from_utf8(raw).map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
    let mut values = std::collections::BTreeMap::new();
    for anchor in &drawing.one_cell_anchors {
        values.insert(
            ("col", anchor.from.col),
            shift_cell(anchor.from.col + 1, anchor.from.row + 1).0 - 1,
        );
        values.insert(
            ("row", anchor.from.row),
            shift_cell(anchor.from.col + 1, anchor.from.row + 1).1 - 1,
        );
    }
    for anchor in &drawing.two_cell_anchors {
        for marker in [&anchor.from, &anchor.to] {
            let (col, row) = shift_cell(marker.col + 1, marker.row + 1);
            values.insert(("col", marker.col), col - 1);
            values.insert(("row", marker.row), row - 1);
        }
    }
    // DrawingML markers use distinct col/row elements. Patch through temporary
    // tokens so a 0->1 shift cannot be shifted a second time as 1->2.
    let mut patched = raw.to_string();
    for ((tag, old), new) in &values {
        if old == new {
            continue;
        }
        let needle = format!("<xdr:{tag}>{old}</xdr:{tag}>");
        if !patched.contains(&needle) {
            return Err(Error::InvalidArgument(format!(
                "cannot safely patch retained raw XML for '{path}'"
            )));
        }
        patched = patched.replace(
            &needle,
            &format!("<xdr:{tag}>__sheetkit_{tag}_{old}__</xdr:{tag}>"),
        );
    }
    for ((tag, old), new) in values {
        if old != new {
            patched = patched.replace(
                &format!("<xdr:{tag}>__sheetkit_{tag}_{old}__</xdr:{tag}>"),
                &format!("<xdr:{tag}>{new}</xdr:{tag}>"),
            );
        }
    }
    Ok(patched.into_bytes())
}

fn visit_series_references<F>(
    series: &mut sheetkit_xml::chart::Series,
    visitor: &mut F,
) -> Result<()>
where
    F: FnMut(&mut String) -> Result<()>,
{
    if let Some(text) = &mut series.tx {
        if let Some(reference) = &mut text.str_ref {
            visitor(&mut reference.f)?;
        }
    }
    if let Some(category) = &mut series.cat {
        if let Some(reference) = &mut category.str_ref {
            visitor(&mut reference.f)?;
        }
        if let Some(reference) = &mut category.num_ref {
            visitor(&mut reference.f)?;
        }
    }
    if let Some(value) = &mut series.val {
        if let Some(reference) = &mut value.num_ref {
            visitor(&mut reference.f)?;
        }
    }
    Ok(())
}

fn visit_scatter_references<F>(
    series: &mut sheetkit_xml::chart::ScatterSeries,
    visitor: &mut F,
) -> Result<()>
where
    F: FnMut(&mut String) -> Result<()>,
{
    if let Some(text) = &mut series.tx {
        if let Some(reference) = &mut text.str_ref {
            visitor(&mut reference.f)?;
        }
    }
    if let Some(category) = &mut series.x_val {
        if let Some(reference) = &mut category.str_ref {
            visitor(&mut reference.f)?;
        }
        if let Some(reference) = &mut category.num_ref {
            visitor(&mut reference.f)?;
        }
    }
    if let Some(value) = &mut series.y_val {
        if let Some(reference) = &mut value.num_ref {
            visitor(&mut reference.f)?;
        }
    }
    Ok(())
}

fn visit_bubble_references<F>(
    series: &mut sheetkit_xml::chart::BubbleSeries,
    visitor: &mut F,
) -> Result<()>
where
    F: FnMut(&mut String) -> Result<()>,
{
    if let Some(text) = &mut series.tx {
        if let Some(reference) = &mut text.str_ref {
            visitor(&mut reference.f)?;
        }
    }
    if let Some(category) = &mut series.x_val {
        if let Some(reference) = &mut category.str_ref {
            visitor(&mut reference.f)?;
        }
        if let Some(reference) = &mut category.num_ref {
            visitor(&mut reference.f)?;
        }
    }
    for value in [&mut series.y_val, &mut series.bubble_size]
        .into_iter()
        .flatten()
    {
        if let Some(reference) = &mut value.num_ref {
            visitor(&mut reference.f)?;
        }
    }
    Ok(())
}

fn visit_chart_references<F>(chart: &mut ChartSpace, mut visitor: F) -> Result<()>
where
    F: FnMut(&mut String) -> Result<()>,
{
    macro_rules! visit_series_chart {
        ($chart:expr) => {
            if let Some(chart) = &mut $chart {
                for series in &mut chart.series {
                    visit_series_references(series, &mut visitor)?;
                }
            }
        };
    }
    let plot_area = &mut chart.chart.plot_area;
    visit_series_chart!(plot_area.bar_chart);
    visit_series_chart!(plot_area.bar_3d_chart);
    visit_series_chart!(plot_area.line_chart);
    visit_series_chart!(plot_area.line_3d_chart);
    visit_series_chart!(plot_area.pie_chart);
    visit_series_chart!(plot_area.pie_3d_chart);
    visit_series_chart!(plot_area.doughnut_chart);
    visit_series_chart!(plot_area.area_chart);
    visit_series_chart!(plot_area.area_3d_chart);
    visit_series_chart!(plot_area.radar_chart);
    visit_series_chart!(plot_area.stock_chart);
    visit_series_chart!(plot_area.surface_chart);
    visit_series_chart!(plot_area.surface_3d_chart);
    visit_series_chart!(plot_area.of_pie_chart);
    if let Some(chart) = &mut plot_area.scatter_chart {
        for series in &mut chart.series {
            visit_scatter_references(series, &mut visitor)?;
        }
    }
    if let Some(chart) = &mut plot_area.bubble_chart {
        for series in &mut chart.series {
            visit_bubble_references(series, &mut visitor)?;
        }
    }
    Ok(())
}

impl Workbook {
    /// Insert `count` empty rows starting at `start_row` in the named sheet.
    pub fn insert_rows(&mut self, sheet: &str, start_row: u32, count: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        if count == 0 {
            return Ok(());
        }
        self.preflight_structural_target(sheet_idx, |ws| {
            crate::row::insert_rows(ws, start_row, count)
        })?;
        let edit = StructuralShift::InsertRows {
            start: start_row,
            count,
        };
        let raw_chart_patches = self.prepare_reference_shift(sheet_idx, edit)?;
        {
            let ws = self.worksheet_mut_by_index(sheet_idx)?;
            crate::row::insert_rows(ws, start_row, count)?;
        }
        self.apply_reference_shift_for_sheet(sheet_idx, edit, raw_chart_patches)
    }

    /// Remove a single row from the named sheet, shifting rows below it up.
    ///
    /// Formula references to the removed row become `#REF!`, ranges that end
    /// or start in it shrink, and sqref-based entries (merges, validations,
    /// conditional formats, hyperlinks, comments, page breaks) that lie only in
    /// the removed row are dropped.
    pub fn remove_row(&mut self, sheet: &str, row: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        self.preflight_structural_target(sheet_idx, |ws| crate::row::remove_row(ws, row))?;
        let edit = StructuralShift::RemoveRows {
            start: row,
            count: 1,
        };
        let raw_chart_patches = self.prepare_reference_shift(sheet_idx, edit)?;
        {
            let ws = self.worksheet_mut_by_index(sheet_idx)?;
            crate::row::remove_row(ws, row)?;
        }
        self.apply_reference_shift_for_sheet(sheet_idx, edit, raw_chart_patches)
    }

    /// Duplicate a row, inserting the copy directly below.
    pub fn duplicate_row(&mut self, sheet: &str, row: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let target_row = row.checked_add(1).ok_or(Error::InvalidRowNumber(row))?;
        self.preflight_structural_target(sheet_idx, |ws| crate::row::duplicate_row(ws, row))?;
        self.preflight_duplicate_formula_copy(sheet_idx, row)?;
        let edit = StructuralShift::InsertRows {
            start: target_row,
            count: 1,
        };
        let raw_chart_patches = self.prepare_reference_shift(sheet_idx, edit)?;
        {
            let ws = self.worksheet_mut_by_index(sheet_idx)?;
            crate::row::duplicate_row(ws, row)?;
        }
        let duplicated_formulas = self.take_duplicated_row_formulas(sheet_idx, target_row)?;
        self.apply_reference_shift_for_sheet(sheet_idx, edit, raw_chart_patches)?;
        self.restore_duplicated_row_formulas(sheet_idx, target_row, duplicated_formulas)
    }

    /// Insert `count` columns starting at `col` in the named sheet.
    pub fn insert_cols(&mut self, sheet: &str, col: &str, count: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let start_col = column_name_to_number(col)?;
        if count == 0 {
            return Ok(());
        }
        self.preflight_structural_target(sheet_idx, |ws| crate::col::insert_cols(ws, col, count))?;
        let edit = StructuralShift::InsertCols {
            start: start_col,
            count,
        };
        let raw_chart_patches = self.prepare_reference_shift(sheet_idx, edit)?;
        {
            let ws = self.worksheet_mut_by_index(sheet_idx)?;
            crate::col::insert_cols(ws, col, count)?;
        }
        self.apply_reference_shift_for_sheet(sheet_idx, edit, raw_chart_patches)
    }

    /// Remove a single column from the named sheet.
    ///
    /// References are updated like [`Workbook::remove_row`] on the column axis.
    pub fn remove_col(&mut self, sheet: &str, col: &str) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let col_num = column_name_to_number(col)?;
        self.preflight_structural_target(sheet_idx, |ws| crate::col::remove_col(ws, col))?;
        let edit = StructuralShift::RemoveCols {
            start: col_num,
            count: 1,
        };
        let raw_chart_patches = self.prepare_reference_shift(sheet_idx, edit)?;
        {
            let ws = self.worksheet_mut_by_index(sheet_idx)?;
            crate::col::remove_col(ws, col)?;
        }
        self.apply_reference_shift_for_sheet(sheet_idx, edit, raw_chart_patches)
    }

    /// Prepare every reference-bearing worksheet part before a structural edit.
    ///
    /// A row-limited or streamed workbook cannot safely update references
    /// outside the materialized window, so reject it before any mutation.
    /// Returns the rewritten bytes of the raw chart parts whose series
    /// formulas the edit changes, for `apply_reference_shift_for_sheet`.
    fn prepare_reference_shift(
        &mut self,
        target_sheet_idx: usize,
        edit: StructuralShift,
    ) -> Result<Vec<(String, Vec<u8>)>> {
        if self.sheet_rows_limit.is_some() {
            return Err(Error::InvalidArgument(
                "cannot structurally edit a workbook opened with sheet_rows".into(),
            ));
        }
        if !self.streamed_sheets.is_empty() {
            return Err(Error::InvalidArgument(
                "cannot structurally edit a workbook containing streamed sheets".into(),
            ));
        }
        self.ensure_drawing_relationships_hydratable(target_sheet_idx)?;
        for sheet_idx in 0..self.worksheets.len() {
            self.hydrate_sparklines_for_sheet(sheet_idx);
        }

        // Validate deferred XML without consuming passthrough bytes. A failed
        // edit must not turn an untouched lazy workbook into a dirty one.
        self.validate_deferred_drawing_and_chart_parts(target_sheet_idx, edit)?;
        self.validate_reference_shift(target_sheet_idx, edit)?;
        self.validate_deferred_comment_parts(target_sheet_idx)?;
        for idx in 0..self.worksheets.len() {
            self.ensure_hydrated(idx)?;
        }
        self.hydrate_drawings();
        self.hydrate_tables()?;
        self.validate_typed_chart_ownership()?;
        self.validate_retained_raw_graph_patches(target_sheet_idx, edit)?;
        let raw_chart_patches = self.shift_raw_chart_references(target_sheet_idx, edit)?;
        self.validate_comment_shift(target_sheet_idx, edit)?;
        self.hydrate_comments_for_structural_edit(target_sheet_idx)?;
        self.hydrate_threaded_comments()?;
        Ok(raw_chart_patches)
    }

    /// Shift the series formulas of every chart part kept as raw XML for a
    /// structural edit of `target_sheet_idx`, without mutating the workbook.
    /// Returns the patched bytes of the parts with a changed formula; parts
    /// that no formula change touches are not listed.
    fn shift_raw_chart_references(
        &self,
        target_sheet_idx: usize,
        edit: StructuralShift,
    ) -> Result<Vec<(String, Vec<u8>)>> {
        if self.raw_charts.is_empty() {
            return Ok(Vec::new());
        }
        let typed_paths: HashSet<&str> =
            self.charts.iter().map(|(path, _)| path.as_str()).collect();
        let owners = self.chart_owners();
        let target_sheet_name_lowercase = self.worksheets[target_sheet_idx].0.to_lowercase();
        let mut patches = Vec::new();
        for (path, data) in &self.raw_charts {
            // Save writes the typed chart for a path that has both.
            if typed_paths.contains(path.as_str()) {
                continue;
            }
            let owner_sheet_idx = chart_owner(&owners, path)?;
            let raw = self.clean_raw_graph_part(path).unwrap_or(data);
            let patched = super::raw_chart::rewrite_raw_chart_formulas(path, raw, |formula| {
                shift_references_for_owner(
                    formula,
                    owner_sheet_idx,
                    target_sheet_idx,
                    &target_sheet_name_lowercase,
                    edit,
                )
            })?;
            if let Some(patched) = patched {
                patches.push((path.clone(), patched));
            }
        }
        Ok(patches)
    }

    /// Resolve the deferred comment, VML, and threaded-comment part paths
    /// owned by a sheet.
    fn owned_comment_part_paths(
        &self,
        sheet_idx: usize,
    ) -> (Vec<String>, Vec<String>, Vec<String>) {
        let sheet_path = self.sheet_part_path(sheet_idx);
        let targets = |kind: &str| -> Vec<String> {
            self.worksheet_rels
                .get(&sheet_idx)
                .into_iter()
                .flat_map(|rels| rels.relationships.iter())
                .filter(|rel| rel.rel_type == kind)
                .map(|rel| resolve_relationship_target(&sheet_path, &rel.target))
                .collect()
        };
        (
            targets(rel_types::COMMENTS),
            targets(rel_types::VML_DRAWING),
            targets(sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT),
        )
    }

    /// Reject a structural edit when a deferred comment part of the target
    /// sheet cannot be parsed, so its anchors cannot silently go stale.
    fn validate_deferred_comment_parts(&self, sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let (comments, _, threaded) = self.owned_comment_part_paths(sheet_idx);
        for path in &comments {
            if let Some(bytes) = self.deferred_parts.get_path(AuxCategory::Comments, path) {
                crate::workbook::aux::parse_aux_xml::<Comments>(path, bytes)?;
            }
        }
        for path in &threaded {
            if let Some(bytes) = self
                .deferred_parts
                .get_path(AuxCategory::ThreadedComments, path)
            {
                crate::workbook::aux::parse_aux_xml::<
                    sheetkit_xml::threaded_comment::ThreadedComments,
                >(path, bytes)?;
            }
        }
        Ok(())
    }

    /// Move the target sheet's deferred comments and VML into memory so the
    /// structural edit can shift their anchors.
    fn hydrate_comments_for_structural_edit(&mut self, sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let (comments, vml, _) = self.owned_comment_part_paths(sheet_idx);
        let mut hydrated = false;
        for path in comments {
            if let Some(bytes) = self
                .deferred_parts
                .remove_path(AuxCategory::Comments, &path)
            {
                let parsed: Comments = crate::workbook::aux::parse_aux_xml(&path, &bytes)?;
                if self.sheet_comments[sheet_idx].is_none() {
                    self.sheet_comments[sheet_idx] = Some(parsed);
                }
                hydrated = true;
            }
        }
        for path in vml {
            if let Some(bytes) = self.deferred_parts.remove_path(AuxCategory::Vml, &path) {
                if self.sheet_vml[sheet_idx].is_none() {
                    self.sheet_vml[sheet_idx] = Some(bytes);
                }
                hydrated = true;
            }
        }
        if hydrated {
            self.deferred_parts.mark_dirty(AuxCategory::Comments);
            self.deferred_parts.mark_dirty(AuxCategory::Vml);
        }
        Ok(())
    }

    /// Reject edits that would push a comment anchor off the grid.
    fn validate_comment_shift(&self, sheet_idx: usize, edit: StructuralShift) -> Result<()> {
        use crate::workbook::aux::AuxCategory;

        let mut anchors: Vec<String> = Vec::new();
        if let Some(comments) = self.sheet_comments.get(sheet_idx).and_then(Option::as_ref) {
            anchors.extend(
                comments
                    .comment_list
                    .comments
                    .iter()
                    .map(|c| c.r#ref.clone()),
            );
        }
        if let Some(threaded) = self
            .sheet_threaded_comments
            .get(sheet_idx)
            .and_then(Option::as_ref)
        {
            anchors.extend(threaded.comments.iter().map(|c| c.cell_ref.clone()));
        }
        let (comments, _, threaded) = self.owned_comment_part_paths(sheet_idx);
        for path in &comments {
            if let Some(bytes) = self.deferred_parts.get_path(AuxCategory::Comments, path) {
                if let Ok(parsed) =
                    super::io::xml_from_str::<Comments>(&String::from_utf8_lossy(bytes))
                {
                    anchors.extend(parsed.comment_list.comments.into_iter().map(|c| c.r#ref));
                }
            }
        }
        for path in &threaded {
            if let Some(bytes) = self
                .deferred_parts
                .get_path(AuxCategory::ThreadedComments, path)
            {
                if let Ok(parsed) = super::io::xml_from_str::<
                    sheetkit_xml::threaded_comment::ThreadedComments,
                >(&String::from_utf8_lossy(bytes))
                {
                    anchors.extend(parsed.comments.into_iter().map(|c| c.cell_ref));
                }
            }
        }
        for anchor in anchors {
            shift_cell_anchor(&anchor, edit)?;
        }
        Ok(())
    }

    fn validate_retained_raw_graph_patches(
        &self,
        target_sheet_idx: usize,
        edit: StructuralShift,
    ) -> Result<()> {
        let target_sheet_name_lowercase = self.worksheets[target_sheet_idx].0.to_lowercase();
        let owners = self.chart_owners();
        for (path, chart) in &self.charts {
            let Some(raw) = self.raw_graph_parts.get(path) else {
                continue;
            };
            let owner = chart_owner(&owners, path)?;
            let mut shifted = chart.clone();
            let mut replacements = Vec::new();
            visit_chart_references(&mut shifted, |formula| {
                let next = shift_references_for_owner(
                    formula,
                    owner,
                    target_sheet_idx,
                    &target_sheet_name_lowercase,
                    edit,
                )?;
                if next != *formula {
                    replacements.push((formula.clone(), next.clone()));
                    *formula = next;
                }
                Ok(())
            })?;
            let mut patched = raw.clone();
            for (old, new) in replacements {
                patched = replace_raw_text_once(&patched, &old, &new, path)?;
            }
        }
        if let Some(&drawing_idx) = self.worksheet_drawings.get(&target_sheet_idx) {
            if let Some((path, drawing)) = self.drawings.get(drawing_idx) {
                if let Some(raw) = self.raw_graph_parts.get(path) {
                    patch_raw_drawing_coordinates(
                        raw,
                        drawing,
                        |col, row| edit.shift_point(col, row),
                        path,
                    )?;
                }
            }
        }
        for (owner_sheet_idx, sparklines) in self.sheet_sparklines.iter().enumerate() {
            let Some(raw) = self
                .raw_sheet_xml
                .get(owner_sheet_idx)
                .and_then(Option::as_deref)
                .or_else(|| {
                    self.raw_sheet_extensions
                        .get(owner_sheet_idx)
                        .and_then(Option::as_deref)
                })
            else {
                continue;
            };
            let mut replacements = Vec::new();
            for sparkline in sparklines {
                let data_range = shift_references_for_owner(
                    &sparkline.data_range,
                    owner_sheet_idx,
                    target_sheet_idx,
                    &target_sheet_name_lowercase,
                    edit,
                )?;
                if data_range != sparkline.data_range {
                    replacements.push((
                        "xm:f".to_string(),
                        sparkline.data_range.clone(),
                        data_range,
                    ));
                }
                if owner_sheet_idx == target_sheet_idx {
                    let location = shift_point_references_for_owner(
                        &sparkline.location,
                        owner_sheet_idx,
                        target_sheet_idx,
                        &target_sheet_name_lowercase,
                        edit,
                    )?;
                    if location != sparkline.location {
                        replacements.push((
                            "xm:sqref".to_string(),
                            sparkline.location.clone(),
                            location,
                        ));
                    }
                }
            }
            replace_raw_element_texts(raw, replacements, &self.sheet_part_path(owner_sheet_idx))?;
        }
        Ok(())
    }

    fn validate_deferred_drawing_and_chart_parts(
        &self,
        target_sheet_idx: usize,
        edit: StructuralShift,
    ) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let shift_cell = |col: u32, row: u32| edit.shift_point(col, row);
        let target_sheet_name_lowercase = self.worksheets[target_sheet_idx].0.to_lowercase();
        let validate = |text: &str, owner_sheet_idx: usize| {
            shift_references_for_owner(
                text,
                owner_sheet_idx,
                target_sheet_idx,
                &target_sheet_name_lowercase,
                edit,
            )
            .map(|_| ())
        };
        if let Some(entries) = self.deferred_parts.entries(AuxCategory::DrawingRels) {
            for (path, bytes) in entries {
                crate::workbook::aux::parse_aux_xml::<Relationships>(path, bytes)?;
            }
        }
        if let Some(entries) = self.deferred_parts.entries(AuxCategory::Drawings) {
            let owners = self.sheets_referencing_parts(rel_types::DRAWING, entries);
            for ((path, bytes), sheets) in entries.iter().zip(owners) {
                let drawing = crate::workbook::aux::parse_aux_xml::<WsDr>(path, bytes)?;
                let owner = sheets.first().copied();
                if owner == Some(target_sheet_idx) {
                    for anchor in &drawing.one_cell_anchors {
                        validate_anchor_shift(anchor.from.col, anchor.from.row, shift_cell)?;
                    }
                    for anchor in &drawing.two_cell_anchors {
                        validate_anchor_shift(anchor.from.col, anchor.from.row, shift_cell)?;
                        validate_anchor_shift(anchor.to.col, anchor.to.row, shift_cell)?;
                    }
                }
            }
        }
        if let Some(entries) = self.deferred_parts.entries(AuxCategory::Charts) {
            let chart_owners = self.deferred_chart_owners();
            super::io::check_element_budget()?;
            for (path, bytes) in entries {
                let owner_sheet_idx = chart_owners.get(path).copied().ok_or_else(|| {
                    Error::InvalidArgument(format!(
                        "cannot structurally edit a workbook with an unresolved chart owner '{path}'"
                    ))
                })?;
                // A chart the typed model cannot read is hydrated as raw XML
                // and shifted by rewriting its formula texts.
                match crate::workbook::aux::parse_aux_xml::<ChartSpace>(path, bytes) {
                    Ok(mut chart) => visit_chart_references(&mut chart, |formula| {
                        validate(formula, owner_sheet_idx)
                    })?,
                    Err(error) => {
                        if sheetkit_xml::element_budget::violation().is_some() {
                            return Err(error);
                        }
                        super::raw_chart::rewrite_raw_chart_formulas(path, bytes, |formula| {
                            shift_references_for_owner(
                                formula,
                                owner_sheet_idx,
                                target_sheet_idx,
                                &target_sheet_name_lowercase,
                                edit,
                            )
                        })?;
                    }
                }
            }
        }
        Ok(())
    }

    /// Owner sheet of every chart reachable from a worksheet drawing, by
    /// resolved chart path.
    ///
    /// A chart belongs to the lowest-indexed sheet with a drawing
    /// relationship to an existing drawing whose relationships include a
    /// chart relationship to it. One pass over the worksheet relationships;
    /// each drawing's relationships are read once.
    fn deferred_chart_owners(&self) -> HashMap<String, usize> {
        use crate::workbook::aux::AuxCategory;

        let mut existing_drawings: HashSet<&str> = self
            .drawings
            .iter()
            .map(|(path, _)| path.as_str())
            .collect();
        if let Some(entries) = self.deferred_parts.entries(AuxCategory::Drawings) {
            existing_drawings.extend(entries.iter().map(|(path, _)| path.as_str()));
        }
        let mut typed_rels: HashMap<&str, &Relationships> = HashMap::new();
        for (drawing_idx, rels) in &self.drawing_rels {
            if let Some((path, _)) = self.drawings.get(*drawing_idx) {
                typed_rels.entry(path.as_str()).or_insert(rels);
            }
        }
        let mut charts_by_drawing: HashMap<String, Vec<String>> = HashMap::new();
        let mut owners: HashMap<String, usize> = HashMap::new();
        for (sheet_idx, worksheet_rels) in &self.worksheet_rels {
            let mut sheet_path: Option<String> = None;
            for relationship in worksheet_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::DRAWING)
            {
                let sheet_path = sheet_path.get_or_insert_with(|| self.sheet_part_path(*sheet_idx));
                let drawing_path = resolve_relationship_target(sheet_path, &relationship.target);
                if !existing_drawings.contains(drawing_path.as_str()) {
                    continue;
                }
                let charts =
                    charts_by_drawing
                        .entry(drawing_path)
                        .or_insert_with_key(|drawing_path| {
                            let parsed;
                            let rels = match typed_rels.get(drawing_path.as_str()) {
                                Some(rels) => Some(*rels),
                                None => {
                                    parsed = self
                                        .deferred_parts
                                        .get_path(
                                            AuxCategory::DrawingRels,
                                            &relationship_part_path(drawing_path),
                                        )
                                        .and_then(|bytes| {
                                            super::io::xml_from_reader::<_, Relationships>(bytes)
                                                .ok()
                                        });
                                    parsed.as_ref()
                                }
                            };
                            rels.map(|rels| {
                                rels.relationships
                                    .iter()
                                    .filter(|relationship| {
                                        relationship.rel_type == rel_types::CHART
                                    })
                                    .map(|relationship| {
                                        resolve_relationship_target(
                                            drawing_path,
                                            &relationship.target,
                                        )
                                    })
                                    .collect()
                            })
                            .unwrap_or_default()
                        });
                for chart_path in charts.iter() {
                    owners
                        .entry(chart_path.clone())
                        .and_modify(|owner| *owner = (*owner).min(*sheet_idx))
                        .or_insert(*sheet_idx);
                }
            }
        }
        owners
    }

    /// Owner sheet of every chart referenced by a parsed worksheet drawing,
    /// by resolved chart path.
    ///
    /// A chart belongs to the lowest-indexed sheet whose drawing has a chart
    /// relationship to it. Each drawing's relationships are resolved once,
    /// so the cost is linear in sheets and drawing relationships.
    fn chart_owners(&self) -> HashMap<String, usize> {
        let mut drawing_owners: HashMap<usize, usize> = HashMap::new();
        for (&sheet_idx, &drawing_idx) in &self.worksheet_drawings {
            drawing_owners
                .entry(drawing_idx)
                .and_modify(|owner| *owner = (*owner).min(sheet_idx))
                .or_insert(sheet_idx);
        }
        let mut owners: HashMap<String, usize> = HashMap::new();
        for (drawing_idx, sheet_idx) in drawing_owners {
            let (Some((drawing_path, _)), Some(relationships)) = (
                self.drawings.get(drawing_idx),
                self.drawing_rels.get(&drawing_idx),
            ) else {
                continue;
            };
            for relationship in relationships
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::CHART)
            {
                owners
                    .entry(resolve_relationship_target(
                        drawing_path,
                        &relationship.target,
                    ))
                    .and_modify(|owner| *owner = (*owner).min(sheet_idx))
                    .or_insert(sheet_idx);
            }
        }
        owners
    }

    fn validate_typed_chart_ownership(&self) -> Result<()> {
        let owners = self.chart_owners();
        for (path, _) in &self.charts {
            chart_owner(&owners, path)?;
        }
        Ok(())
    }

    fn validate_reference_shift(
        &self,
        target_sheet_idx: usize,
        edit: StructuralShift,
    ) -> Result<()> {
        let shift_cell = |col: u32, row: u32| edit.shift_point(col, row);
        let target_sheet_name_lowercase = self.worksheets[target_sheet_idx].0.to_lowercase();
        let validate = |text: &str, owner_sheet_idx: usize| {
            shift_references_for_owner(
                text,
                owner_sheet_idx,
                target_sheet_idx,
                &target_sheet_name_lowercase,
                edit,
            )
            .map(|_| ())
        };
        let validate_point = |text: &str, owner_sheet_idx: usize| {
            shift_point_references_for_owner(
                text,
                owner_sheet_idx,
                target_sheet_idx,
                &target_sheet_name_lowercase,
                edit,
            )
            .map(|_| ())
        };
        let validate_sqref = |text: &str, owner_sheet_idx: usize| {
            if owner_sheet_idx == target_sheet_idx {
                crate::cell_ref_shift::shift_sqref_structural(text, edit)?;
            }
            Ok::<(), Error>(())
        };

        for owner_sheet_idx in 0..self.worksheets.len() {
            let ws = self.preflight_worksheet(owner_sheet_idx)?;
            for row in &ws.sheet_data.rows {
                for cell in &row.cells {
                    if let Some(formula) = &cell.f {
                        if let Some(expr) = &formula.value {
                            validate(expr, owner_sheet_idx)?;
                        }
                        if let Some(reference) = &formula.reference {
                            validate_sqref(reference, owner_sheet_idx)?;
                        }
                    }
                }
            }
            if let Some(merges) = &ws.merge_cells {
                for merge in &merges.merge_cells {
                    validate_sqref(&merge.reference, owner_sheet_idx)?;
                }
            }
            if let Some(auto_filter) = &ws.auto_filter {
                validate_sqref(&auto_filter.reference, owner_sheet_idx)?;
            }
            if let Some(validations) = &ws.data_validations {
                for validation in &validations.data_validations {
                    validate_sqref(&validation.sqref, owner_sheet_idx)?;
                    if let Some(formula) = &validation.formula1 {
                        validate(formula, owner_sheet_idx)?;
                    }
                    if let Some(formula) = &validation.formula2 {
                        validate(formula, owner_sheet_idx)?;
                    }
                }
            }
            for formatting in &ws.conditional_formatting {
                validate_sqref(&formatting.sqref, owner_sheet_idx)?;
                for rule in &formatting.cf_rules {
                    for formula in &rule.formulas {
                        validate(formula, owner_sheet_idx)?;
                    }
                }
            }
            if let Some(hyperlinks) = &ws.hyperlinks {
                for hyperlink in &hyperlinks.hyperlinks {
                    validate_sqref(&hyperlink.reference, owner_sheet_idx)?;
                    if let Some(location) = &hyperlink.location {
                        validate_point(location, owner_sheet_idx)?;
                    }
                }
            }
            if let Some(views) = &ws.sheet_views {
                for view in &views.sheet_views {
                    if let Some(pane) = &view.pane {
                        if let Some(top_left) = &pane.top_left_cell {
                            validate_point(top_left, owner_sheet_idx)?;
                        }
                    }
                    for selection in &view.selection {
                        if let Some(active_cell) = &selection.active_cell {
                            validate_point(active_cell, owner_sheet_idx)?;
                        }
                        if let Some(sqref) = &selection.sqref {
                            validate_point(sqref, owner_sheet_idx)?;
                        }
                    }
                }
            }
        }
        if let Some(defined_names) = &self.workbook_xml.defined_names {
            for defined_name in &defined_names.defined_names {
                crate::cell_ref_shift::shift_references_structural(
                    &defined_name.value,
                    defined_name.local_sheet_id == Some(target_sheet_idx as u32),
                    |name| crate::sheet::sheet_names_equal(name, &target_sheet_name_lowercase),
                    edit,
                )?;
            }
        }
        for (owner_sheet_idx, sparklines) in self.sheet_sparklines.iter().enumerate() {
            for sparkline in sparklines {
                validate(&sparkline.data_range, owner_sheet_idx)?;
                if owner_sheet_idx == target_sheet_idx {
                    validate_point(&sparkline.location, owner_sheet_idx)?;
                }
            }
        }
        for (_, table, owner_sheet_idx) in &self.tables {
            if *owner_sheet_idx == target_sheet_idx {
                shift_table_definition(table, edit)?;
            }
        }
        let chart_owners = self.chart_owners();
        for (path, chart) in &self.charts {
            let owner_sheet_idx = chart_owner(&chart_owners, path)?;
            let mut chart = chart.clone();
            visit_chart_references(&mut chart, |formula| validate(formula, owner_sheet_idx))?;
        }
        if let Some(&drawing_idx) = self.worksheet_drawings.get(&target_sheet_idx) {
            if let Some((_, drawing)) = self.drawings.get(drawing_idx) {
                for anchor in &drawing.one_cell_anchors {
                    validate_anchor_shift(anchor.from.col, anchor.from.row, shift_cell)?;
                }
                for anchor in &drawing.two_cell_anchors {
                    validate_anchor_shift(anchor.from.col, anchor.from.row, shift_cell)?;
                    validate_anchor_shift(anchor.to.col, anchor.to.row, shift_cell)?;
                }
            }
        }
        if let Some(entries) = self
            .deferred_parts
            .entries(crate::workbook::aux::AuxCategory::Tables)
        {
            // Resolve table relationship owners once instead of rescanning
            // every relationship for each deferred table part.
            let mut table_owners: HashMap<String, usize> = HashMap::new();
            for (sheet_idx, rels) in &self.worksheet_rels {
                for rel in &rels.relationships {
                    if rel.rel_type == rel_types::TABLE {
                        table_owners
                            .entry(resolve_relationship_target(
                                &self.sheet_part_path(*sheet_idx),
                                &rel.target,
                            ))
                            .or_insert(*sheet_idx);
                    }
                }
            }
            for (path, bytes) in entries {
                let table = sheetkit_xml::table::parse_table_xml(
                    crate::workbook::aux::decode_aux_xml(path, bytes)?,
                )
                .map_err(|error| Error::XmlDeserialize(error.to_string()))?;
                let owner_sheet_idx = table_owners.get(path.as_str()).copied().unwrap_or(0);
                if owner_sheet_idx != target_sheet_idx {
                    continue;
                }
                shift_table_definition(&table, edit)?;
            }
        }
        Ok(())
    }

    fn preflight_worksheet(&self, sheet_idx: usize) -> Result<WorksheetXml> {
        if !self.sheet_dirty.get(sheet_idx).copied().unwrap_or(true) {
            if let Some(bytes) = self.raw_sheet_xml.get(sheet_idx).and_then(Option::as_deref) {
                return io::deserialize_worksheet_xml(
                    bytes,
                    &self.limits().open,
                    self.limits().event_buffer,
                );
            }
            if self
                .sheet_package_backed
                .get(sheet_idx)
                .copied()
                .unwrap_or(false)
                && !self.sheet_included.get(sheet_idx).copied().unwrap_or(true)
            {
                return self.deserialize_package_sheet(sheet_idx);
            }
        }
        Ok(self.worksheet_ref_by_index(sheet_idx)?.clone())
    }

    fn preflight_structural_target<F>(&self, sheet_idx: usize, edit: F) -> Result<()>
    where
        F: FnOnce(&mut WorksheetXml) -> Result<()>,
    {
        if self.sheet_rows_limit.is_some() {
            return Err(Error::InvalidArgument(
                "cannot structurally edit a workbook opened with sheet_rows".into(),
            ));
        }
        if !self.streamed_sheets.is_empty() {
            return Err(Error::InvalidArgument(
                "cannot structurally edit a workbook containing streamed sheets".into(),
            ));
        }
        let mut worksheet = self.preflight_worksheet(sheet_idx)?;
        edit(&mut worksheet)
    }

    fn preflight_duplicate_formula_copy(&self, sheet_idx: usize, row: u32) -> Result<()> {
        let worksheet = self.preflight_worksheet(sheet_idx)?;
        if !worksheet
            .sheet_data
            .rows
            .iter()
            .any(|candidate| candidate.r == row)
        {
            return Err(Error::InvalidRowNumber(row));
        }
        let target_row = row.checked_add(1).ok_or(Error::InvalidRowNumber(row))?;
        let target_sheet_name_lowercase = self.worksheets[sheet_idx].0.to_lowercase();
        for formula in duplicated_row_formula_sources(&worksheet, row)?
            .into_iter()
            .flatten()
        {
            shift_duplicated_row_formula(&formula, &target_sheet_name_lowercase, target_row)?;
        }
        Ok(())
    }

    /// Detach the formulas of the freshly duplicated row so the structural
    /// shift does not touch them. Shared-formula copies become standalone
    /// formulas expanded from their master.
    fn take_duplicated_row_formulas(
        &mut self,
        sheet_idx: usize,
        row: u32,
    ) -> Result<Vec<DuplicatedFormula>> {
        let ws = self.worksheet_mut_by_index(sheet_idx)?;
        let sources = duplicated_row_formula_sources(ws, row.saturating_sub(1))?;
        let Some(duplicated) = ws
            .sheet_data
            .rows
            .iter_mut()
            .find(|candidate| candidate.r == row)
        else {
            return Ok(Vec::new());
        };
        Ok(duplicated
            .cells
            .iter_mut()
            .zip(sources.into_iter().chain(std::iter::repeat(None)))
            .map(|(cell, text)| {
                let mut taken = DuplicatedFormula::default();
                let (Some(formula), Some(text)) = (cell.f.as_mut(), text) else {
                    return taken;
                };
                formula.value = None;
                match formula.t.as_deref() {
                    Some("shared") => {
                        formula.t = None;
                        formula.si = None;
                        formula.reference = None;
                    }
                    Some("array") => taken.array_ref = formula.reference.take(),
                    _ => {}
                }
                taken.text = Some(text);
                taken
            })
            .collect())
    }

    fn restore_duplicated_row_formulas(
        &mut self,
        sheet_idx: usize,
        row: u32,
        formulas: Vec<DuplicatedFormula>,
    ) -> Result<()> {
        let target_sheet_name_lowercase = self.worksheets[sheet_idx].0.to_lowercase();
        let ws = self.worksheet_mut_by_index(sheet_idx)?;
        let Some(duplicated) = ws
            .sheet_data
            .rows
            .iter_mut()
            .find(|candidate| candidate.r == row)
        else {
            return Ok(());
        };
        for (cell, formula) in duplicated.cells.iter_mut().zip(formulas) {
            let Some(cell_formula) = &mut cell.f else {
                continue;
            };
            if let Some(text) = formula.text {
                cell_formula.value = Some(shift_duplicated_row_formula(
                    &text,
                    &target_sheet_name_lowercase,
                    row,
                )?);
            }
            if let Some(array_ref) = formula.array_ref {
                cell_formula.reference = Some(
                    crate::cell_ref_shift::shift_cell_references_with_abs_and_scope(
                        &array_ref,
                        true,
                        |_| true,
                        |col, referenced_row, _, _| (col, referenced_row.saturating_add(1)),
                    )?,
                );
            }
        }
        Ok(())
    }

    /// Apply a structural edit to every reference that addresses the edited
    /// sheet: formulas, sqref-based worksheet entries, defined names,
    /// sparklines, tables, charts, drawings, comments, and page breaks.
    ///
    /// Formula references to removed cells become `#REF!`. Sqref-based
    /// entries that lie only inside a removed band are dropped and partially
    /// covered entries shrink.
    pub(crate) fn apply_reference_shift_for_sheet(
        &mut self,
        sheet_idx: usize,
        edit: StructuralShift,
        raw_chart_patches: Vec<(String, Vec<u8>)>,
    ) -> Result<()> {
        let shift_cell = |col: u32, row: u32| edit.shift_point(col, row);
        let target_sheet_name_lowercase = self.worksheets[sheet_idx].0.to_lowercase();
        let mut removed_hyperlink_rids: Vec<String> = Vec::new();
        for owner_sheet_idx in 0..self.worksheets.len() {
            let is_target = owner_sheet_idx == sheet_idx;
            let changed = {
                let ws = self.worksheets[owner_sheet_idx]
                    .1
                    .get_mut()
                    .ok_or_else(|| {
                        Error::Internal(
                            "worksheet must be hydrated before shifting references".into(),
                        )
                    })?;
                let before = ws.clone();
                let shift_formula = |text: &str| {
                    shift_references_for_owner(
                        text,
                        owner_sheet_idx,
                        sheet_idx,
                        &target_sheet_name_lowercase,
                        edit,
                    )
                };
                let shift_position = |text: &str| {
                    shift_point_references_for_owner(
                        text,
                        owner_sheet_idx,
                        sheet_idx,
                        &target_sheet_name_lowercase,
                        edit,
                    )
                };

                for row in &mut ws.sheet_data.rows {
                    for cell in &mut row.cells {
                        if let Some(formula) = &mut cell.f {
                            if let Some(expr) = &mut formula.value {
                                *expr = shift_formula(expr)?;
                            }
                            if !is_target {
                                continue;
                            }
                            if let Some(reference) = &mut formula.reference {
                                // A fully removed range means its anchor cell
                                // was removed with it.
                                if let Some(shifted) =
                                    crate::cell_ref_shift::shift_sqref_structural(reference, edit)?
                                {
                                    *reference = shifted;
                                }
                            }
                        }
                    }
                }

                if is_target {
                    let mut drop_merges = false;
                    if let Some(merges) = &mut ws.merge_cells {
                        let mut kept = Vec::with_capacity(merges.merge_cells.len());
                        for mut merge in std::mem::take(&mut merges.merge_cells) {
                            let Some(reference) = crate::cell_ref_shift::shift_sqref_structural(
                                &merge.reference,
                                edit,
                            )?
                            else {
                                continue;
                            };
                            if edit.is_removal()
                                && crate::cell_ref_shift::is_single_cell_reference(&reference)
                            {
                                continue;
                            }
                            merge.reference = reference;
                            kept.push(merge);
                        }
                        merges.merge_cells = kept;
                        merges.cached_coords.clear();
                        if merges.count.is_some() {
                            merges.count = Some(merges.merge_cells.len() as u32);
                        }
                        drop_merges = merges.merge_cells.is_empty();
                    }
                    if drop_merges {
                        ws.merge_cells = None;
                    }

                    if let Some(auto_filter) = &ws.auto_filter {
                        match crate::cell_ref_shift::shift_sqref_structural(
                            &auto_filter.reference,
                            edit,
                        )? {
                            Some(reference) => {
                                if let Some(auto_filter) = &mut ws.auto_filter {
                                    auto_filter.reference = reference;
                                }
                            }
                            None => ws.auto_filter = None,
                        }
                    }
                }

                let mut drop_validations = false;
                if let Some(validations) = &mut ws.data_validations {
                    let mut kept = Vec::with_capacity(validations.data_validations.len());
                    for mut validation in std::mem::take(&mut validations.data_validations) {
                        if is_target {
                            match crate::cell_ref_shift::shift_sqref_structural(
                                &validation.sqref,
                                edit,
                            )? {
                                Some(sqref) => validation.sqref = sqref,
                                None => continue,
                            }
                        }
                        for formula in [&mut validation.formula1, &mut validation.formula2]
                            .into_iter()
                            .flatten()
                        {
                            *formula = shift_formula(formula)?;
                        }
                        kept.push(validation);
                    }
                    validations.data_validations = kept;
                    if validations.count.is_some() {
                        validations.count = Some(validations.data_validations.len() as u32);
                    }
                    drop_validations = validations.data_validations.is_empty();
                }
                if drop_validations {
                    ws.data_validations = None;
                }

                let mut kept_formatting = Vec::with_capacity(ws.conditional_formatting.len());
                for mut formatting in std::mem::take(&mut ws.conditional_formatting) {
                    if is_target {
                        match crate::cell_ref_shift::shift_sqref_structural(
                            &formatting.sqref,
                            edit,
                        )? {
                            Some(sqref) => formatting.sqref = sqref,
                            None => continue,
                        }
                    }
                    for rule in &mut formatting.cf_rules {
                        for formula in &mut rule.formulas {
                            *formula = shift_formula(formula)?;
                        }
                    }
                    kept_formatting.push(formatting);
                }
                ws.conditional_formatting = kept_formatting;

                let mut drop_hyperlinks = false;
                if let Some(hyperlinks) = &mut ws.hyperlinks {
                    let mut kept = Vec::with_capacity(hyperlinks.hyperlinks.len());
                    for mut hyperlink in std::mem::take(&mut hyperlinks.hyperlinks) {
                        if is_target {
                            match crate::cell_ref_shift::shift_sqref_structural(
                                &hyperlink.reference,
                                edit,
                            )? {
                                Some(reference) => hyperlink.reference = reference,
                                None => {
                                    removed_hyperlink_rids.extend(hyperlink.r_id.take());
                                    continue;
                                }
                            }
                        }
                        if let Some(location) = &mut hyperlink.location {
                            *location = shift_position(location)?;
                        }
                        kept.push(hyperlink);
                    }
                    if is_target {
                        let kept_rids: std::collections::HashSet<&str> = kept
                            .iter()
                            .filter_map(|hyperlink| hyperlink.r_id.as_deref())
                            .collect();
                        removed_hyperlink_rids.retain(|rid| !kept_rids.contains(rid.as_str()));
                    }
                    hyperlinks.hyperlinks = kept;
                    drop_hyperlinks = hyperlinks.hyperlinks.is_empty();
                }
                if drop_hyperlinks {
                    ws.hyperlinks = None;
                }

                if let Some(views) = &mut ws.sheet_views {
                    for view in &mut views.sheet_views {
                        if let Some(pane) = &mut view.pane {
                            if let Some(top_left) = &mut pane.top_left_cell {
                                *top_left = shift_position(top_left)?;
                            }
                        }
                        for selection in &mut view.selection {
                            for reference in [&mut selection.active_cell, &mut selection.sqref]
                                .into_iter()
                                .flatten()
                            {
                                *reference = shift_position(reference)?;
                            }
                        }
                    }
                }

                if is_target {
                    if edit.is_row_axis() {
                        shift_page_breaks(
                            &mut ws.row_breaks,
                            edit,
                            crate::utils::constants::MAX_ROWS,
                        );
                    } else {
                        shift_page_breaks(
                            &mut ws.col_breaks,
                            edit,
                            crate::utils::constants::MAX_COLUMNS,
                        );
                    }
                }

                *ws != before
            };
            if changed {
                self.mark_sheet_dirty(owner_sheet_idx);
            }
        }

        if !removed_hyperlink_rids.is_empty() {
            let removed_rids: std::collections::HashSet<&str> =
                removed_hyperlink_rids.iter().map(String::as_str).collect();
            if let Some(rels) = self.worksheet_rels.get_mut(&sheet_idx) {
                rels.relationships.retain(|relationship| {
                    !(relationship.rel_type == rel_types::HYPERLINK
                        && removed_rids.contains(relationship.id.as_str()))
                });
            }
        }

        if let Some(defined_names) = &mut self.workbook_xml.defined_names {
            for defined_name in &mut defined_names.defined_names {
                let owner = defined_name.local_sheet_id.map(|id| id as usize);
                defined_name.value = crate::cell_ref_shift::shift_references_structural(
                    &defined_name.value,
                    owner == Some(sheet_idx),
                    |name| crate::sheet::sheet_names_equal(name, &target_sheet_name_lowercase),
                    edit,
                )?;
            }
        }

        let mut sparkline_raw_replacements: Vec<(usize, &'static str, String, String)> = Vec::new();
        for (owner_sheet_idx, sparklines) in self.sheet_sparklines.iter_mut().enumerate() {
            for sparkline in sparklines {
                let data_range = shift_references_for_owner(
                    &sparkline.data_range,
                    owner_sheet_idx,
                    sheet_idx,
                    &target_sheet_name_lowercase,
                    edit,
                )?;
                if data_range != sparkline.data_range {
                    sparkline_raw_replacements.push((
                        owner_sheet_idx,
                        "xm:f",
                        sparkline.data_range.clone(),
                        data_range.clone(),
                    ));
                    sparkline.data_range = data_range;
                }
                if owner_sheet_idx == sheet_idx {
                    let location = shift_point_references_for_owner(
                        &sparkline.location,
                        owner_sheet_idx,
                        sheet_idx,
                        &target_sheet_name_lowercase,
                        edit,
                    )?;
                    if location != sparkline.location {
                        sparkline_raw_replacements.push((
                            owner_sheet_idx,
                            "xm:sqref",
                            sparkline.location.clone(),
                            location.clone(),
                        ));
                        sparkline.location = location;
                    }
                }
            }
        }
        let mut replacements_by_owner: std::collections::BTreeMap<
            usize,
            Vec<(String, String, String)>,
        > = std::collections::BTreeMap::new();
        for (owner_sheet_idx, tag, old, new) in sparkline_raw_replacements {
            replacements_by_owner
                .entry(owner_sheet_idx)
                .or_default()
                .push((tag.to_string(), old, new));
        }
        for (owner_sheet_idx, replacements) in replacements_by_owner {
            let raw_is_full = self
                .raw_sheet_xml
                .get(owner_sheet_idx)
                .is_some_and(Option::is_some);
            let Some(raw) = self
                .raw_sheet_xml
                .get(owner_sheet_idx)
                .and_then(Option::as_deref)
                .or_else(|| {
                    self.raw_sheet_extensions
                        .get(owner_sheet_idx)
                        .and_then(Option::as_deref)
                })
            else {
                continue;
            };
            let patched = replace_raw_element_texts(
                raw,
                replacements,
                &self.sheet_part_path(owner_sheet_idx),
            )?;
            if raw_is_full {
                self.raw_sheet_xml[owner_sheet_idx] = Some(patched);
            } else {
                self.raw_sheet_extensions[owner_sheet_idx] = Some(patched);
            }
        }

        let mut shifted_table = false;
        for (_, table, owner_sheet_idx) in &mut self.tables {
            if *owner_sheet_idx != sheet_idx {
                continue;
            }
            let shifted = shift_table_definition(table, edit)?;
            if shifted != *table {
                shifted_table = true;
                *table = shifted;
            }
        }
        if shifted_table {
            self.deferred_parts
                .mark_dirty(crate::workbook::aux::AuxCategory::Tables);
        }

        let mut dirty_chart_paths = Vec::new();
        let chart_owners = self.chart_owners();
        for chart_idx in 0..self.charts.len() {
            let mut changed = false;
            let mut replacements = Vec::new();
            let owner_sheet_idx = chart_owner(&chart_owners, &self.charts[chart_idx].0)?;
            {
                let chart = &mut self.charts[chart_idx].1;
                visit_chart_references(chart, |formula| {
                    let shifted = shift_references_for_owner(
                        formula,
                        owner_sheet_idx,
                        sheet_idx,
                        &target_sheet_name_lowercase,
                        edit,
                    )?;
                    if shifted != *formula {
                        changed = true;
                        replacements.push((formula.clone(), shifted.clone()));
                        *formula = shifted;
                    }
                    Ok(())
                })?;
            }
            if changed {
                let path = self.charts[chart_idx].0.clone();
                if let Some(raw) = self.raw_graph_parts.get(&path) {
                    let mut patched = raw.clone();
                    for (old, new) in replacements {
                        patched = replace_raw_text_once(&patched, &old, &new, &path)?;
                    }
                    self.raw_graph_parts.insert(path, patched);
                } else {
                    dirty_chart_paths.push(path);
                }
            }
        }
        for path in dirty_chart_paths {
            self.mark_graph_part_dirty(&path);
        }
        if !raw_chart_patches.is_empty() {
            let mut patches: HashMap<String, Vec<u8>> = raw_chart_patches.into_iter().collect();
            for (path, data) in &mut self.raw_charts {
                if let Some(patched) = patches.remove(path) {
                    // A retained clean copy is what save writes; keep both equal.
                    if let Some(retained) = self.raw_graph_parts.get_mut(path) {
                        retained.clone_from(&patched);
                    }
                    *data = patched;
                }
            }
        }

        // Drawing anchors attached to this sheet.
        if let Some(&drawing_idx) = self.worksheet_drawings.get(&sheet_idx) {
            let mut changed = false;
            let raw_drawing = self.drawings.get(drawing_idx).and_then(|(path, drawing)| {
                self.raw_graph_parts
                    .get(path)
                    .map(|raw| (path.clone(), drawing.clone(), raw.clone()))
            });
            if let Some((_, drawing)) = self.drawings.get_mut(drawing_idx) {
                for anchor in &mut drawing.one_cell_anchors {
                    let (new_col, new_row) = shift_cell(anchor.from.col + 1, anchor.from.row + 1);
                    changed |= new_col != anchor.from.col + 1 || new_row != anchor.from.row + 1;
                    anchor.from.col = new_col - 1;
                    anchor.from.row = new_row - 1;
                }
                for anchor in &mut drawing.two_cell_anchors {
                    let (from_col, from_row) = shift_cell(anchor.from.col + 1, anchor.from.row + 1);
                    changed |= from_col != anchor.from.col + 1 || from_row != anchor.from.row + 1;
                    anchor.from.col = from_col - 1;
                    anchor.from.row = from_row - 1;
                    let (to_col, to_row) = shift_cell(anchor.to.col + 1, anchor.to.row + 1);
                    changed |= to_col != anchor.to.col + 1 || to_row != anchor.to.row + 1;
                    anchor.to.col = to_col - 1;
                    anchor.to.row = to_row - 1;
                }
            }
            if changed {
                if let Some((path, drawing, raw)) = raw_drawing {
                    let patched = patch_raw_drawing_coordinates(&raw, &drawing, shift_cell, &path)?;
                    self.raw_graph_parts.insert(path, patched);
                } else {
                    self.mark_drawing_dirty(drawing_idx);
                }
            }
        }

        self.shift_comment_anchors(sheet_idx, edit)
    }

    /// Shift legacy and threaded comment anchors on the edited sheet and drop
    /// comments whose cell was removed. Comment VML shapes are regenerated on
    /// save from the shifted anchors.
    fn shift_comment_anchors(&mut self, sheet_idx: usize, edit: StructuralShift) -> Result<()> {
        let mut comments_changed = false;
        let mut clear_comments = false;
        if let Some(Some(comments)) = self.sheet_comments.get_mut(sheet_idx) {
            let mut kept = Vec::with_capacity(comments.comment_list.comments.len());
            for mut comment in std::mem::take(&mut comments.comment_list.comments) {
                match shift_cell_anchor(&comment.r#ref, edit)? {
                    Some(reference) => {
                        comments_changed |= reference != comment.r#ref;
                        comment.r#ref = reference;
                        kept.push(comment);
                    }
                    None => comments_changed = true,
                }
            }
            comments.comment_list.comments = kept;
            clear_comments = comments.comment_list.comments.is_empty();
        }
        if clear_comments {
            self.sheet_comments[sheet_idx] = None;
        }
        if comments_changed {
            self.mark_sheet_dirty(sheet_idx);
            while self.sheet_form_controls.len() <= sheet_idx {
                self.sheet_form_controls.push(Vec::new());
            }
            if self.sheet_form_controls[sheet_idx].is_empty() {
                if let Some(Some(vml)) = self.sheet_vml.get(sheet_idx) {
                    let controls =
                        crate::control::parse_form_control_configs(&String::from_utf8_lossy(vml));
                    if !controls.is_empty() {
                        self.sheet_form_controls[sheet_idx] = controls;
                    }
                }
            }
            if sheet_idx < self.sheet_vml.len() {
                self.sheet_vml[sheet_idx] = self.sheet_vml[sheet_idx]
                    .as_deref()
                    .and_then(crate::vml::strip_vml_comment_shapes_from_vml);
            }
        }

        let mut threaded_changed = false;
        let mut clear_threaded = false;
        if let Some(Some(threaded)) = self.sheet_threaded_comments.get_mut(sheet_idx) {
            let mut kept = Vec::with_capacity(threaded.comments.len());
            for mut comment in std::mem::take(&mut threaded.comments) {
                match shift_cell_anchor(&comment.cell_ref, edit)? {
                    Some(reference) => {
                        threaded_changed |= reference != comment.cell_ref;
                        comment.cell_ref = reference;
                        kept.push(comment);
                    }
                    None => threaded_changed = true,
                }
            }
            threaded.comments = kept;
            clear_threaded = threaded.comments.is_empty();
        }
        if clear_threaded {
            self.sheet_threaded_comments[sheet_idx] = None;
        }
        if threaded_changed {
            self.mark_sheet_dirty(sheet_idx);
            self.deferred_parts
                .mark_dirty(crate::workbook::aux::AuxCategory::ThreadedComments);
        }
        Ok(())
    }
}
