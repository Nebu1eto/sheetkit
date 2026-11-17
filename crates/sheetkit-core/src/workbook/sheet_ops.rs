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

fn next_numbered_part_path(
    prefix: &str,
    suffix: &str,
    existing: &std::collections::HashSet<String>,
) -> String {
    let mut number = 1usize;
    loop {
        let candidate = format!("{prefix}{number}{suffix}");
        // `existing` also holds ASCII-lowercased paths; OPC part names are
        // case-insensitive, so a case variant of a used name is taken too.
        if !existing.contains(&candidate) && !existing.contains(&candidate.to_ascii_lowercase()) {
            return candidate;
        }
        number += 1;
    }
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

fn validate_drawing_relationship_ids(drawing: &WsDr, relationships: &Relationships) -> Result<()> {
    let mut required = Vec::new();
    for anchor in &drawing.two_cell_anchors {
        if let Some(frame) = &anchor.graphic_frame {
            required.push((
                frame.graphic.graphic_data.chart.r_id.as_str(),
                rel_types::CHART,
            ));
        }
        if let Some(picture) = &anchor.pic {
            required.push((picture.blip_fill.blip.r_embed.as_str(), rel_types::IMAGE));
        }
    }
    for anchor in &drawing.one_cell_anchors {
        if let Some(picture) = &anchor.pic {
            required.push((picture.blip_fill.blip.r_embed.as_str(), rel_types::IMAGE));
        }
    }
    let available = relationship_id_types(relationships);
    for (r_id, rel_type) in required {
        if !available.contains(&(r_id, rel_type)) {
            return Err(Error::InvalidArgument(format!(
                "drawing relationship '{r_id}' is missing or has the wrong type"
            )));
        }
    }
    Ok(())
}

/// Collect the `(id, type)` pairs of `relationships` for constant-time lookup.
fn relationship_id_types(relationships: &Relationships) -> HashSet<(&str, &str)> {
    relationships
        .relationships
        .iter()
        .map(|relationship| (relationship.id.as_str(), relationship.rel_type.as_str()))
        .collect()
}

fn validate_worksheet_relationship_ids(
    worksheet: &WorksheetXml,
    relationships: &Relationships,
) -> Result<()> {
    let available = relationship_id_types(relationships);
    let relationship_matches = |r_id: &str, rel_type: &str| available.contains(&(r_id, rel_type));
    if let Some(drawing) = &worksheet.drawing {
        if !relationship_matches(&drawing.r_id, rel_types::DRAWING) {
            return Err(Error::InvalidArgument(format!(
                "worksheet drawing relationship '{}' is missing or has the wrong type",
                drawing.r_id
            )));
        }
    }
    if let Some(legacy_drawing) = &worksheet.legacy_drawing {
        if !relationship_matches(&legacy_drawing.r_id, rel_types::VML_DRAWING) {
            return Err(Error::InvalidArgument(format!(
                "worksheet legacy drawing relationship '{}' is missing or has the wrong type",
                legacy_drawing.r_id
            )));
        }
    }
    if let Some(page_setup) = &worksheet.page_setup {
        if let Some(r_id) = &page_setup.r_id {
            if !relationship_matches(r_id, rel_types::PRINTER_SETTINGS) {
                return Err(Error::InvalidArgument(format!(
                    "worksheet page setup relationship '{r_id}' is missing or has the wrong type"
                )));
            }
        }
    }
    if let Some(hyperlinks) = &worksheet.hyperlinks {
        for hyperlink in &hyperlinks.hyperlinks {
            if let Some(r_id) = &hyperlink.r_id {
                if !relationship_matches(r_id, rel_types::HYPERLINK) {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet hyperlink relationship '{r_id}' is missing or has the wrong type"
                    )));
                }
            }
        }
    }
    if let Some(table_parts) = &worksheet.table_parts {
        for table_part in &table_parts.table_parts {
            if !relationship_matches(&table_part.r_id, rel_types::TABLE) {
                return Err(Error::InvalidArgument(format!(
                    "worksheet table relationship '{}' is missing or has the wrong type",
                    table_part.r_id
                )));
            }
        }
    }
    Ok(())
}

fn clone_threaded_comments_with_new_ids(
    source: &sheetkit_xml::threaded_comment::ThreadedComments,
    occupied_ids: &mut std::collections::HashSet<String>,
) -> sheetkit_xml::threaded_comment::ThreadedComments {
    let mut cloned = source.clone();
    let mut remapped = std::collections::HashMap::new();
    for comment in &mut cloned.comments {
        let new_id = loop {
            let candidate = format!("{{{}}}", uuid::Uuid::new_v4().to_string().to_uppercase());
            if occupied_ids.insert(candidate.clone()) {
                break candidate;
            }
        };
        remapped.insert(comment.id.clone(), new_id.clone());
        comment.id = new_id;
    }
    for comment in &mut cloned.comments {
        if let Some(parent_id) = &mut comment.parent_id {
            if let Some(new_parent_id) = remapped.get(parent_id) {
                *parent_id = new_parent_id.clone();
            }
        }
    }
    cloned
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
    fn append_empty_sheet_state(&mut self) {
        if self.sheet_comments.len() < self.worksheets.len() {
            self.sheet_comments.push(None);
        }
        if self.sheet_sparklines.len() < self.worksheets.len() {
            self.sheet_sparklines.push(vec![]);
            self.sheet_sparklines_hydrated.push(true);
        }
        if self.sheet_vml.len() < self.worksheets.len() {
            self.sheet_vml.push(None);
        }
        if self.raw_sheet_xml.len() < self.worksheets.len() {
            self.raw_sheet_xml.push(None);
        }
        if self.raw_sheet_extensions.len() < self.worksheets.len() {
            self.raw_sheet_extensions.push(None);
        }
        if self.sheet_dirty.len() < self.worksheets.len() {
            self.sheet_dirty.push(true);
        }
        if self.sheet_included.len() < self.worksheets.len() {
            self.sheet_included.push(true);
        }
        if self.sheet_materialized.len() < self.worksheets.len() {
            self.sheet_materialized.push(true);
        }
        if self.sheet_package_backed.len() < self.worksheets.len() {
            self.sheet_package_backed.push(false);
        }
        if self.sheet_threaded_comments.len() < self.worksheets.len() {
            self.sheet_threaded_comments.push(None);
        }
        if self.sheet_form_controls.len() < self.worksheets.len() {
            self.sheet_form_controls.push(vec![]);
        }
        if self.sheet_controls_dirty.len() < self.worksheets.len() {
            self.sheet_controls_dirty.push(false);
        }
    }

    /// Return the names of all sheets in workbook order.
    pub fn sheet_names(&self) -> Vec<&str> {
        self.worksheets
            .iter()
            .map(|(name, _)| name.as_str())
            .collect()
    }

    /// Create a new empty sheet with the given name. Returns the 0-based sheet index.
    pub fn new_sheet(&mut self, name: &str) -> Result<usize> {
        let occupied_paths = self.occupied_part_paths();
        let idx = crate::sheet::add_sheet_with_occupied_paths(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            name,
            WorksheetXml::default(),
            occupied_paths,
        )?;
        self.append_empty_sheet_state();
        self.rebuild_sheet_index();
        Ok(idx)
    }

    /// Delete a sheet by name.
    pub fn delete_sheet(&mut self, name: &str) -> Result<()> {
        let idx = self.sheet_index(name)?;
        self.assert_parallel_vecs_in_sync();
        if self.worksheets.len() <= 1 {
            return Err(Error::InvalidSheetName(
                "cannot delete the last sheet in a workbook".into(),
            ));
        }
        if self.worksheet_rels.get(&idx).is_some_and(|rels| {
            rels.relationships.iter().any(|relationship| {
                relationship.rel_type == rel_types::PIVOT_TABLE
                    || relationship.rel_type == rel_types::SLICER
                    || relationship.rel_type == rel_types::SLICER_CACHE
            })
        }) {
            return Err(Error::InvalidArgument(
                "cannot delete a sheet with pivot or slicer relationships safely".into(),
            ));
        }
        self.ensure_drawing_relationships_hydratable(idx)?;
        self.hydrate_lifecycle_parts_for_delete(idx)?;
        let deleted_drawing_idx = self.ensure_owned_drawing_parsed(idx)?;
        let deleted_sheet_path = self.sheet_part_path(idx);
        let deleted_direct_targets: Vec<String> = self
            .worksheet_rels
            .get(&idx)
            .into_iter()
            .flat_map(|rels| &rels.relationships)
            .filter(|relationship| relationship.target_mode.as_deref() != Some("External"))
            .map(|relationship| {
                crate::workbook_paths::resolve_relationship_target(
                    &deleted_sheet_path,
                    &relationship.target,
                )
            })
            .collect();

        crate::sheet::delete_sheet(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            name,
        )?;

        if let Some(defined_names) = &mut self.workbook_xml.defined_names {
            defined_names
                .defined_names
                .retain(|defined_name| defined_name.local_sheet_id != Some(idx as u32));
            for defined_name in &mut defined_names.defined_names {
                if let Some(local_sheet_id) = &mut defined_name.local_sheet_id {
                    if *local_sheet_id > idx as u32 {
                        *local_sheet_id -= 1;
                    }
                }
            }
        }
        if let Some(book_views) = &mut self.workbook_xml.book_views {
            let last_sheet_idx = self.worksheets.len().saturating_sub(1) as u32;
            for view in &mut book_views.workbook_views {
                if let Some(active_tab) = &mut view.active_tab {
                    if *active_tab > idx as u32 {
                        *active_tab -= 1;
                    }
                    *active_tab = (*active_tab).min(last_sheet_idx);
                }
            }
        }

        // Remove all per-sheet parallel data at once. After delete_sheet
        // above, worksheets has already been shortened by 1 so these
        // vectors must follow.
        self.sheet_comments.remove(idx);
        self.sheet_sparklines.remove(idx);
        self.sheet_sparklines_hydrated.remove(idx);
        self.sheet_vml.remove(idx);
        self.raw_sheet_xml.remove(idx);
        self.raw_sheet_extensions.remove(idx);
        self.sheet_dirty.remove(idx);
        self.sheet_included.remove(idx);
        self.sheet_materialized.remove(idx);
        self.sheet_package_backed.remove(idx);
        self.sheet_threaded_comments.remove(idx);
        self.sheet_form_controls.remove(idx);
        self.sheet_controls_dirty.remove(idx);

        // Remove tables belonging to the deleted sheet and re-index remaining.
        self.tables.retain(|(_, _, si)| *si != idx);
        for (_, _, si) in &mut self.tables {
            if *si > idx {
                *si -= 1;
            }
        }

        // Remove and reindex streamed sheet data.
        self.streamed_sheets.remove(&idx);
        self.streamed_sheets = self
            .streamed_sheets
            .drain()
            .map(|(i, data)| if i > idx { (i - 1, data) } else { (i, data) })
            .collect();

        self.reindex_sheet_maps_after_delete(idx);
        if let Some(drawing_idx) = deleted_drawing_idx {
            self.remove_unreferenced_drawing(drawing_idx);
        }
        self.remove_unreferenced_unknown_targets(&deleted_direct_targets);
        self.rebuild_sheet_index();
        Ok(())
    }

    fn remove_unreferenced_unknown_targets(&mut self, deleted_targets: &[String]) {
        if deleted_targets.is_empty() {
            return;
        }
        // Resolve every remaining internal relationship once, then test each
        // deleted target against the set instead of rescanning per target.
        let mut referenced = HashSet::new();
        let mut add_internal_targets = |source_path: &str, rels: &Relationships| {
            for relationship in &rels.relationships {
                if relationship.target_mode.as_deref() != Some("External") {
                    referenced.insert(crate::workbook_paths::resolve_relationship_target(
                        source_path,
                        &relationship.target,
                    ));
                }
            }
        };
        for (sheet_idx, rels) in &self.worksheet_rels {
            add_internal_targets(&self.sheet_part_path(*sheet_idx), rels);
        }
        add_internal_targets("xl/workbook.xml", &self.workbook_rels);
        add_internal_targets("", &self.package_rels);
        for (drawing_idx, rels) in &self.drawing_rels {
            add_internal_targets(&self.drawings[*drawing_idx].0, rels);
        }
        let unreferenced: HashSet<&str> = deleted_targets
            .iter()
            .map(String::as_str)
            .filter(|target| !referenced.contains(*target))
            .collect();
        if unreferenced.is_empty() {
            return;
        }
        self.unknown_parts
            .retain(|(path, _)| !unreferenced.contains(path.as_str()));
        self.content_types.overrides.retain(|entry| {
            !entry
                .part_name
                .strip_prefix('/')
                .is_some_and(|path| unreferenced.contains(path))
        });
    }

    fn hydrate_lifecycle_parts_for_delete(&mut self, deleted_sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let parse_entries = |category, validate: &dyn Fn(&str) -> bool| -> Result<()> {
            if let Some(entries) = self.deferred_parts.entries(category) {
                for (path, bytes) in entries {
                    let xml = std::str::from_utf8(bytes)
                        .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                    if !validate(xml) {
                        super::io::check_element_budget()?;
                        return Err(Error::XmlDeserialize(format!(
                            "cannot hydrate lifecycle part '{path}'"
                        )));
                    }
                }
            }
            Ok(())
        };
        parse_entries(AuxCategory::Comments, &|xml| {
            super::io::xml_from_str::<Comments>(xml).is_ok()
        })?;
        parse_entries(AuxCategory::Tables, &|xml| {
            sheetkit_xml::table::parse_table_xml(xml).is_ok()
        })?;
        parse_entries(AuxCategory::ThreadedComments, &|xml| {
            super::io::xml_from_str::<sheetkit_xml::threaded_comment::ThreadedComments>(xml).is_ok()
        })?;
        parse_entries(AuxCategory::PersonList, &|xml| {
            super::io::xml_from_str::<sheetkit_xml::threaded_comment::PersonList>(xml).is_ok()
        })?;
        let owned_drawing = self.owned_drawing_path(deleted_sheet_idx);
        if let Some(drawing_path) = owned_drawing.as_deref() {
            let drawing_rels_path = relationship_part_path(drawing_path);
            for (path, bytes) in self
                .deferred_parts
                .entries(AuxCategory::Drawings)
                .into_iter()
                .flatten()
                .filter(|(path, _)| path == drawing_path)
            {
                let xml = std::str::from_utf8(bytes)
                    .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                super::io::xml_from_str::<WsDr>(xml).map_err(|error| {
                    super::io::budget_error_or(Error::XmlDeserialize(format!(
                        "cannot hydrate lifecycle part '{path}': {error}"
                    )))
                })?;
            }
            for (path, bytes) in self
                .deferred_parts
                .entries(AuxCategory::DrawingRels)
                .into_iter()
                .flatten()
                .filter(|(path, _)| path == &drawing_rels_path)
            {
                let xml = std::str::from_utf8(bytes)
                    .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                super::io::xml_from_str::<Relationships>(xml).map_err(|error| {
                    super::io::budget_error_or(Error::XmlDeserialize(format!(
                        "cannot hydrate lifecycle part '{path}': {error}"
                    )))
                })?;
            }
        }

        let comment_entries = self.deferred_parts.take(AuxCategory::Comments);
        for (path, bytes) in comment_entries {
            let xml = std::str::from_utf8(&bytes)
                .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
            let comments: Comments = super::io::xml_from_str(xml)
                .map_err(|error| Error::XmlDeserialize(format!("{path}: {error}")))?;
            if let Some(sheet_idx) = self.find_sheet_for_owned_rel_path(rel_types::COMMENTS, &path)
            {
                self.sheet_comments[sheet_idx] = Some(comments);
            }
        }
        let vml_entries = self.deferred_parts.take(AuxCategory::Vml);
        for (path, bytes) in vml_entries {
            if let Some(sheet_idx) =
                self.find_sheet_for_owned_rel_path(rel_types::VML_DRAWING, &path)
            {
                self.sheet_vml[sheet_idx] = Some(bytes);
            }
        }
        if !self.deferred_parts.is_empty() {
            self.deferred_parts.mark_dirty(AuxCategory::Comments);
            self.deferred_parts.mark_dirty(AuxCategory::Vml);
        }
        self.hydrate_tables()?;
        self.hydrate_threaded_comments()?;
        self.hydrate_drawings();
        // Drawing parts that fail to parse stay raw; an exhausted budget
        // still fails the operation.
        super::io::check_element_budget()?;
        Ok(())
    }

    /// Find the sheet that owns `part_path` through a `rel_type` relationship.
    ///
    /// The lowest matching sheet index wins so the owner does not depend on
    /// map iteration order.
    fn find_sheet_for_owned_rel_path(&self, rel_type: &str, part_path: &str) -> Option<usize> {
        self.worksheet_rels
            .iter()
            .filter_map(|(sheet_idx, rels)| {
                rels.relationships
                    .iter()
                    .any(|relationship| {
                        relationship.rel_type == rel_type
                            && crate::workbook_paths::resolve_relationship_target(
                                &self.sheet_part_path(*sheet_idx),
                                &relationship.target,
                            ) == part_path
                    })
                    .then_some(*sheet_idx)
            })
            .min()
    }

    /// Materialize only the deferred closure owned by a sheet being copied.
    ///
    /// This deliberately does not use the broad lazy loaders: a workbook can
    /// contain unrelated malformed or opaque deferred parts which must remain
    /// byte-for-byte pass-through when copying a different sheet.
    fn hydrate_owned_parts_for_copy(&mut self, sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        use crate::workbook::aux::AuxCategory;

        let sheet_path = self.sheet_part_path(sheet_idx);
        let rels = self
            .worksheet_rels
            .get(&sheet_idx)
            .cloned()
            .unwrap_or_else(crate::workbook_paths::default_relationships);
        let target = |kind: &str| {
            rels.relationships
                .iter()
                .filter(move |rel| rel.rel_type == kind)
                .map(|rel| resolve_relationship_target(&sheet_path, &rel.target))
                .collect::<Vec<_>>()
        };

        // Validate every fallible parse before changing any workbook state.
        let comments = target(rel_types::COMMENTS);
        let vml = target(rel_types::VML_DRAWING);
        let tables = target(rel_types::TABLE);
        let threaded = target(sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT);
        let drawings = target(rel_types::DRAWING);
        for (paths, category, parse) in [
            (&comments, AuxCategory::Comments, 0u8),
            (&tables, AuxCategory::Tables, 1),
            (&threaded, AuxCategory::ThreadedComments, 2),
            (&drawings, AuxCategory::Drawings, 3),
        ] {
            for path in paths {
                let Some(bytes) = self.deferred_parts.get_path(category, path) else {
                    continue;
                };
                let xml = std::str::from_utf8(bytes)
                    .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                let valid =
                    match parse {
                        0 => super::io::xml_from_str::<Comments>(xml).is_ok(),
                        1 => sheetkit_xml::table::parse_table_xml(xml).is_ok(),
                        2 => super::io::xml_from_str::<
                            sheetkit_xml::threaded_comment::ThreadedComments,
                        >(xml)
                        .is_ok(),
                        _ => super::io::xml_from_str::<WsDr>(xml).is_ok(),
                    };
                if !valid {
                    super::io::check_element_budget()?;
                    return Err(Error::XmlDeserialize(format!(
                        "cannot hydrate copied sheet part '{path}'"
                    )));
                }
            }
        }
        let mut drawing_rels = Vec::new();
        for drawing in &drawings {
            let path = relationship_part_path(drawing);
            if let Some(bytes) = self
                .deferred_parts
                .get_path(AuxCategory::DrawingRels, &path)
            {
                let xml = std::str::from_utf8(bytes)
                    .map_err(|error| Error::XmlParse(format!("{path}: {error}")))?;
                let parsed = super::io::xml_from_str::<Relationships>(xml)
                    .map_err(|error| Error::XmlDeserialize(format!("{path}: {error}")))?;
                drawing_rels.push((drawing.clone(), path, parsed));
            }
        }

        for path in comments {
            if let Some(bytes) = self
                .deferred_parts
                .remove_path(AuxCategory::Comments, &path)
            {
                let xml = std::str::from_utf8(&bytes)
                    .map_err(|error| Error::XmlParse(error.to_string()))?;
                self.sheet_comments[sheet_idx] = Some(
                    super::io::xml_from_str(xml)
                        .map_err(|error| Error::XmlDeserialize(error.to_string()))?,
                );
            }
        }
        for path in tables {
            if let Some(bytes) = self.deferred_parts.remove_path(AuxCategory::Tables, &path) {
                let xml = std::str::from_utf8(&bytes)
                    .map_err(|error| Error::XmlParse(error.to_string()))?;
                self.tables.push((
                    path,
                    sheetkit_xml::table::parse_table_xml(xml)
                        .map_err(|error| Error::XmlDeserialize(error.to_string()))?,
                    sheet_idx,
                ));
            }
        }
        for path in threaded {
            if let Some(bytes) = self
                .deferred_parts
                .remove_path(AuxCategory::ThreadedComments, &path)
            {
                let xml = std::str::from_utf8(&bytes)
                    .map_err(|error| Error::XmlParse(error.to_string()))?;
                self.sheet_threaded_comments[sheet_idx] = Some(
                    super::io::xml_from_str(xml)
                        .map_err(|error| Error::XmlDeserialize(error.to_string()))?,
                );
            }
        }
        for path in vml {
            if let Some(bytes) = self.deferred_parts.remove_path(AuxCategory::Vml, &path) {
                let controls =
                    crate::control::parse_form_control_configs(&String::from_utf8_lossy(&bytes));
                self.sheet_vml[sheet_idx] = Some(bytes);
                if self.sheet_form_controls[sheet_idx].is_empty() && !controls.is_empty() {
                    self.sheet_form_controls[sheet_idx] = controls;
                }
            }
        }
        for drawing_path in drawings {
            if let Some(bytes) = self
                .deferred_parts
                .remove_path(AuxCategory::Drawings, &drawing_path)
            {
                let xml = std::str::from_utf8(&bytes)
                    .map_err(|error| Error::XmlParse(error.to_string()))?;
                let drawing = super::io::xml_from_str(xml)
                    .map_err(|error| Error::XmlDeserialize(error.to_string()))?;
                self.remember_raw_graph_part(drawing_path.clone(), bytes);
                let idx = self.drawings.len();
                self.drawings.push((drawing_path.clone(), drawing));
                self.worksheet_drawings.insert(sheet_idx, idx);
            }
        }
        for (drawing_path, rels_path, rels) in drawing_rels {
            if self
                .deferred_parts
                .remove_path(AuxCategory::DrawingRels, &rels_path)
                .is_some()
            {
                if let Some(idx) = self
                    .drawings
                    .iter()
                    .position(|(path, _)| path == &drawing_path)
                {
                    self.drawing_rels.insert(idx, rels.clone());
                    for relationship in &rels.relationships {
                        let path = resolve_relationship_target(&drawing_path, &relationship.target);
                        if relationship.rel_type == rel_types::IMAGE {
                            if let Some(bytes) =
                                self.deferred_parts.remove_path(AuxCategory::Images, &path)
                            {
                                self.images.push((path, bytes));
                            }
                        } else if relationship.rel_type == rel_types::CHART {
                            if let Some(bytes) =
                                self.deferred_parts.remove_path(AuxCategory::Charts, &path)
                            {
                                self.remember_raw_graph_part(path.clone(), bytes.clone());
                                match super::io::xml_from_reader::<_, ChartSpace>(bytes.as_slice())
                                {
                                    Ok(chart) => self.charts.push((path, chart)),
                                    Err(_) => self.raw_charts.push((path, bytes)),
                                }
                            }
                        }
                    }
                }
            }
        }
        super::io::check_element_budget()?;
        Ok(())
    }

    fn remove_unreferenced_drawing(&mut self, drawing_idx: usize) {
        if self
            .worksheet_drawings
            .values()
            .any(|existing_idx| *existing_idx == drawing_idx)
        {
            return;
        }
        let Some((drawing_path, _)) = self.drawings.get(drawing_idx) else {
            return;
        };
        let drawing_path = drawing_path.clone();
        let removed_chart_paths: Vec<String> = self
            .drawing_rels
            .get(&drawing_idx)
            .into_iter()
            .flat_map(|rels| &rels.relationships)
            .filter(|relationship| relationship.rel_type == rel_types::CHART)
            .map(|relationship| {
                crate::workbook_paths::resolve_relationship_target(
                    &drawing_path,
                    &relationship.target,
                )
            })
            .collect();
        let removed_image_paths: Vec<String> = self
            .drawing_rels
            .get(&drawing_idx)
            .into_iter()
            .flat_map(|rels| &rels.relationships)
            .filter(|relationship| relationship.rel_type == rel_types::IMAGE)
            .map(|relationship| {
                crate::workbook_paths::resolve_relationship_target(
                    &drawing_path,
                    &relationship.target,
                )
            })
            .collect();

        self.drawings.remove(drawing_idx);
        self.drawing_rels.remove(&drawing_idx);
        self.remove_graph_part(&drawing_path);
        self.remove_graph_part(&relationship_part_path(&drawing_path));
        self.drawing_rels = self
            .drawing_rels
            .drain()
            .map(|(idx, rels)| {
                if idx > drawing_idx {
                    (idx - 1, rels)
                } else {
                    (idx, rels)
                }
            })
            .collect();
        for existing_idx in self.worksheet_drawings.values_mut() {
            if *existing_idx > drawing_idx {
                *existing_idx -= 1;
            }
        }
        self.content_types
            .overrides
            .retain(|entry| entry.part_name != format!("/{drawing_path}"));

        for chart_path in removed_chart_paths {
            let still_referenced = self.drawing_rels.iter().any(|(idx, rels)| {
                let owner_path = &self.drawings[*idx].0;
                rels.relationships.iter().any(|relationship| {
                    relationship.rel_type == rel_types::CHART
                        && crate::workbook_paths::resolve_relationship_target(
                            owner_path,
                            &relationship.target,
                        ) == chart_path
                })
            });
            if !still_referenced {
                self.charts.retain(|(path, _)| path != &chart_path);
                self.raw_charts.retain(|(path, _)| path != &chart_path);
                self.remove_graph_part(&chart_path);
                self.content_types
                    .overrides
                    .retain(|entry| entry.part_name != format!("/{chart_path}"));
            }
        }
        for image_path in removed_image_paths {
            let still_referenced = self.drawing_rels.iter().any(|(idx, rels)| {
                let owner_path = &self.drawings[*idx].0;
                rels.relationships.iter().any(|relationship| {
                    relationship.rel_type == rel_types::IMAGE
                        && crate::workbook_paths::resolve_relationship_target(
                            owner_path,
                            &relationship.target,
                        ) == image_path
                })
            });
            if !still_referenced {
                self.images.retain(|(path, _)| path != &image_path);
                let part_name = format!("/{image_path}");
                self.content_types
                    .overrides
                    .retain(|entry| entry.part_name != part_name);
            }
        }
    }

    /// Debug assertion that all per-sheet parallel vectors have the same
    /// length as `worksheets`. Catching desync early prevents silent data
    /// corruption from mismatched indices.
    fn assert_parallel_vecs_in_sync(&self) {
        let n = self.worksheets.len();
        debug_assert_eq!(self.sheet_comments.len(), n, "sheet_comments desync");
        debug_assert_eq!(self.sheet_sparklines.len(), n, "sheet_sparklines desync");
        debug_assert_eq!(
            self.sheet_sparklines_hydrated.len(),
            n,
            "sheet_sparklines_hydrated desync"
        );
        debug_assert_eq!(self.sheet_vml.len(), n, "sheet_vml desync");
        debug_assert_eq!(self.raw_sheet_xml.len(), n, "raw_sheet_xml desync");
        debug_assert_eq!(
            self.raw_sheet_extensions.len(),
            n,
            "raw_sheet_extensions desync"
        );
        debug_assert_eq!(self.sheet_dirty.len(), n, "sheet_dirty desync");
        debug_assert_eq!(self.sheet_included.len(), n, "sheet_included desync");
        debug_assert_eq!(
            self.sheet_materialized.len(),
            n,
            "sheet_materialized desync"
        );
        debug_assert_eq!(
            self.sheet_package_backed.len(),
            n,
            "sheet_package_backed desync"
        );
        debug_assert_eq!(
            self.sheet_threaded_comments.len(),
            n,
            "sheet_threaded_comments desync"
        );
        debug_assert_eq!(
            self.sheet_form_controls.len(),
            n,
            "sheet_form_controls desync"
        );
        debug_assert_eq!(
            self.sheet_controls_dirty.len(),
            n,
            "sheet_controls_dirty desync"
        );
    }

    /// Rename a sheet.
    pub fn set_sheet_name(&mut self, old_name: &str, new_name: &str) -> Result<()> {
        crate::sheet::rename_sheet(
            &mut self.workbook_xml,
            &mut self.worksheets,
            old_name,
            new_name,
        )?;
        self.rebuild_sheet_index();
        Ok(())
    }

    /// Copy a sheet, returning the 0-based index of the new copy.
    pub fn copy_sheet(&mut self, source: &str, target: &str) -> Result<usize> {
        let _scope = self.aux_parse_scope();
        let src_idx = self.sheet_index(source)?;
        crate::sheet::validate_sheet_name(target)?;
        if self.worksheets.iter().any(|(name, _)| name == target) {
            return Err(Error::SheetAlreadyExists {
                name: target.to_string(),
            });
        }
        // Resolve only this sheet's owned deferred closure. This keeps lazy
        // siblings untouched while making the normal copy validation below
        // operate on complete source state.
        self.hydrate_owned_parts_for_copy(src_idx)?;
        self.hydrate_sparklines_for_sheet(src_idx);
        self.ensure_hydrated(src_idx)?;

        let cloned_streamed = self
            .streamed_sheets
            .get(&src_idx)
            .map(crate::stream::StreamedSheetData::try_clone)
            .transpose()?;
        let cloned_worksheet = if let Some(worksheet) = self.worksheets[src_idx].1.get() {
            worksheet.clone()
        } else if let Some(raw) = self.raw_sheet_xml[src_idx].as_ref() {
            let xml =
                std::str::from_utf8(raw).map_err(|error| Error::XmlParse(error.to_string()))?;
            super::io::xml_from_str(xml)
                .map_err(|error| Error::XmlDeserialize(error.to_string()))?
        } else {
            WorksheetXml::default()
        };

        let source_rels = self
            .worksheet_rels
            .get(&src_idx)
            .cloned()
            .unwrap_or_else(crate::workbook_paths::default_relationships);
        validate_worksheet_relationship_ids(&cloned_worksheet, &source_rels)?;
        let has_rel_type = |rel_type: &str| {
            source_rels
                .relationships
                .iter()
                .any(|relationship| relationship.rel_type == rel_type)
        };
        let source_has_drawing = has_rel_type(rel_types::DRAWING);
        let source_has_comments = has_rel_type(rel_types::COMMENTS);
        let source_has_vml = has_rel_type(rel_types::VML_DRAWING);
        let source_has_controls = has_rel_type(rel_types::CONTROL_PROPERTIES);
        let source_has_tables = has_rel_type(rel_types::TABLE);
        let source_has_threaded =
            has_rel_type(sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT);
        let occupied_aux_paths = self.occupied_part_paths();
        for relationship in &source_rels.relationships {
            let supported = relationship.rel_type == rel_types::HYPERLINK
                || relationship.rel_type == rel_types::DRAWING
                || relationship.rel_type == rel_types::COMMENTS
                || relationship.rel_type == rel_types::VML_DRAWING
                || relationship.rel_type == rel_types::CONTROL_PROPERTIES
                || relationship.rel_type == rel_types::TABLE
                || relationship.rel_type
                    == sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT;
            if !supported {
                return Err(Error::InvalidArgument(format!(
                    "cannot copy unsupported worksheet relationship type '{}'",
                    relationship.rel_type
                )));
            }
            if relationship.rel_type == rel_types::HYPERLINK
                && relationship.target_mode.as_deref() != Some("External")
            {
                return Err(Error::InvalidArgument(
                    "worksheet hyperlink relationships must be external".into(),
                ));
            }
        }

        let source_sheet_path = self.sheet_part_path(src_idx);
        let managed_rel_count = |rel_type: &str| {
            source_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_type)
                .count()
        };
        let content_type_matches = |path: &str, content_type: &str| {
            self.content_types.overrides.iter().any(|entry| {
                entry.part_name.trim_start_matches('/') == path
                    && entry.content_type == content_type
            })
        };
        if source_has_comments {
            let relationship = source_rels
                .relationships
                .iter()
                .find(|relationship| relationship.rel_type == rel_types::COMMENTS)
                .unwrap();
            let path = crate::workbook_paths::resolve_relationship_target(
                &source_sheet_path,
                &relationship.target,
            );
            if managed_rel_count(rel_types::COMMENTS) != 1
                || self.sheet_comments[src_idx].is_none()
                || !content_type_matches(&path, mime_types::COMMENTS)
            {
                return Err(Error::InvalidArgument(
                    "worksheet comments relationship is unresolved".into(),
                ));
            }
        }
        if source_has_vml {
            let relationship = source_rels
                .relationships
                .iter()
                .find(|relationship| relationship.rel_type == rel_types::VML_DRAWING)
                .unwrap();
            let path = crate::workbook_paths::resolve_relationship_target(
                &source_sheet_path,
                &relationship.target,
            );
            let has_managed_vml = self.sheet_vml[src_idx].is_some()
                || !self.sheet_form_controls[src_idx].is_empty()
                || self.sheet_comments[src_idx].is_some();
            if managed_rel_count(rel_types::VML_DRAWING) != 1
                || !has_managed_vml
                || !occupied_aux_paths.contains(&path)
            {
                return Err(Error::InvalidArgument(
                    "worksheet VML relationship is unresolved".into(),
                ));
            }
        }
        if source_has_controls {
            let control_relationships: Vec<&Relationship> = source_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::CONTROL_PROPERTIES)
                .collect();
            let all_resolved = control_relationships.iter().all(|relationship| {
                let path = crate::workbook_paths::resolve_relationship_target(
                    &source_sheet_path,
                    &relationship.target,
                );
                self.unknown_parts
                    .iter()
                    .any(|(unknown_path, _)| unknown_path == &path)
                    && content_type_matches(&path, mime_types::CONTROL_PROPERTIES)
            });
            if !all_resolved
                || control_relationships.len() != self.sheet_form_controls[src_idx].len()
            {
                return Err(Error::InvalidArgument(
                    "worksheet form-control relationships are unresolved".into(),
                ));
            }
        }
        if source_has_tables {
            let table_relationships: Vec<&Relationship> = source_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::TABLE)
                .collect();
            let source_tables: Vec<&str> = self
                .tables
                .iter()
                .filter(|(_, _, sheet_idx)| *sheet_idx == src_idx)
                .map(|(path, _, _)| path.as_str())
                .collect();
            let all_resolved = table_relationships.iter().all(|relationship| {
                let path = crate::workbook_paths::resolve_relationship_target(
                    &source_sheet_path,
                    &relationship.target,
                );
                source_tables.contains(&path.as_str())
                    && content_type_matches(&path, mime_types::TABLE)
            });
            if !all_resolved || table_relationships.len() != source_tables.len() {
                return Err(Error::InvalidArgument(
                    "worksheet table relationship is unresolved".into(),
                ));
            }
        }
        if source_has_threaded {
            let relationship = source_rels
                .relationships
                .iter()
                .find(|relationship| {
                    relationship.rel_type
                        == sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT
                })
                .unwrap();
            let path = crate::workbook_paths::resolve_relationship_target(
                &source_sheet_path,
                &relationship.target,
            );
            if managed_rel_count(sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT) != 1
                || self.sheet_threaded_comments[src_idx].is_none()
                || !content_type_matches(
                    &path,
                    sheetkit_xml::threaded_comment::THREADED_COMMENTS_CONTENT_TYPE,
                )
            {
                return Err(Error::InvalidArgument(
                    "worksheet threaded-comment relationship is unresolved".into(),
                ));
            }
        }
        if source_has_drawing {
            let drawing_relationships: Vec<&Relationship> = source_rels
                .relationships
                .iter()
                .filter(|relationship| relationship.rel_type == rel_types::DRAWING)
                .collect();
            let mapped_drawing_path = self
                .worksheet_drawings
                .get(&src_idx)
                .and_then(|drawing_idx| self.drawings.get(*drawing_idx))
                .map(|(path, _)| path.as_str());
            let resolved_path = drawing_relationships.first().map(|relationship| {
                crate::workbook_paths::resolve_relationship_target(
                    &source_sheet_path,
                    &relationship.target,
                )
            });
            if drawing_relationships.len() != 1
                || resolved_path.as_deref() != mapped_drawing_path
                || !resolved_path
                    .as_deref()
                    .is_some_and(|path| content_type_matches(path, mime_types::DRAWING))
            {
                return Err(Error::InvalidArgument(
                    "worksheet drawing relationship is unresolved".into(),
                ));
            }
        }

        let mut cloned_drawing = None;
        if source_has_drawing {
            let drawing_idx = *self.worksheet_drawings.get(&src_idx).ok_or_else(|| {
                Error::InvalidArgument("worksheet drawing relationship is unresolved".into())
            })?;
            let (source_drawing_path, source_drawing) =
                self.drawings.get(drawing_idx).ok_or_else(|| {
                    Error::InvalidArgument("worksheet drawing part is missing".into())
                })?;
            let new_drawing_path =
                next_numbered_part_path("xl/drawings/drawing", ".xml", &occupied_aux_paths);
            let mut new_drawing_rels =
                self.drawing_rels
                    .get(&drawing_idx)
                    .cloned()
                    .ok_or_else(|| {
                        Error::InvalidArgument("worksheet drawing relationships are missing".into())
                    })?;
            validate_drawing_relationship_ids(source_drawing, &new_drawing_rels)?;
            let mut cloned_charts = Vec::new();
            let mut cloned_images = Vec::new();
            let mut reserved_chart_paths = occupied_aux_paths.clone();
            let mut reserved_image_paths = occupied_aux_paths.clone();
            for relationship in &mut new_drawing_rels.relationships {
                if relationship.rel_type == rel_types::IMAGE {
                    let source_image_path = crate::workbook_paths::resolve_relationship_target(
                        source_drawing_path,
                        &relationship.target,
                    );
                    let (_, image_bytes) = self
                        .images
                        .iter()
                        .find(|(path, _)| *path == source_image_path)
                        .ok_or_else(|| {
                            Error::InvalidArgument(format!(
                                "drawing image target '{source_image_path}' is missing"
                            ))
                        })?;
                    let extension = source_image_path
                        .rsplit_once('.')
                        .map(|(_, extension)| extension)
                        .ok_or_else(|| {
                            Error::InvalidArgument(format!(
                                "drawing image target '{source_image_path}' has no extension"
                            ))
                        })?;
                    let new_image_path = next_numbered_part_path(
                        "xl/media/image",
                        &format!(".{extension}"),
                        &reserved_image_paths,
                    );
                    reserved_image_paths.insert(new_image_path.clone());
                    cloned_images.push((new_image_path.clone(), image_bytes.clone()));
                    relationship.target = crate::workbook_paths::relative_relationship_target(
                        &new_drawing_path,
                        &new_image_path,
                    );
                    continue;
                }
                if relationship.rel_type != rel_types::CHART {
                    return Err(Error::InvalidArgument(format!(
                        "cannot copy unsupported drawing relationship type '{}'",
                        relationship.rel_type
                    )));
                }
                let source_chart_path = crate::workbook_paths::resolve_relationship_target(
                    source_drawing_path,
                    &relationship.target,
                );
                let new_chart_path =
                    next_numbered_part_path("xl/charts/chart", ".xml", &reserved_chart_paths);
                if let Some((_, chart)) = self
                    .charts
                    .iter()
                    .find(|(path, _)| *path == source_chart_path)
                {
                    cloned_charts.push((new_chart_path.clone(), Some(chart.clone()), None));
                } else if let Some((_, raw)) = self
                    .raw_charts
                    .iter()
                    .find(|(path, _)| *path == source_chart_path)
                {
                    cloned_charts.push((new_chart_path.clone(), None, Some(raw.clone())));
                } else {
                    return Err(Error::InvalidArgument(format!(
                        "drawing chart target '{source_chart_path}' is missing"
                    )));
                }
                reserved_chart_paths.insert(new_chart_path.clone());
                relationship.target = crate::workbook_paths::relative_relationship_target(
                    &new_drawing_path,
                    &new_chart_path,
                );
            }
            cloned_drawing = Some((
                new_drawing_path,
                source_drawing.clone(),
                new_drawing_rels,
                cloned_charts,
                cloned_images,
            ));
        }

        let max_table_id = self
            .tables
            .iter()
            .map(|(_, table, _)| table.id)
            .max()
            .unwrap_or(0);
        let mut reserved_table_paths = occupied_aux_paths.clone();
        let mut cloned_tables = Vec::new();
        let mut taken_table_names = self.taken_table_names();
        for (offset, (_, source_table, _)) in self
            .tables
            .iter()
            .filter(|(_, _, sheet_idx)| *sheet_idx == src_idx)
            .enumerate()
        {
            let new_path =
                next_numbered_part_path("xl/tables/table", ".xml", &reserved_table_paths);
            reserved_table_paths.insert(new_path.clone());
            let mut table = source_table.clone();
            let id_increment = u32::try_from(offset)
                .ok()
                .and_then(|offset| offset.checked_add(1))
                .ok_or_else(|| Error::InvalidArgument("table ID allocation overflow".into()))?;
            table.id = max_table_id
                .checked_add(id_increment)
                .ok_or_else(|| Error::InvalidArgument("table ID allocation overflow".into()))?;
            let base_name = format!("{}_Copy", table.name);
            let mut name = base_name.clone();
            let mut suffix = 2usize;
            while taken_table_names.contains(&name.to_lowercase()) {
                name = format!("{base_name}{suffix}");
                suffix += 1;
            }
            crate::table::validate_table_name("table name", &name)?;
            taken_table_names.insert(name.to_lowercase());
            table.name = name.clone();
            table.display_name = name;
            cloned_tables.push((new_path, table));
        }

        let idx = crate::sheet::add_sheet_with_occupied_paths(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            target,
            cloned_worksheet,
            occupied_aux_paths,
        )?;
        self.sheet_comments
            .push(self.sheet_comments[src_idx].clone());
        self.sheet_sparklines
            .push(self.sheet_sparklines[src_idx].clone());
        self.sheet_sparklines_hydrated.push(true);
        self.sheet_vml.push(
            self.sheet_vml[src_idx]
                .as_deref()
                .and_then(crate::control::strip_form_control_shapes_from_vml),
        );
        self.raw_sheet_xml.push(None);
        self.raw_sheet_extensions
            .push(self.raw_sheet_extensions[src_idx].clone());
        self.sheet_dirty.push(true);
        self.sheet_included.push(true);
        self.sheet_materialized.push(true);
        self.sheet_package_backed.push(false);
        let mut occupied_thread_ids: std::collections::HashSet<String> = self
            .sheet_threaded_comments
            .iter()
            .flatten()
            .flat_map(|threaded| threaded.comments.iter().map(|comment| comment.id.clone()))
            .collect();
        self.sheet_threaded_comments
            .push(
                self.sheet_threaded_comments[src_idx]
                    .as_ref()
                    .map(|threaded| {
                        clone_threaded_comments_with_new_ids(threaded, &mut occupied_thread_ids)
                    }),
            );
        self.sheet_form_controls
            .push(self.sheet_form_controls[src_idx].clone());
        self.sheet_controls_dirty.push(true);
        if let Some(cloned) = cloned_streamed {
            self.streamed_sheets.insert(idx, cloned);
        }

        let mut copied_rels = source_rels;
        copied_rels.relationships.retain(|relationship| {
            relationship.rel_type == rel_types::HYPERLINK
                || relationship.rel_type == rel_types::DRAWING
        });
        if let Some((drawing_path, drawing, drawing_rels, cloned_charts, cloned_images)) =
            cloned_drawing
        {
            let drawing_idx = self.drawings.len();
            for relationship in &mut copied_rels.relationships {
                if relationship.rel_type == rel_types::DRAWING {
                    relationship.target = crate::workbook_paths::relative_relationship_target(
                        &self.sheet_part_path(idx),
                        &drawing_path,
                    );
                }
            }
            self.drawings.push((drawing_path.clone(), drawing));
            self.mark_graph_part_dirty(&drawing_path);
            self.worksheet_drawings.insert(idx, drawing_idx);
            self.drawing_rels.insert(drawing_idx, drawing_rels);
            self.mark_drawing_relationships_dirty(drawing_idx);
            self.content_types.overrides.push(ContentTypeOverride {
                part_name: format!("/{drawing_path}"),
                content_type: mime_types::DRAWING.to_string(),
            });
            for (path, typed, raw) in cloned_charts {
                self.content_types.overrides.push(ContentTypeOverride {
                    part_name: format!("/{path}"),
                    content_type: mime_types::CHART.to_string(),
                });
                if let Some(chart) = typed {
                    self.mark_graph_part_dirty(&path);
                    self.charts.push((path, chart));
                } else if let Some(bytes) = raw {
                    self.mark_graph_part_dirty(&path);
                    self.raw_charts.push((path, bytes));
                }
            }
            self.images.extend(cloned_images);
        }
        if !copied_rels.relationships.is_empty() {
            self.worksheet_rels.insert(idx, copied_rels);
        }
        for (path, table) in cloned_tables {
            self.tables.push((path, table, idx));
        }
        self.rebuild_sheet_index();
        Ok(idx)
    }

    /// Get a sheet's 0-based index by name. Returns `None` if not found.
    pub fn get_sheet_index(&self, name: &str) -> Option<usize> {
        crate::sheet::find_sheet_index(&self.worksheets, name)
    }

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
    pub fn set_active_sheet(&mut self, name: &str) -> Result<()> {
        let idx = crate::sheet::find_sheet_index(&self.worksheets, name).ok_or_else(|| {
            Error::SheetNotFound {
                name: name.to_string(),
            }
        })?;
        crate::sheet::set_active_sheet_index(&mut self.workbook_xml, idx as u32);
        Ok(())
    }

    /// Create a [`StreamWriter`](crate::stream::StreamWriter) for a new sheet.
    ///
    /// The sheet will be added to the workbook when the StreamWriter is applied
    /// via [`apply_stream_writer`](Self::apply_stream_writer).
    /// The writer uses the workbook's stream limits
    /// ([`default_stream_limits`](Self::default_stream_limits)).
    pub fn new_stream_writer(&self, sheet_name: &str) -> Result<crate::stream::StreamWriter> {
        self.new_stream_writer_with_limits(sheet_name, self.default_stream_limits())
    }

    /// Create a [`StreamWriter`](crate::stream::StreamWriter) with explicit
    /// row, cell, XML, and output limits, validated for the workbook's trust
    /// level.
    pub fn new_stream_writer_with_limits(
        &self,
        sheet_name: &str,
        limits: crate::save::StreamLimits,
    ) -> Result<crate::stream::StreamWriter> {
        let limits = limits.validate_for(self.trust())?;
        crate::sheet::validate_sheet_name(sheet_name)?;
        if self.worksheets.iter().any(|(n, _)| n == sheet_name) {
            return Err(Error::SheetAlreadyExists {
                name: sheet_name.to_string(),
            });
        }
        crate::stream::StreamWriter::try_new_validated(sheet_name, limits)
    }

    /// Apply a completed [`StreamWriter`](crate::stream::StreamWriter) to the
    /// workbook, adding it as a new sheet.
    ///
    /// The streamed row data stays on disk (in a temp file) and is written
    /// directly to the ZIP archive during save, keeping memory usage constant
    /// regardless of the number of rows.
    ///
    /// **Note:** Cell values in streamed sheets cannot be read back via
    /// [`get_cell_value`](Self::get_cell_value) before saving. Save the
    /// workbook and reopen it to read the data.
    ///
    /// Style IDs written through the writer (cell, row, and column styles)
    /// may be registered with [`add_style`](Self::add_style) before or after
    /// this call. Every save checks them and returns
    /// [`Error::StyleNotFound`] with the largest missing ID, before any
    /// output is created, while one is still missing from the stylesheet.
    ///
    /// Returns the 0-based index of the new sheet.
    pub fn apply_stream_writer(&mut self, writer: crate::stream::StreamWriter) -> Result<usize> {
        let (sheet_name, streamed_data) = writer.into_streamed_data()?;

        // Add an empty WorksheetXml placeholder for sheet management
        // (sheet names, indices, metadata). The actual data lives in the
        // temp file and is streamed to the ZIP during save.
        let occupied_paths = self.occupied_part_paths();
        let idx = crate::sheet::add_sheet_with_occupied_paths(
            &mut self.workbook_xml,
            &mut self.workbook_rels,
            &mut self.content_types,
            &mut self.worksheets,
            &sheet_name,
            WorksheetXml::default(),
            occupied_paths,
        )?;
        self.append_empty_sheet_state();

        // Store the streamed data for use during save.
        self.streamed_sheets.insert(idx, streamed_data);

        self.rebuild_sheet_index();
        Ok(idx)
    }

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

    /// Set the height of a row in points.
    pub fn set_row_height(&mut self, sheet: &str, row: u32, height: f64) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::row::set_row_height(ws, row, height)
    }

    /// Get the height of a row.
    pub fn get_row_height(&self, sheet: &str, row: u32) -> Result<Option<f64>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::row::get_row_height(ws, row))
    }

    /// Set the visibility of a row.
    pub fn set_row_visible(&mut self, sheet: &str, row: u32, visible: bool) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::row::set_row_visible(ws, row, visible)
    }

    /// Get the visibility of a row. Returns true if visible (not hidden).
    pub fn get_row_visible(&self, sheet: &str, row: u32) -> Result<bool> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::row::get_row_visible(ws, row))
    }

    /// Set the outline level of a row.
    pub fn set_row_outline_level(&mut self, sheet: &str, row: u32, level: u8) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::row::set_row_outline_level(ws, row, level)
    }

    /// Get the outline level of a row. Returns 0 if not set.
    pub fn get_row_outline_level(&self, sheet: &str, row: u32) -> Result<u8> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::row::get_row_outline_level(ws, row))
    }

    /// Set the style for an entire row.
    ///
    /// The `style_id` must be a valid index in cellXfs (returned by `add_style`).
    pub fn set_row_style(&mut self, sheet: &str, row: u32, style_id: u32) -> Result<()> {
        if style_id as usize >= self.stylesheet.cell_xfs.xfs.len() {
            return Err(Error::StyleNotFound { id: style_id });
        }
        let ws = self.worksheet_mut(sheet)?;
        crate::row::set_row_style(ws, row, style_id)
    }

    /// Get the style ID for a row. Returns 0 (default) if not set.
    pub fn get_row_style(&self, sheet: &str, row: u32) -> Result<u32> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::row::get_row_style(ws, row))
    }

    /// Get all rows with their data from a sheet.
    ///
    /// Returns a Vec of `(row_number, Vec<(column_number, CellValue)>)` tuples.
    /// Column numbers are 1-based (A=1, B=2, ...). Only rows that contain at
    /// least one cell are included (sparse).
    #[allow(clippy::type_complexity)]
    pub fn get_rows(&self, sheet: &str) -> Result<Vec<(u32, Vec<(u32, CellValue)>)>> {
        self.get_rows_with_limits(sheet, self.default_traversal_limits())
    }

    /// Gets sparse rows with explicit materialization limits, validated for
    /// the workbook's trust level.
    #[allow(clippy::type_complexity)]
    pub fn get_rows_with_limits(
        &self,
        sheet: &str,
        limits: crate::traversal::TraversalLimits,
    ) -> Result<Vec<(u32, Vec<(u32, CellValue)>)>> {
        let limits = limits.validate_for(self.trust())?;
        let ws = self.worksheet_ref(sheet)?;
        let style_is_date = self.computed_style_is_date();
        crate::row::get_rows_with_limits(ws, &self.sst_runtime, &style_is_date, limits)
    }

    /// Get all columns with their data from a sheet.
    ///
    /// Returns a Vec of `(column_name, Vec<(row_number, CellValue)>)` tuples.
    /// Only columns that have data are included (sparse).
    #[allow(clippy::type_complexity)]
    pub fn get_cols(&self, sheet: &str) -> Result<Vec<(String, Vec<(u32, CellValue)>)>> {
        self.get_cols_with_limits(sheet, self.default_traversal_limits())
    }

    /// Gets sparse columns with explicit materialization limits, validated
    /// for the workbook's trust level.
    #[allow(clippy::type_complexity)]
    pub fn get_cols_with_limits(
        &self,
        sheet: &str,
        limits: crate::traversal::TraversalLimits,
    ) -> Result<Vec<(String, Vec<(u32, CellValue)>)>> {
        let limits = limits.validate_for(self.trust())?;
        let ws = self.worksheet_ref(sheet)?;
        let style_is_date = self.computed_style_is_date();
        crate::col::get_cols_with_limits(ws, &self.sst_runtime, &style_is_date, limits)
    }

    /// Set the width of a column.
    pub fn set_col_width(&mut self, sheet: &str, col: &str, width: f64) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::col::set_col_width(ws, col, width)
    }

    /// Get the width of a column.
    pub fn get_col_width(&self, sheet: &str, col: &str) -> Result<Option<f64>> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::col::get_col_width(ws, col))
    }

    /// Set the visibility of a column.
    pub fn set_col_visible(&mut self, sheet: &str, col: &str, visible: bool) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::col::set_col_visible(ws, col, visible)
    }

    /// Get the visibility of a column. Returns true if visible (not hidden).
    pub fn get_col_visible(&self, sheet: &str, col: &str) -> Result<bool> {
        let ws = self.worksheet_ref(sheet)?;
        crate::col::get_col_visible(ws, col)
    }

    /// Set the outline level of a column.
    pub fn set_col_outline_level(&mut self, sheet: &str, col: &str, level: u8) -> Result<()> {
        let ws = self.worksheet_mut(sheet)?;
        crate::col::set_col_outline_level(ws, col, level)
    }

    /// Get the outline level of a column. Returns 0 if not set.
    pub fn get_col_outline_level(&self, sheet: &str, col: &str) -> Result<u8> {
        let ws = self.worksheet_ref(sheet)?;
        crate::col::get_col_outline_level(ws, col)
    }

    /// Set the style for an entire column.
    ///
    /// The `style_id` must be a valid index in cellXfs (returned by `add_style`).
    pub fn set_col_style(&mut self, sheet: &str, col: &str, style_id: u32) -> Result<()> {
        if style_id as usize >= self.stylesheet.cell_xfs.xfs.len() {
            return Err(Error::StyleNotFound { id: style_id });
        }
        let ws = self.worksheet_mut(sheet)?;
        crate::col::set_col_style(ws, col, style_id)
    }

    /// Get the style ID for a column. Returns 0 (default) if not set.
    pub fn get_col_style(&self, sheet: &str, col: &str) -> Result<u32> {
        let ws = self.worksheet_ref(sheet)?;
        crate::col::get_col_style(ws, col)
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

    /// Reindex per-sheet maps after deleting a sheet.
    pub(crate) fn reindex_sheet_maps_after_delete(&mut self, removed_idx: usize) {
        self.worksheet_rels = self
            .worksheet_rels
            .iter()
            .filter_map(|(idx, rels)| {
                if *idx == removed_idx {
                    None
                } else if *idx > removed_idx {
                    Some((idx - 1, rels.clone()))
                } else {
                    Some((*idx, rels.clone()))
                }
            })
            .collect();

        self.worksheet_drawings = self
            .worksheet_drawings
            .iter()
            .filter_map(|(idx, drawing_idx)| {
                if *idx == removed_idx {
                    None
                } else if *idx > removed_idx {
                    Some((idx - 1, *drawing_idx))
                } else {
                    Some((*idx, *drawing_idx))
                }
            })
            .collect();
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

    /// Lowercased names already used by tables (name and display name),
    /// including deferred table parts, and by defined names. These share one
    /// case-insensitive namespace.
    fn taken_table_names(&self) -> std::collections::HashSet<String> {
        let mut taken = std::collections::HashSet::new();
        for (_, table, _) in &self.tables {
            taken.insert(table.name.to_lowercase());
            taken.insert(table.display_name.to_lowercase());
        }
        if let Some(entries) = self
            .deferred_parts
            .entries(crate::workbook::aux::AuxCategory::Tables)
        {
            for (_, bytes) in entries {
                if let Ok(table) =
                    sheetkit_xml::table::parse_table_xml(&String::from_utf8_lossy(bytes))
                {
                    taken.insert(table.name.to_lowercase());
                    taken.insert(table.display_name.to_lowercase());
                }
            }
        }
        for defined in crate::defined_names::get_all_defined_names(&self.workbook_xml) {
            taken.insert(defined.name.to_lowercase());
        }
        taken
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

    /// Ensure a drawing exists for the given sheet index, creating one if needed.
    /// Returns the drawing index, or the hydration error when the worksheet
    /// cannot be parsed; in that case the workbook is left unchanged.
    pub(crate) fn ensure_drawing_for_sheet(&mut self, sheet_idx: usize) -> Result<usize> {
        if let Some(&idx) = self.worksheet_drawings.get(&sheet_idx) {
            return Ok(idx);
        }

        // A lazily opened worksheet may fail to parse. Hydrate before any
        // state changes so the error leaves the workbook unchanged.
        self.ensure_hydrated(sheet_idx)?;

        let idx = self.drawings.len();
        let drawing_path = self.next_available_part_path("xl/drawings/drawing", ".xml");
        self.drawings.push((drawing_path.clone(), WsDr::default()));
        self.mark_graph_part_dirty(&drawing_path);
        self.worksheet_drawings.insert(sheet_idx, idx);

        // Add drawing reference to the worksheet.
        let ws_rid = self.next_worksheet_rid(sheet_idx);
        self.mark_sheet_dirty(sheet_idx);
        self.worksheets[sheet_idx].1.get_mut().unwrap().drawing = Some(DrawingRef {
            r_id: ws_rid.clone(),
        });

        // Add worksheet->drawing relationship.
        let drawing_rel_target = crate::workbook_paths::relative_relationship_target(
            &self.sheet_part_path(sheet_idx),
            &drawing_path,
        );
        let ws_rels = self
            .worksheet_rels
            .entry(sheet_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        ws_rels.relationships.push(Relationship {
            id: ws_rid,
            rel_type: rel_types::DRAWING.to_string(),
            target: drawing_rel_target,
            target_mode: None,
        });

        // Add content type for the drawing.
        self.content_types.overrides.push(ContentTypeOverride {
            part_name: format!("/{drawing_path}"),
            content_type: mime_types::DRAWING.to_string(),
        });

        Ok(idx)
    }

    /// Every package path in use, plus the ASCII-lowercased form of each so
    /// that allocators can skip case variants of used part names.
    pub(crate) fn occupied_part_paths(&self) -> std::collections::HashSet<String> {
        let mut paths: std::collections::HashSet<String> = self
            .content_types
            .overrides
            .iter()
            .map(|entry| entry.part_name.trim_start_matches('/').to_string())
            .collect();
        paths.extend((0..self.worksheets.len()).map(|idx| self.sheet_part_path(idx)));
        paths.extend(self.charts.iter().map(|(path, _)| path.clone()));
        paths.extend(self.raw_charts.iter().map(|(path, _)| path.clone()));
        paths.extend(self.drawings.iter().map(|(path, _)| path.clone()));
        paths.extend(self.raw_graph_parts.keys().cloned());
        paths.extend(self.images.iter().map(|(path, _)| path.clone()));
        paths.extend(self.tables.iter().map(|(path, _, _)| path.clone()));
        paths.extend(self.pivot_tables.iter().map(|(path, _)| path.clone()));
        paths.extend(self.pivot_cache_defs.iter().map(|(path, _)| path.clone()));
        paths.extend(
            self.pivot_cache_records
                .iter()
                .map(|(path, _)| path.clone()),
        );
        paths.extend(self.slicer_defs.iter().map(|(path, _)| path.clone()));
        paths.extend(self.slicer_caches.iter().map(|(path, _)| path.clone()));
        paths.extend(self.unknown_parts.iter().map(|(path, _)| path.clone()));
        paths.extend(
            self.deferred_parts
                .remaining_parts()
                .map(|(path, _)| path.to_string()),
        );
        let folded: Vec<String> = paths
            .iter()
            .filter(|path| path.bytes().any(|byte| byte.is_ascii_uppercase()))
            .map(|path| path.to_ascii_lowercase())
            .collect();
        paths.extend(folded);
        paths
    }

    pub(crate) fn next_available_part_path(&self, prefix: &str, suffix: &str) -> String {
        let occupied = self.occupied_part_paths();
        next_numbered_part_path(prefix, suffix, &occupied)
    }

    /// Generate the next relationship ID for a worksheet's rels.
    pub(crate) fn next_worksheet_rid(&self, sheet_idx: usize) -> String {
        let existing = self
            .worksheet_rels
            .get(&sheet_idx)
            .map(|r| r.relationships.as_slice())
            .unwrap_or(&[]);
        crate::sheet::next_rid(existing)
    }

    /// Generate the next relationship ID for a drawing's rels.
    pub(crate) fn next_drawing_rid(&self, drawing_idx: usize) -> String {
        let existing = self
            .drawing_rels
            .get(&drawing_idx)
            .map(|r| r.relationships.as_slice())
            .unwrap_or(&[]);
        crate::sheet::next_rid(existing)
    }
}

#[cfg(test)]
#[allow(clippy::approx_constant)]
mod tests {
    use super::*;
    use crate::chart::{ChartSeries, ChartType};
    use crate::image::ImageFormat;
    use crate::workbook::aux::AuxCategory;
    use std::io::Read;
    use tempfile::TempDir;

    fn zip_part(buffer: &[u8], name: &str) -> Vec<u8> {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
        let mut bytes = Vec::new();
        archive
            .by_name(name)
            .unwrap()
            .read_to_end(&mut bytes)
            .unwrap();
        bytes
    }

    fn zip_entry_count(buffer: &[u8], name: &str) -> usize {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
        (0..archive.len())
            .filter(|index| archive.by_index(*index).unwrap().name() == name)
            .count()
    }

    fn assert_package_integrity(bytes: &[u8]) {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let names: Vec<String> = (0..archive.len())
            .map(|index| archive.by_index(index).unwrap().name().to_string())
            .collect();
        let unique_names: std::collections::HashSet<&str> =
            names.iter().map(String::as_str).collect();
        assert_eq!(names.len(), unique_names.len(), "duplicate ZIP entry");

        let mut content_types_xml = String::new();
        archive
            .by_name("[Content_Types].xml")
            .unwrap()
            .read_to_string(&mut content_types_xml)
            .unwrap();
        let content_types: ContentTypes = super::io::xml_from_str(&content_types_xml).unwrap();
        let mut part_names = std::collections::HashSet::new();
        for entry in content_types.overrides {
            assert!(part_names.insert(entry.part_name.clone()));
            let is_unset_document_property = matches!(
                entry.part_name.as_str(),
                "/docProps/core.xml" | "/docProps/app.xml" | "/docProps/custom.xml"
            ) && !unique_names
                .contains(entry.part_name.trim_start_matches('/'));
            if is_unset_document_property {
                continue;
            }
            assert!(
                unique_names.contains(entry.part_name.trim_start_matches('/')),
                "content type target missing: {}",
                entry.part_name
            );
        }

        let rel_paths: Vec<String> = names
            .iter()
            .filter(|name| name.ends_with(".rels"))
            .cloned()
            .collect();
        for rel_path in rel_paths {
            let mut xml = String::new();
            archive
                .by_name(&rel_path)
                .unwrap()
                .read_to_string(&mut xml)
                .unwrap();
            let relationships: Relationships = super::io::xml_from_str(&xml).unwrap();
            let owner = if rel_path == "_rels/.rels" {
                String::new()
            } else {
                let (dir, file) = rel_path.rsplit_once("/_rels/").unwrap();
                format!("{dir}/{}", file.trim_end_matches(".rels"))
            };
            for relationship in relationships.relationships {
                if relationship.target_mode.as_deref() == Some("External") {
                    continue;
                }
                let target = crate::workbook_paths::resolve_relationship_target(
                    &owner,
                    &relationship.target,
                );
                let is_unset_document_property = rel_path == "_rels/.rels"
                    && matches!(
                        relationship.rel_type.as_str(),
                        rel_types::CORE_PROPERTIES
                            | rel_types::EXTENDED_PROPERTIES
                            | rel_types::CUSTOM_PROPERTIES
                    )
                    && !unique_names.contains(target.as_str());
                if is_unset_document_property {
                    continue;
                }
                assert!(
                    unique_names.contains(target.as_str()),
                    "relationship target missing: {rel_path} -> {target}"
                );
            }
        }
    }

    #[test]
    fn test_new_sheet_basic() {
        let mut wb = Workbook::new();
        let idx = wb.new_sheet("Sheet2").unwrap();
        assert_eq!(idx, 1);
        assert_eq!(wb.sheet_names(), vec!["Sheet1", "Sheet2"]);
    }

    #[test]
    fn test_sparse_worksheet_paths_save_with_package_integrity() {
        let mut wb = Workbook::new();
        let first_rid = wb.workbook_xml.sheets.sheets[0].r_id.clone();
        wb.workbook_rels
            .relationships
            .iter_mut()
            .find(|relationship| relationship.id == first_rid)
            .unwrap()
            .target = "worksheets/sheet2.xml".to_string();
        let worksheet_override = wb
            .content_types
            .overrides
            .iter_mut()
            .find(|entry| entry.content_type == mime_types::WORKSHEET)
            .unwrap();
        worksheet_override.part_name = "/xl/worksheets/sheet2.xml".to_string();

        wb.new_sheet("Added").unwrap();
        assert_eq!(wb.sheet_part_path(0), "xl/worksheets/sheet2.xml");
        assert_eq!(wb.sheet_part_path(1), "xl/worksheets/sheet1.xml");
        let bytes = wb.save_to_buffer().unwrap();
        assert_package_integrity(&bytes);
    }

    #[test]
    fn test_new_sheet_skips_unknown_worksheet_path_collision() {
        let mut wb = Workbook::new();
        let first_rid = wb.workbook_xml.sheets.sheets[0].r_id.clone();
        wb.workbook_rels
            .relationships
            .iter_mut()
            .find(|relationship| relationship.id == first_rid)
            .unwrap()
            .target = "worksheets/sheet9.xml".to_string();
        wb.content_types
            .overrides
            .iter_mut()
            .find(|entry| entry.content_type == mime_types::WORKSHEET)
            .unwrap()
            .part_name = "/xl/worksheets/sheet9.xml".to_string();
        wb.unknown_parts
            .push(("xl/worksheets/sheet1.xml".to_string(), b"reserved".to_vec()));

        wb.new_sheet("Added").unwrap();

        assert_eq!(wb.sheet_part_path(1), "xl/worksheets/sheet2.xml");
    }

    #[test]
    fn test_new_sheet_duplicate_returns_error() {
        let mut wb = Workbook::new();
        let result = wb.new_sheet("Sheet1");
        assert!(result.is_err());
        assert!(matches!(
            result.unwrap_err(),
            Error::SheetAlreadyExists { .. }
        ));
    }

    #[test]
    fn test_new_sheet_invalid_name_returns_error() {
        let mut wb = Workbook::new();
        let result = wb.new_sheet("Bad/Name");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::InvalidSheetName(_)));
    }

    #[test]
    fn test_delete_sheet_basic() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.delete_sheet("Sheet1").unwrap();
        assert_eq!(wb.sheet_names(), vec!["Sheet2"]);
    }

    #[test]
    fn test_delete_sheet_keeps_parallel_vecs_in_sync() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.new_sheet("Sheet3").unwrap();

        // Add comments to Sheet2 (middle sheet).
        wb.add_comment(
            "Sheet2",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Test".to_string(),
                text: "note".to_string(),
            },
        )
        .unwrap();

        // Delete the middle sheet and verify no panic.
        wb.delete_sheet("Sheet2").unwrap();
        assert_eq!(wb.sheet_names(), vec!["Sheet1", "Sheet3"]);

        // After deletion, adding a comment to Sheet3 (now index 1)
        // should work without index mismatch.
        wb.add_comment(
            "Sheet3",
            &crate::comment::CommentConfig {
                cell: "B2".to_string(),
                author: "Test".to_string(),
                text: "note2".to_string(),
            },
        )
        .unwrap();
    }

    #[test]
    fn test_delete_sheet_reindexes_local_names_and_all_active_tabs() {
        use sheetkit_xml::workbook::{DefinedName, DefinedNames};

        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.new_sheet("Sheet3").unwrap();
        wb.set_defined_name("OnFirst", "Sheet1!$A$1", Some("Sheet1"), None)
            .unwrap();
        wb.set_defined_name("OnSecond", "Sheet2!$A$1", Some("Sheet2"), None)
            .unwrap();
        wb.set_defined_name("OnThird", "Sheet3!$A$1", Some("Sheet3"), None)
            .unwrap();
        wb.workbook_xml
            .defined_names
            .get_or_insert_with(|| DefinedNames {
                defined_names: vec![],
            })
            .defined_names
            .push(DefinedName {
                name: "Global".to_string(),
                local_sheet_id: None,
                comment: None,
                hidden: None,
                value: "Sheet3!$B$2".to_string(),
            });
        let views = wb.workbook_xml.book_views.as_mut().unwrap();
        let mut extra_view = views.workbook_views[0].clone();
        views.workbook_views[0].active_tab = Some(1);
        extra_view.active_tab = Some(99);
        views.workbook_views.push(extra_view);

        wb.delete_sheet("Sheet2").unwrap();

        let names = wb.workbook_xml.defined_names.as_ref().unwrap();
        assert!(names
            .defined_names
            .iter()
            .all(|name| name.name != "OnSecond"));
        assert_eq!(
            names
                .defined_names
                .iter()
                .find(|name| name.name == "OnThird")
                .unwrap()
                .local_sheet_id,
            Some(1)
        );
        assert_eq!(
            wb.workbook_xml
                .book_views
                .as_ref()
                .unwrap()
                .workbook_views
                .iter()
                .map(|view| view.active_tab)
                .collect::<Vec<_>>(),
            vec![Some(1), Some(1)]
        );
    }

    #[test]
    fn test_delete_last_sheet_returns_error() {
        let mut wb = Workbook::new();
        let result = wb.delete_sheet("Sheet1");
        assert!(result.is_err());
    }

    #[test]
    fn test_delete_nonexistent_sheet_returns_error() {
        let mut wb = Workbook::new();
        let result = wb.delete_sheet("NoSuchSheet");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_set_sheet_name_basic() {
        let mut wb = Workbook::new();
        wb.set_sheet_name("Sheet1", "Renamed").unwrap();
        assert_eq!(wb.sheet_names(), vec!["Renamed"]);
    }

    #[test]
    fn test_set_sheet_name_to_existing_returns_error() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        let result = wb.set_sheet_name("Sheet1", "Sheet2");
        assert!(result.is_err());
        assert!(matches!(
            result.unwrap_err(),
            Error::SheetAlreadyExists { .. }
        ));
    }

    #[test]
    fn test_copy_sheet_basic() {
        let mut wb = Workbook::new();
        let idx = wb.copy_sheet("Sheet1", "Sheet1 Copy").unwrap();
        assert_eq!(idx, 1);
        assert_eq!(wb.sheet_names(), vec!["Sheet1", "Sheet1 Copy"]);
    }

    #[test]
    fn test_copy_sheet_clones_mixed_relationship_graph_and_roundtrips() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        use crate::hyperlink::HyperlinkType;
        use crate::table::{TableColumn, TableConfig};

        let mut wb = Workbook::new();
        wb.set_cell_hyperlink(
            "Sheet1",
            "A1",
            HyperlinkType::External("https://example.com/source".to_string()),
            Some("Source"),
            None,
        )
        .unwrap();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "B2".to_string(),
                author: "Author".to_string(),
                text: "Copied note".to_string(),
            },
        )
        .unwrap();
        wb.add_threaded_comment(
            "Sheet1",
            "C3",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Author".to_string(),
                text: "Copied thread".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
        wb.add_form_control(
            "Sheet1",
            crate::control::FormControlConfig::button("D4", "Copied control"),
        )
        .unwrap();
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "SourceTable".to_string(),
                display_name: "SourceTable".to_string(),
                range: "A1:B3".to_string(),
                columns: vec![
                    TableColumn {
                        name: "Name".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..TableConfig::default()
            },
        )
        .unwrap();
        wb.add_chart(
            "Sheet1",
            "E1",
            "L10",
            &ChartConfig {
                chart_type: ChartType::Line,
                title: None,
                series: vec![ChartSeries {
                    name: "Series".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();

        let source = wb.save_to_buffer().unwrap();
        let mut wb = Workbook::open_from_buffer(&source).unwrap();

        wb.copy_sheet("Sheet1", "Copied").unwrap();

        let copied_link = wb.get_cell_hyperlink("Copied", "A1").unwrap().unwrap();
        assert_eq!(
            copied_link.link_type,
            HyperlinkType::External("https://example.com/source".to_string())
        );
        assert_eq!(wb.get_comments("Copied").unwrap().len(), 1);
        assert_eq!(wb.get_threaded_comments("Copied").unwrap().len(), 1);
        assert_eq!(wb.get_form_controls("Copied").unwrap().len(), 1);
        let copied_tables = wb.get_tables("Copied").unwrap();
        assert_eq!(copied_tables.len(), 1);
        assert_ne!(copied_tables[0].name, "SourceTable");
        assert_eq!(wb.drawings.len(), 2);
        assert_eq!(wb.charts.len() + wb.raw_charts.len(), 2);

        wb.delete_sheet("Sheet1").unwrap();
        let bytes = wb.save_to_buffer().unwrap();
        assert_package_integrity(&bytes);
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes.clone())).unwrap();
        let names: Vec<String> = (0..archive.len())
            .map(|index| archive.by_index(index).unwrap().name().to_string())
            .collect();
        let unique_names: std::collections::HashSet<&str> =
            names.iter().map(String::as_str).collect();
        assert_eq!(names.len(), unique_names.len());
        assert_eq!(
            names
                .iter()
                .filter(|name| name.starts_with("xl/charts/chart"))
                .count(),
            1
        );
        let mut reopened = Workbook::open_from_buffer(&bytes).unwrap();
        assert_eq!(reopened.sheet_names(), vec!["Copied"]);
        assert!(reopened
            .get_cell_hyperlink("Copied", "A1")
            .unwrap()
            .is_some());
        assert_eq!(reopened.get_comments("Copied").unwrap().len(), 1);
        assert_eq!(reopened.get_threaded_comments("Copied").unwrap().len(), 1);
        assert_eq!(reopened.get_form_controls("Copied").unwrap().len(), 1);
        assert_eq!(reopened.get_tables("Copied").unwrap().len(), 1);
    }

    #[test]
    fn test_delete_sheet_retargets_threaded_comments_by_surviving_sheet() {
        let mut wb = Workbook::new();
        wb.new_sheet("Second").unwrap();
        wb.new_sheet("Third").unwrap();
        for (sheet, text) in [("Second", "Second thread"), ("Third", "Third thread")] {
            wb.add_threaded_comment(
                sheet,
                "A1",
                &crate::threaded_comment::ThreadedCommentInput {
                    author: "Author".to_string(),
                    text: text.to_string(),
                    parent_id: None,
                },
            )
            .unwrap();
        }

        wb.delete_sheet("Sheet1").unwrap();
        let bytes = wb.save_to_buffer().unwrap();
        let reopened = Workbook::open_from_buffer(&bytes).unwrap();

        assert_eq!(
            reopened.get_threaded_comments("Second").unwrap()[0].text,
            "Second thread"
        );
        assert_eq!(
            reopened.get_threaded_comments("Third").unwrap()[0].text,
            "Third thread"
        );
    }

    #[test]
    fn test_delete_last_threaded_sheet_removes_person_and_comment_parts() {
        let mut wb = Workbook::new();
        wb.new_sheet("Survivor").unwrap();
        wb.add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Author".to_string(),
                text: "Removed thread".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

        wb.delete_sheet("Sheet1").unwrap();
        let bytes = wb.save_to_buffer().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes.clone())).unwrap();
        let names: Vec<String> = (0..archive.len())
            .map(|index| archive.by_index(index).unwrap().name().to_string())
            .collect();
        assert!(!names
            .iter()
            .any(|name| name.starts_with("xl/threadedComments/")));
        assert!(!names.iter().any(|name| name == "xl/persons/person.xml"));

        let reopened = Workbook::open_from_buffer(&bytes).unwrap();
        assert!(!reopened
            .workbook_rels
            .relationships
            .iter()
            .any(|relationship| {
                relationship.rel_type == sheetkit_xml::threaded_comment::REL_TYPE_PERSON
            }));
        assert!(!reopened.content_types.overrides.iter().any(|entry| {
            entry.content_type == sheetkit_xml::threaded_comment::THREADED_COMMENTS_CONTENT_TYPE
                || entry.content_type == sheetkit_xml::threaded_comment::PERSON_LIST_CONTENT_TYPE
        }));
    }

    #[test]
    fn test_untouched_lazy_threaded_comments_survive_save() {
        let mut wb = Workbook::new();
        wb.add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Author".to_string(),
                text: "Deferred thread".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
        let original = wb.save_to_buffer().unwrap();
        let options = OpenOptions::new().read_mode(ReadMode::Lazy);
        let lazy = Workbook::open_from_buffer_with_options(&original, &options).unwrap();

        let saved = lazy.save_to_buffer().unwrap();
        let reopened = Workbook::open_from_buffer(&saved).unwrap();

        let comments = reopened.get_threaded_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        assert_eq!(comments[0].text, "Deferred thread");
        assert_eq!(reopened.get_persons().len(), 1);
    }

    #[test]
    fn test_copy_sheet_rejects_unsupported_relationship_atomically() {
        let mut wb = Workbook::new();
        wb.worksheet_rels.insert(
            0,
            Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![Relationship {
                    id: "rId1".to_string(),
                    rel_type: rel_types::PRINTER_SETTINGS.to_string(),
                    target: "../printerSettings/printerSettings1.bin".to_string(),
                    target_mode: None,
                }],
            },
        );
        let before_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
        let before_sheet_count = wb.workbook_xml.sheets.sheets.len();

        let error = wb.copy_sheet("Sheet1", "Copied").unwrap_err();

        assert!(matches!(error, Error::InvalidArgument(_)));
        assert_eq!(
            wb.sheet_names(),
            before_names.iter().map(String::as_str).collect::<Vec<_>>()
        );
        assert_eq!(wb.workbook_xml.sheets.sheets.len(), before_sheet_count);
    }

    fn assert_copy_rejected_without_mutation(mut wb: Workbook) {
        let before_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
        assert!(matches!(
            wb.copy_sheet("Sheet1", "Copied"),
            Err(Error::InvalidArgument(_))
        ));
        assert_eq!(
            wb.sheet_names(),
            before_names.iter().map(String::as_str).collect::<Vec<_>>()
        );
    }

    #[test]
    fn test_copy_sheet_rejects_unresolved_supported_relationships() {
        let relationship = |rel_type: &str, target: &str| Relationship {
            id: "rId99".to_string(),
            rel_type: rel_type.to_string(),
            target: target.to_string(),
            target_mode: None,
        };

        let mut comments = Workbook::new();
        comments
            .add_comment(
                "Sheet1",
                &crate::comment::CommentConfig {
                    cell: "A1".to_string(),
                    author: "Author".to_string(),
                    text: "Note".to_string(),
                },
            )
            .unwrap();
        comments
            .worksheet_rels
            .entry(0)
            .or_insert_with(crate::workbook_paths::default_relationships)
            .relationships
            .push(relationship(rel_types::COMMENTS, "../comments99.xml"));
        assert_copy_rejected_without_mutation(comments);

        let mut vml = Workbook::new();
        vml.sheet_vml[0] = Some(b"<xml/>".to_vec());
        vml.worksheet_rels
            .entry(0)
            .or_insert_with(crate::workbook_paths::default_relationships)
            .relationships
            .push(relationship(
                rel_types::VML_DRAWING,
                "../drawings/vmlDrawing99.vml",
            ));
        assert_copy_rejected_without_mutation(vml);

        let mut table = Workbook::new();
        table
            .worksheet_rels
            .entry(0)
            .or_insert_with(crate::workbook_paths::default_relationships)
            .relationships
            .push(relationship(rel_types::TABLE, "../tables/table99.xml"));
        assert_copy_rejected_without_mutation(table);

        let mut threaded = Workbook::new();
        threaded
            .add_threaded_comment(
                "Sheet1",
                "A1",
                &crate::threaded_comment::ThreadedCommentInput {
                    author: "Author".to_string(),
                    text: "Thread".to_string(),
                    parent_id: None,
                },
            )
            .unwrap();
        threaded
            .worksheet_rels
            .entry(0)
            .or_insert_with(crate::workbook_paths::default_relationships)
            .relationships
            .push(relationship(
                sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT,
                "../threadedComments/threadedComment99.xml",
            ));
        assert_copy_rejected_without_mutation(threaded);
    }

    #[test]
    fn test_copy_sheet_rejects_missing_drawing_relationships_and_rids() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let config = ChartConfig {
            chart_type: ChartType::Line,
            title: None,
            series: vec![ChartSeries {
                name: "Series".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        };

        let mut missing_rels = Workbook::new();
        missing_rels
            .add_chart("Sheet1", "E1", "L10", &config)
            .unwrap();
        missing_rels.drawing_rels.clear();
        assert_copy_rejected_without_mutation(missing_rels);

        let mut missing_rid = Workbook::new();
        missing_rid
            .add_chart("Sheet1", "E1", "L10", &config)
            .unwrap();
        missing_rid.drawings[0].1.two_cell_anchors[0]
            .graphic_frame
            .as_mut()
            .unwrap()
            .graphic
            .graphic_data
            .chart
            .r_id = "missing".to_string();
        assert_copy_rejected_without_mutation(missing_rid);
    }

    #[test]
    fn test_copy_sheet_rejects_unresolved_worksheet_rids_atomically() {
        let mut drawing = Workbook::new();
        drawing.worksheets[0].1.get_mut().unwrap().drawing =
            Some(sheetkit_xml::worksheet::DrawingRef {
                r_id: "missingDrawing".to_string(),
            });
        assert_copy_rejected_without_mutation(drawing);

        let mut legacy = Workbook::new();
        legacy.worksheets[0].1.get_mut().unwrap().legacy_drawing =
            Some(sheetkit_xml::worksheet::LegacyDrawingRef {
                r_id: "missingLegacy".to_string(),
            });
        assert_copy_rejected_without_mutation(legacy);

        let mut hyperlink = Workbook::new();
        hyperlink.worksheets[0].1.get_mut().unwrap().hyperlinks =
            Some(sheetkit_xml::worksheet::Hyperlinks {
                hyperlinks: vec![sheetkit_xml::worksheet::Hyperlink {
                    reference: "A1".to_string(),
                    r_id: Some("missingHyperlink".to_string()),
                    location: None,
                    display: None,
                    tooltip: None,
                }],
            });
        assert_copy_rejected_without_mutation(hyperlink);

        let mut table = Workbook::new();
        table.worksheets[0].1.get_mut().unwrap().table_parts =
            Some(sheetkit_xml::worksheet::TableParts {
                count: Some(1),
                table_parts: vec![sheetkit_xml::worksheet::TablePart {
                    r_id: "missingTable".to_string(),
                }],
            });
        assert_copy_rejected_without_mutation(table);

        let mut page_setup = Workbook::new();
        page_setup.worksheets[0].1.get_mut().unwrap().page_setup =
            Some(sheetkit_xml::worksheet::PageSetup {
                paper_size: None,
                orientation: None,
                scale: None,
                fit_to_width: None,
                fit_to_height: None,
                first_page_number: None,
                horizontal_dpi: None,
                vertical_dpi: None,
                r_id: Some("missingPrinter".to_string()),
            });
        assert_copy_rejected_without_mutation(page_setup);
    }

    #[test]
    fn test_copy_sheet_clones_image_and_source_delete_keeps_copy() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 32,
                height_px: 32,
            },
        )
        .unwrap();

        wb.copy_sheet("Sheet1", "Copied").unwrap();
        assert_eq!(wb.images.len(), 2);
        assert_ne!(wb.images[0].0, wb.images[1].0);
        assert_eq!(wb.images[0].1, wb.images[1].1);

        wb.delete_sheet("Sheet1").unwrap();
        assert_eq!(wb.images.len(), 1);
        let bytes = wb.save_to_buffer().unwrap();
        assert_package_integrity(&bytes);
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes.clone())).unwrap();
        let media_count = (0..archive.len())
            .filter(|index| {
                archive
                    .by_index(*index)
                    .unwrap()
                    .name()
                    .starts_with("xl/media/")
            })
            .count();
        assert_eq!(media_count, 1);
        Workbook::open_from_buffer(&bytes).unwrap();
    }

    #[test]
    fn test_delete_sheet_retains_image_referenced_by_surviving_drawing() {
        use crate::image::{ImageConfig, ImageFormat};
        let config = ImageConfig {
            data: vec![0x89, 0x50, 0x4e, 0x47],
            format: ImageFormat::Png,
            from_cell: "B2".to_string(),
            width_px: 32,
            height_px: 32,
        };
        let mut wb = Workbook::new();
        wb.add_image("Sheet1", &config).unwrap();
        wb.new_sheet("Survivor").unwrap();
        wb.add_image("Survivor", &config).unwrap();
        let shared_image_path = wb.images[0].0.clone();
        let survivor_drawing_idx = wb.worksheet_drawings[&1];
        let survivor_drawing_path = wb.drawings[survivor_drawing_idx].0.clone();
        wb.drawing_rels
            .get_mut(&survivor_drawing_idx)
            .unwrap()
            .relationships[0]
            .target = crate::workbook_paths::relative_relationship_target(
            &survivor_drawing_path,
            &shared_image_path,
        );
        wb.images.remove(1);

        wb.delete_sheet("Sheet1").unwrap();

        assert_eq!(wb.images.len(), 1);
        assert_eq!(wb.images[0].0, shared_image_path);
        let bytes = wb.save_to_buffer().unwrap();
        assert_package_integrity(&bytes);
    }

    #[test]
    fn test_copy_sheet_remaps_threaded_reply_ids() {
        let mut wb = Workbook::new();
        let root_id = wb
            .add_threaded_comment(
                "Sheet1",
                "A1",
                &crate::threaded_comment::ThreadedCommentInput {
                    author: "Author".to_string(),
                    text: "Root".to_string(),
                    parent_id: None,
                },
            )
            .unwrap();
        wb.add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Author".to_string(),
                text: "Reply".to_string(),
                parent_id: Some(root_id),
            },
        )
        .unwrap();

        wb.copy_sheet("Sheet1", "Copied").unwrap();
        let source = wb.sheet_threaded_comments[0].as_ref().unwrap();
        let copied = wb.sheet_threaded_comments[1].as_ref().unwrap();
        let source_ids: std::collections::HashSet<&str> = source
            .comments
            .iter()
            .map(|comment| comment.id.as_str())
            .collect();
        assert!(copied
            .comments
            .iter()
            .all(|comment| !source_ids.contains(comment.id.as_str())));
        assert_eq!(
            copied.comments[1].parent_id.as_deref(),
            Some(copied.comments[0].id.as_str())
        );
        assert_eq!(source.comments[0].person_id, copied.comments[0].person_id);
    }

    #[test]
    fn test_copy_sheet_table_id_overflow_is_atomic() {
        use crate::table::{TableColumn, TableConfig};
        let mut wb = Workbook::new();
        wb.add_table(
            "Sheet1",
            &TableConfig {
                name: "AtLimit".to_string(),
                display_name: "AtLimit".to_string(),
                range: "A1:A2".to_string(),
                columns: vec![TableColumn {
                    name: "Value".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                ..TableConfig::default()
            },
        )
        .unwrap();
        wb.tables[0].1.id = u32::MAX;
        assert_copy_rejected_without_mutation(wb);
    }

    #[test]
    fn test_delete_sheet_rejects_pivot_and_slicer_closure_atomically() {
        use crate::workbook::aux::AuxCategory;
        for rel_type in [rel_types::PIVOT_TABLE, rel_types::SLICER] {
            let mut wb = Workbook::new();
            wb.new_sheet("Survivor").unwrap();
            wb.worksheet_rels.insert(
                0,
                Relationships {
                    xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                    relationships: vec![Relationship {
                        id: "rId1".to_string(),
                        rel_type: rel_type.to_string(),
                        target: "../unsupported/part1.xml".to_string(),
                        target_mode: None,
                    }],
                },
            );
            wb.deferred_parts.insert(
                "xl/pivotTables/pivotTable1.xml".to_string(),
                b"deferred".to_vec(),
            );
            assert!(matches!(
                wb.delete_sheet("Sheet1"),
                Err(Error::InvalidArgument(_))
            ));
            assert_eq!(wb.sheet_names(), vec!["Sheet1", "Survivor"]);
            assert!(wb.deferred_parts.has_category(AuxCategory::PivotTables));
        }
    }

    #[test]
    fn test_copy_sheet_skips_unknown_part_path_collisions() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};

        let mut wb = Workbook::new();
        wb.add_chart(
            "Sheet1",
            "E1",
            "L10",
            &ChartConfig {
                chart_type: ChartType::Line,
                title: None,
                series: vec![ChartSeries {
                    name: "Series".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
        wb.unknown_parts.extend([
            ("xl/drawings/drawing2.xml".to_string(), b"opaque".to_vec()),
            ("xl/charts/chart2.xml".to_string(), b"opaque".to_vec()),
        ]);

        wb.copy_sheet("Sheet1", "Copied").unwrap();

        assert!(wb
            .drawings
            .iter()
            .any(|(path, _)| path == "xl/drawings/drawing3.xml"));
        assert!(wb
            .charts
            .iter()
            .any(|(path, _)| path == "xl/charts/chart3.xml"));
    }

    #[test]
    fn test_normal_drawing_chart_and_image_allocation_skips_reserved_paths() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        wb.unknown_parts.extend([
            ("xl/drawings/drawing1.xml".to_string(), b"opaque".to_vec()),
            ("xl/charts/chart1.xml".to_string(), b"opaque".to_vec()),
            ("xl/media/image1.png".to_string(), b"opaque".to_vec()),
        ]);
        wb.content_types.overrides.extend([
            ContentTypeOverride {
                part_name: "/xl/drawings/drawing2.xml".to_string(),
                content_type: mime_types::DRAWING.to_string(),
            },
            ContentTypeOverride {
                part_name: "/xl/charts/chart2.xml".to_string(),
                content_type: mime_types::CHART.to_string(),
            },
        ]);
        wb.add_chart(
            "Sheet1",
            "E1",
            "L10",
            &ChartConfig {
                chart_type: ChartType::Line,
                title: None,
                series: vec![ChartSeries {
                    name: "Series".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 32,
                height_px: 32,
            },
        )
        .unwrap();

        assert_eq!(wb.drawings[0].0, "xl/drawings/drawing3.xml");
        assert_eq!(wb.charts[0].0, "xl/charts/chart3.xml");
        assert_eq!(wb.images[0].0, "xl/media/image2.png");
    }

    #[test]
    fn test_save_allocates_comments_beside_unknown_part_without_dropping_it() {
        let mut wb = Workbook::new();
        wb.unknown_parts
            .push(("xl/comments1.xml".to_string(), b"opaque".to_vec()));
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Note".to_string(),
            },
        )
        .unwrap();

        let saved = wb.save_to_buffer().unwrap();
        assert_eq!(zip_part(&saved, "xl/comments1.xml"), b"opaque");
        assert!(String::from_utf8(zip_part(&saved, "xl/comments2.xml"))
            .unwrap()
            .contains("Note"));
        assert_eq!(wb.unknown_parts[0].0, "xl/comments1.xml");
        assert_eq!(wb.unknown_parts[0].1, b"opaque");
    }

    #[test]
    fn test_save_rejects_relationship_part_collision_before_writing() {
        use crate::hyperlink::HyperlinkType;
        let mut wb = Workbook::new();
        wb.set_cell_hyperlink(
            "Sheet1",
            "A1",
            HyperlinkType::External("https://example.com".to_string()),
            None,
            None,
        )
        .unwrap();
        let rel_path = crate::workbook_paths::relationship_part_path(&wb.sheet_part_path(0));
        wb.unknown_parts
            .push((rel_path.clone(), b"preserved relationships".to_vec()));

        assert!(matches!(
            wb.save_to_buffer(),
            Err(Error::InvalidArgument(_))
        ));
        assert_eq!(wb.unknown_parts[0].0, rel_path);
        assert_eq!(wb.unknown_parts[0].1, b"preserved relationships");

        wb.unknown_parts.clear();
        let bytes = wb.save_to_buffer().unwrap();
        assert_package_integrity(&bytes);
    }

    #[test]
    fn test_delete_sheet_rejects_malformed_deferred_lifecycle_part_atomically() {
        use crate::workbook::aux::AuxCategory;

        let mut wb = Workbook::new();
        wb.new_sheet("Survivor").unwrap();
        wb.worksheet_rels.insert(
            0,
            Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![Relationship {
                    id: "rId1".to_string(),
                    rel_type: rel_types::COMMENTS.to_string(),
                    target: "../comments1.xml".to_string(),
                    target_mode: None,
                }],
            },
        );
        assert!(wb.deferred_parts.insert(
            "xl/comments1.xml".to_string(),
            b"<comments><broken>".to_vec(),
        ));
        assert!(wb.deferred_parts.has_category(AuxCategory::Comments));
        let before_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();

        let error = wb.delete_sheet("Sheet1").unwrap_err();

        assert!(matches!(error, Error::XmlDeserialize(_)));
        assert_eq!(
            wb.sheet_names(),
            before_names.iter().map(String::as_str).collect::<Vec<_>>()
        );
        assert!(wb.deferred_parts.has_category(AuxCategory::Comments));
    }

    #[test]
    fn test_get_sheet_index() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        assert_eq!(wb.get_sheet_index("Sheet1"), Some(0));
        assert_eq!(wb.get_sheet_index("Sheet2"), Some(1));
        assert_eq!(wb.get_sheet_index("Nonexistent"), None);
    }

    #[test]
    fn test_get_active_sheet_default() {
        let wb = Workbook::new();
        assert_eq!(wb.get_active_sheet(), "Sheet1");
    }

    #[test]
    fn test_get_active_sheet_is_safe_for_empty_workbook() {
        let mut wb = Workbook::new();
        wb.worksheets.clear();

        assert_eq!(wb.get_active_sheet(), "");
    }

    #[test]
    fn test_set_active_sheet() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.set_active_sheet("Sheet2").unwrap();
        assert_eq!(wb.get_active_sheet(), "Sheet2");
    }

    #[test]
    fn test_set_active_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.set_active_sheet("NoSuchSheet");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_sheet_management_roundtrip_save_open() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("sheet_mgmt.xlsx");

        let mut wb = Workbook::new();
        wb.new_sheet("Data").unwrap();
        wb.new_sheet("Summary").unwrap();
        wb.set_sheet_name("Sheet1", "Overview").unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(wb2.sheet_names(), vec!["Overview", "Data", "Summary"]);
    }

    #[test]
    fn test_workbook_insert_rows() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "stay").unwrap();
        wb.set_cell_value("Sheet1", "A2", "shift").unwrap();
        wb.insert_rows("Sheet1", 2, 1).unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("stay".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "A3").unwrap(),
            CellValue::String("shift".to_string())
        );
        assert_eq!(wb.get_cell_value("Sheet1", "A2").unwrap(), CellValue::Empty);
    }

    #[test]
    fn test_zero_count_structural_edits_leave_lazy_sheet_clean() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("zero_count_structural_edit.xlsx");
        Workbook::new().save(&path).unwrap();

        let mut wb = Workbook::open(&path).unwrap();
        assert!(!wb.is_sheet_dirty(0));

        wb.insert_rows("Sheet1", 1, 0).unwrap();
        wb.insert_cols("Sheet1", "A", 0).unwrap();

        assert!(!wb.is_sheet_dirty(0));
    }

    #[test]
    fn test_workbook_insert_rows_updates_formula_and_ranges() {
        let mut wb = Workbook::new();
        wb.set_cell_value(
            "Sheet1",
            "C1",
            CellValue::Formula {
                expr: "SUM(A2:B2)".to_string(),
                result: None,
            },
        )
        .unwrap();
        wb.add_data_validation(
            "Sheet1",
            &crate::validation::DataValidationConfig::whole_number("A2:A5", 1, 9),
        )
        .unwrap();
        wb.set_auto_filter("Sheet1", "A2:B10").unwrap();
        wb.merge_cells("Sheet1", "A2", "B3").unwrap();

        wb.insert_rows("Sheet1", 2, 1).unwrap();

        match wb.get_cell_value("Sheet1", "C1").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(A3:B3)"),
            other => panic!("expected formula, got {other:?}"),
        }

        let validations = wb.get_data_validations("Sheet1").unwrap();
        assert_eq!(validations.len(), 1);
        assert_eq!(validations[0].sqref, "A3:A6");

        let merges = wb.get_merge_cells("Sheet1").unwrap();
        assert_eq!(merges, vec!["A3:B4".to_string()]);

        let ws = wb.worksheet_ref("Sheet1").unwrap();
        assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A3:B11");
    }

    #[test]
    fn test_structural_edit_updates_target_references_workbook_wide() {
        let mut wb = Workbook::new();
        wb.new_sheet("Other").unwrap();
        wb.new_sheet("다른 시트").unwrap();
        wb.set_cell_formula(
            "Other",
            "C1",
            "sheet1!A2+'다른 시트'!A2+A2+\"A2\"+LOG10(A2)",
        )
        .unwrap();
        wb.set_defined_name("BookRange", "Sheet1!$A$2:$A$3", None, None)
            .unwrap();
        wb.set_defined_name("LocalRange", "$A$2:$A$3", Some("Sheet1"), None)
            .unwrap();
        wb.set_defined_name("OtherRange", "$A$2:$A$3+Sheet1!A2", Some("Other"), None)
            .unwrap();
        wb.add_sparkline(
            "Other",
            &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
        )
        .unwrap();
        wb.add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "ShiftedTable".into(),
                display_name: "ShiftedTable".into(),
                range: "A2:B4".into(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "First".into(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "Second".into(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..Default::default()
            },
        )
        .unwrap();
        wb.set_cell_formula("Sheet1", "A2", "A2").unwrap();

        {
            let ws = wb.worksheet_mut("Sheet1").unwrap();
            let formula = ws.sheet_data.rows[0].cells[0].f.as_mut().unwrap();
            formula.t = Some("shared".into());
            formula.reference = Some("A2:B2".into());
            formula.si = Some(0);
        }

        wb.insert_rows("Sheet1", 2, 1).unwrap();

        match wb.get_cell_value("Other", "C1").unwrap() {
            CellValue::Formula { expr, .. } => {
                assert_eq!(expr, "sheet1!A3+'다른 시트'!A2+A2+\"A2\"+LOG10(A2)");
            }
            value => panic!("expected formula, got {value:?}"),
        }
        assert_eq!(
            wb.get_defined_name("BookRange", None)
                .unwrap()
                .unwrap()
                .value,
            "Sheet1!$A$3:$A$4"
        );
        assert_eq!(
            wb.get_defined_name("LocalRange", Some("Sheet1"))
                .unwrap()
                .unwrap()
                .value,
            "$A$3:$A$4"
        );
        assert_eq!(
            wb.get_defined_name("OtherRange", Some("Other"))
                .unwrap()
                .unwrap()
                .value,
            "$A$2:$A$3+Sheet1!A3"
        );
        assert_eq!(
            wb.get_sparklines("Other").unwrap()[0].data_range,
            "Sheet1!A3:A4"
        );
        assert_eq!(wb.get_sparklines("Other").unwrap()[0].location, "B2");
        let shared = wb.worksheet_ref("Sheet1").unwrap().sheet_data.rows[0].cells[0]
            .f
            .as_ref()
            .unwrap();
        assert_eq!(shared.reference.as_deref(), Some("A3:B3"));
        assert_eq!(wb.get_tables("Sheet1").unwrap()[0].range, "A3:B5");
        assert_eq!(
            wb.tables[0].1.auto_filter.as_ref().unwrap().reference,
            "A3:B5"
        );
    }

    #[test]
    fn lazy_sparklines_are_materialized_for_copy_and_structural_edits() {
        let mut source = Workbook::new();
        source
            .add_sparkline(
                "Sheet1",
                &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
            )
            .unwrap();
        let bytes = source.save_to_buffer().unwrap();
        let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();

        workbook.copy_sheet("Sheet1", "Copy").unwrap();
        assert_eq!(workbook.get_sparklines("Copy").unwrap().len(), 1);

        workbook.insert_rows("Sheet1", 2, 1).unwrap();
        let original = workbook.get_sparklines("Sheet1").unwrap();
        assert_eq!(original[0].data_range, "Sheet1!A3:A4");
        assert_eq!(original[0].location, "B3");
        let copied = workbook.get_sparklines("Copy").unwrap();
        assert_eq!(copied[0].data_range, "Sheet1!A3:A4");
        assert_eq!(copied[0].location, "B2");
    }

    #[test]
    fn structural_edit_targets_sparkline_elements_not_matching_cell_references() {
        let mut source = Workbook::new();
        source.set_cell_value("Sheet1", "B2", 42).unwrap();
        source
            .add_sparkline(
                "Sheet1",
                &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
            )
            .unwrap();
        let bytes = source.save_to_buffer().unwrap();
        let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();

        workbook.insert_rows("Sheet1", 2, 1).unwrap();

        assert_eq!(
            workbook.get_cell_value("Sheet1", "B3").unwrap(),
            CellValue::Number(42.0)
        );
        let sparklines = workbook.get_sparklines("Sheet1").unwrap();
        assert_eq!(sparklines[0].data_range, "Sheet1!A3:A4");
        assert_eq!(sparklines[0].location, "B3");
    }

    #[test]
    fn structural_edit_shifts_sparklines_that_share_a_data_range() {
        let mut source = Workbook::new();
        for location in ["B2", "C2"] {
            source
                .add_sparkline(
                    "Sheet1",
                    &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", location),
                )
                .unwrap();
        }
        let bytes = source.save_to_buffer().unwrap();
        let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();

        workbook.insert_rows("Sheet1", 2, 1).unwrap();

        let sparklines = workbook.get_sparklines("Sheet1").unwrap();
        assert_eq!(sparklines.len(), 2);
        assert!(sparklines
            .iter()
            .all(|sparkline| sparkline.data_range == "Sheet1!A3:A4"));
        assert_eq!(sparklines[0].location, "B3");
        assert_eq!(sparklines[1].location, "C3");
        let saved = workbook.save_to_buffer().unwrap();
        let sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();
        assert_eq!(sheet.matches("<xm:f>Sheet1!A3:A4</xm:f>").count(), 2);
    }

    #[test]
    fn structural_edit_rejects_unpatchable_sparkline_xml_atomically() {
        let mut source = Workbook::new();
        source.set_cell_value("Sheet1", "B2", 42).unwrap();
        source
            .add_sparkline(
                "Sheet1",
                &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
            )
            .unwrap();
        let bytes = source.save_to_buffer().unwrap();
        let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
        workbook.hydrate_sparklines_for_sheet(0);
        assert_eq!(workbook.sheet_sparklines[0][0].location, "B2");
        let raw = String::from_utf8(workbook.raw_sheet_extensions[0].clone().unwrap()).unwrap();
        workbook.raw_sheet_extensions[0] = Some(
            raw.replace("<xm:sqref>B2</xm:sqref>", "<xm:sqref>B2:B2</xm:sqref>")
                .into_bytes(),
        );
        let before = workbook.save_to_buffer().unwrap();

        let error = workbook.insert_rows("Sheet1", 2, 1).unwrap_err();

        assert!(matches!(error, Error::InvalidArgument(_)));
        assert_eq!(workbook.save_to_buffer().unwrap(), before);
        assert_eq!(
            workbook.get_cell_value("Sheet1", "B2").unwrap(),
            CellValue::Number(42.0)
        );
        assert!(!workbook.is_sheet_dirty(0));
    }

    #[test]
    fn structural_edit_preserves_raw_sparkline_group_metadata() {
        let mut source = Workbook::new();
        source
            .add_sparkline(
                "Sheet1",
                &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
            )
            .unwrap();
        let bytes = source.save_to_buffer().unwrap();
        let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
        workbook.hydrate_sparklines_for_sheet(0);
        let raw = String::from_utf8(workbook.raw_sheet_extensions[0].clone().unwrap()).unwrap();
        workbook.raw_sheet_extensions[0] = Some(
            raw.replace(
                "</x14:sparklineGroup>",
                "<x14:colorSeries rgb=\"FF112233\"/><x14:colorAxis rgb=\"FF445566\"/><x14:displayEmptyCellsAs val=\"span\"/></x14:sparklineGroup>",
            )
            .into_bytes(),
        );

        workbook.insert_rows("Sheet1", 2, 1).unwrap();
        let saved = workbook.save_to_buffer().unwrap();
        let sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();
        assert!(sheet.contains("colorSeries rgb=\"FF112233\""));
        assert!(sheet.contains("colorAxis rgb=\"FF445566\""));
        assert!(sheet.contains("displayEmptyCellsAs val=\"span\""));
        assert!(sheet.contains("Sheet1!A3:A4"));
        assert!(sheet.contains("<xm:sqref>B3</xm:sqref>"));
    }

    #[test]
    fn structural_edit_preserves_advanced_raw_chart_and_drawing_fragments() {
        let mut source = Workbook::new();
        source.set_cell_value("Sheet1", "A2", 1).unwrap();
        source.set_cell_value("Sheet1", "B2", 2).unwrap();
        source
            .add_chart(
                "Sheet1",
                "D2",
                "J12",
                &ChartConfig {
                    chart_type: ChartType::Line,
                    title: None,
                    series: vec![ChartSeries {
                        name: "Series".into(),
                        categories: "Sheet1!A2:A2".into(),
                        values: "Sheet1!B2:B2".into(),
                        x_values: None,
                        bubble_sizes: None,
                    }],
                    show_legend: false,
                    view_3d: None,
                },
            )
            .unwrap();
        source
            .add_image(
                "Sheet1",
                &ImageConfig {
                    data: vec![0x89, 0x50, 0x4e, 0x47],
                    format: ImageFormat::Png,
                    from_cell: "B2".into(),
                    width_px: 8,
                    height_px: 8,
                },
            )
            .unwrap();
        let bytes = source.save_to_buffer().unwrap();
        let drawing_path = source.drawings[0].0.clone();
        let chart_path = source.charts[0].0.clone();
        let drawing = String::from_utf8(zip_part(&bytes, &drawing_path)).unwrap();
        let chart = String::from_utf8(zip_part(&bytes, &chart_path)).unwrap();
        source.raw_graph_parts.insert(
            drawing_path.clone(),
            drawing
                .replace(
                    "</xdr:wsDr>",
                    "<xdr:opaque><xdr:keep/></xdr:opaque></xdr:wsDr>",
                )
                .into_bytes(),
        );
        source.dirty_graph_parts.remove(&drawing_path);
        source.raw_graph_parts.insert(
            chart_path.clone(),
            chart
                .replace("</c:chartSpace>", "<c:extLst><c:ext uri=\"{opaque}\"><c:dLbls/><c:dateAx/><c:spPr/></c:ext></c:extLst></c:chartSpace>")
                .into_bytes(),
        );
        source.dirty_graph_parts.remove(&chart_path);

        source.insert_rows("Sheet1", 2, 1).unwrap();
        let saved = source.save_to_buffer().unwrap();
        let drawing = String::from_utf8(zip_part(&saved, &drawing_path)).unwrap();
        let chart = String::from_utf8(zip_part(&saved, &chart_path)).unwrap();
        assert!(drawing.contains("<xdr:opaque><xdr:keep/></xdr:opaque>"));
        assert!(chart.contains("<c:dLbls/><c:dateAx/><c:spPr/>"));
        assert!(chart.contains("Sheet1!A3:A3"));
    }

    #[test]
    fn structural_edit_rejects_unpatchable_raw_drawing_before_mutation() {
        let mut workbook = Workbook::new();
        workbook
            .set_cell_value("Sheet1", "A1", "unchanged")
            .unwrap();
        workbook
            .add_image(
                "Sheet1",
                &ImageConfig {
                    data: vec![0x89, 0x50, 0x4e, 0x47],
                    format: ImageFormat::Png,
                    from_cell: "B2".into(),
                    width_px: 8,
                    height_px: 8,
                },
            )
            .unwrap();
        let drawing_path = workbook.drawings[0].0.clone();
        workbook
            .raw_graph_parts
            .insert(drawing_path, b"<xdr:wsDr/>".to_vec());

        assert!(matches!(
            workbook.insert_rows("Sheet1", 1, 1),
            Err(Error::InvalidArgument(_))
        ));
        assert_eq!(
            workbook.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("unchanged".into())
        );
    }

    #[test]
    fn test_structural_edit_rejects_streamed_workbook_before_mutation() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "unchanged").unwrap();
        let writer = wb.new_stream_writer("Streamed").unwrap();
        wb.apply_stream_writer(writer).unwrap();

        let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
        assert!(matches!(error, Error::InvalidArgument(_)));
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("unchanged".into())
        );
    }

    #[test]
    fn test_structural_edit_rejects_sheet_rows_limit_before_mutation() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "unchanged").unwrap();
        wb.sheet_rows_limit = Some(1);

        let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
        assert!(matches!(error, Error::InvalidArgument(_)));
        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("unchanged".into())
        );
    }

    #[test]
    fn test_structural_edit_updates_typed_chart_series_references() {
        let mut wb = Workbook::new();
        wb.add_chart(
            "Sheet1",
            "D1",
            "K10",
            &ChartConfig {
                chart_type: crate::chart::ChartType::Col,
                title: None,
                series: vec![crate::chart::ChartSeries {
                    name: "sheet1!$A$2".into(),
                    categories: "Sheet1!$A$2:$A$4".into(),
                    values: "Sheet1!$B$2:$B$4".into(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();

        wb.insert_rows("Sheet1", 2, 1).unwrap();

        let series = &wb.charts[0]
            .1
            .chart
            .plot_area
            .bar_chart
            .as_ref()
            .unwrap()
            .series[0];
        assert_eq!(
            series.tx.as_ref().unwrap().str_ref.as_ref().unwrap().f,
            "sheet1!$A$3"
        );
        assert_eq!(
            series.cat.as_ref().unwrap().str_ref.as_ref().unwrap().f,
            "Sheet1!$A$3:$A$5"
        );
        assert_eq!(
            series.val.as_ref().unwrap().num_ref.as_ref().unwrap().f,
            "Sheet1!$B$3:$B$5"
        );
    }

    #[test]
    fn test_structural_edit_rejects_unparseable_deferred_chart_without_mutation() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("lazy_chart.xlsx");
        let mut wb = Workbook::new();
        wb.add_chart(
            "Sheet1",
            "D1",
            "K10",
            &ChartConfig {
                chart_type: crate::chart::ChartType::Col,
                title: None,
                series: vec![crate::chart::ChartSeries {
                    name: "Sheet1!$A$2".into(),
                    categories: "Sheet1!$A$2:$A$4".into(),
                    values: "Sheet1!$B$2:$B$4".into(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
        wb.set_cell_value("Sheet1", "A1", "unchanged").unwrap();
        let chart_path = wb.charts[0].0.clone();
        wb.save(&path).unwrap();

        let mut lazy = Workbook::open(&path).unwrap();
        let malformed_chart = concat!(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">"#,
            "<c:chart><c:plotArea>"
        )
        .as_bytes()
        .to_vec();
        assert!(lazy
            .deferred_parts
            .remove_path(AuxCategory::Charts, &chart_path)
            .is_some());
        assert!(lazy
            .deferred_parts
            .insert(chart_path.clone(), malformed_chart.clone()));
        let error = lazy.insert_rows("Sheet1", 2, 1).unwrap_err();
        assert!(
            matches!(&error, Error::XmlDeserialize(message) if message.starts_with(&chart_path)),
            "{error:?}"
        );
        assert!(lazy.raw_charts.is_empty());
        assert!(lazy.charts.is_empty());
        assert_eq!(
            lazy.deferred_parts
                .get_path(AuxCategory::Charts, &chart_path),
            Some(malformed_chart.as_slice())
        );
        assert_eq!(
            lazy.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("unchanged".into())
        );
        assert!(!lazy.is_sheet_dirty(0));
        lazy.save(&path).unwrap();
        let reopened = Workbook::open(&path).unwrap();
        assert_eq!(
            reopened.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("unchanged".into())
        );
    }

    #[test]
    fn test_structural_edit_rejects_lazy_orphan_chart_before_mutation() {
        let mut workbook = Workbook::new();
        workbook.new_sheet("Sheet2").unwrap();
        workbook
            .add_chart(
                "Sheet1",
                "D1",
                "K10",
                &ChartConfig {
                    chart_type: crate::chart::ChartType::Col,
                    title: None,
                    series: vec![crate::chart::ChartSeries {
                        name: "Sheet1!$A$1".into(),
                        categories: "Sheet1!$A$1:$A$2".into(),
                        values: "Sheet1!$B$1:$B$2".into(),
                        x_values: None,
                        bubble_sizes: None,
                    }],
                    show_legend: false,
                    view_3d: None,
                },
            )
            .unwrap();
        let chart_path = workbook.charts[0].0.clone();
        let parseable_chart = concat!(
            r#"<chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            "<chart><plotArea/></chart></chartSpace>"
        )
        .as_bytes()
        .to_vec();
        let original = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new().read_mode(ReadMode::Lazy);
        let mut lazy = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
        lazy.deferred_parts
            .remove_path(AuxCategory::Charts, &chart_path);
        assert!(lazy
            .deferred_parts
            .insert(chart_path.clone(), parseable_chart.clone()));
        let drawing_path = lazy
            .worksheet_rels
            .get(&0)
            .unwrap()
            .relationships
            .iter()
            .find(|relationship| relationship.rel_type == rel_types::DRAWING)
            .map(|relationship| {
                resolve_relationship_target(&lazy.sheet_part_path(0), &relationship.target)
            })
            .unwrap();
        let drawing_rels_path = relationship_part_path(&drawing_path);
        let raw_drawing_rels = lazy
            .deferred_parts
            .get_path(AuxCategory::DrawingRels, &drawing_rels_path)
            .unwrap()
            .to_vec();
        assert!(lazy
            .deferred_parts
            .remove_path(AuxCategory::Drawings, &drawing_path)
            .is_some());
        let before = lazy.save_to_buffer().unwrap();

        let error = lazy.insert_rows("Sheet2", 1, 1).unwrap_err();

        assert!(
            matches!(&error, Error::InvalidArgument(message) if message.contains("unresolved chart owner")),
            "{error:?}"
        );
        assert!(lazy.charts.is_empty());
        assert!(lazy.raw_graph_parts.is_empty());
        assert_eq!(
            lazy.deferred_parts
                .get_path(AuxCategory::Charts, &chart_path),
            Some(parseable_chart.as_slice())
        );
        assert_eq!(
            lazy.deferred_parts
                .get_path(AuxCategory::DrawingRels, &drawing_rels_path),
            Some(raw_drawing_rels.as_slice())
        );
        assert!(lazy
            .deferred_parts
            .get_path(AuxCategory::Drawings, &drawing_path)
            .is_none());
        assert!(!lazy.is_sheet_dirty(0));
        assert!(!lazy.is_sheet_dirty(1));
        assert_eq!(lazy.save_to_buffer().unwrap(), before);
    }

    #[test]
    fn test_duplicate_row_hydrates_filtered_target_from_raw_xml() {
        let mut workbook = Workbook::new();
        workbook.new_sheet("Selected").unwrap();
        workbook.set_cell_value("Sheet1", "A1", "source").unwrap();
        let original = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .sheets(vec!["Selected".to_string()]);
        let mut opened = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
        let selected_raw = zip_part(&original, "xl/worksheets/sheet2.xml");

        opened.duplicate_row("Sheet1", 1).unwrap();
        let saved = opened.save_to_buffer().unwrap();

        let duplicated = opened
            .worksheet_ref("Sheet1")
            .unwrap()
            .sheet_data
            .rows
            .iter()
            .find(|row| row.r == 2)
            .unwrap();
        assert_eq!(duplicated.cells[0].r, "A2");
        assert!(!opened.is_sheet_dirty(1));
        assert_eq!(zip_part(&saved, "xl/worksheets/sheet2.xml"), selected_raw);
    }

    #[test]
    fn test_structural_edit_preserves_untouched_sheet_raw_bytes() {
        let mut workbook = Workbook::new();
        workbook.new_sheet("Untouched").unwrap();
        let base = workbook.save_to_buffer().unwrap();
        let mut workbook = Workbook::open_from_buffer(&base).unwrap();
        let sheet_path = "xl/worksheets/sheet2.xml";
        let raw_sheet = String::from_utf8(zip_part(&base, sheet_path))
            .unwrap()
            .replacen(
                "</worksheet>",
                "<extLst><ext uri=\"{opaque}\"><opaque:payload xmlns:opaque=\"urn:test\"/></ext></extLst></worksheet>",
                1,
            )
            .into_bytes();
        workbook.raw_sheet_xml[1] = Some(raw_sheet.clone());

        workbook.insert_rows("Sheet1", 1, 1).unwrap();
        let saved = workbook.save_to_buffer().unwrap();

        assert!(!workbook.is_sheet_dirty(1));
        assert_eq!(zip_part(&saved, sheet_path), raw_sheet);
    }

    #[test]
    fn test_structural_edit_rejects_unparsed_eager_drawing_relationships_atomically() {
        let mut workbook = Workbook::new();
        workbook
            .add_image(
                "Sheet1",
                &crate::image::ImageConfig {
                    data: vec![0x89, 0x50, 0x4e, 0x47],
                    format: crate::image::ImageFormat::Png,
                    from_cell: "A1".to_string(),
                    width_px: 1,
                    height_px: 1,
                },
            )
            .unwrap();
        let base = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);
        let mut opened = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
        let drawing_idx = opened.worksheet_drawings[&0];
        let drawing_path = opened.drawings[drawing_idx].0.clone();
        let rels_path = relationship_part_path(&drawing_path);
        opened.drawing_rels.remove(&drawing_idx);
        opened
            .raw_graph_parts
            .insert(rels_path.clone(), b"<Relationships><Relationship".to_vec());
        let before = opened.save_to_buffer().unwrap();

        let error = opened.insert_rows("Sheet1", 1, 1).unwrap_err();

        assert!(matches!(error, Error::InvalidArgument(_)));
        assert_eq!(opened.save_to_buffer().unwrap(), before);
        assert_eq!(
            zip_part(&before, &rels_path),
            b"<Relationships><Relationship"
        );
        assert!(!opened.is_sheet_dirty(0));
    }

    #[test]
    fn test_structural_edit_rejects_unresolved_chart_owner_on_other_sheet() {
        let mut workbook = Workbook::new();
        workbook.new_sheet("Other").unwrap();
        workbook
            .add_chart(
                "Other",
                "D1",
                "K10",
                &ChartConfig {
                    chart_type: crate::chart::ChartType::Col,
                    title: None,
                    series: vec![crate::chart::ChartSeries {
                        name: "Other!$A$1".into(),
                        categories: "Other!$A$1:$A$2".into(),
                        values: "Other!$B$1:$B$2".into(),
                        x_values: None,
                        bubble_sizes: None,
                    }],
                    show_legend: false,
                    view_3d: None,
                },
            )
            .unwrap();
        let base = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);
        let mut opened = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
        let drawing_idx = opened.worksheet_drawings[&1];
        let drawing_path = opened.drawings[drawing_idx].0.clone();
        let rels_path = relationship_part_path(&drawing_path);
        opened.drawing_rels.remove(&drawing_idx);
        opened
            .raw_graph_parts
            .insert(rels_path.clone(), b"<Relationships><Relationship".to_vec());
        let before = opened.save_to_buffer().unwrap();

        let error = opened.insert_rows("Sheet1", 1, 1).unwrap_err();

        assert!(matches!(error, Error::InvalidArgument(_)));
        assert_eq!(opened.save_to_buffer().unwrap(), before);
        assert_eq!(
            zip_part(&before, &rels_path),
            b"<Relationships><Relationship"
        );
        assert!(!opened.is_sheet_dirty(0));
        assert!(!opened.is_sheet_dirty(1));
    }

    #[test]
    fn test_structural_edit_rejects_filtered_sheet_reference_overflow_atomically() {
        let mut workbook = Workbook::new();
        workbook.new_sheet("Filtered").unwrap();
        workbook
            .set_cell_formula("Filtered", "A1", "Sheet1!XFD1")
            .unwrap();
        let original = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .sheets(vec!["Sheet1".to_string()]);
        let mut opened = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
        let before = opened.save_to_buffer().unwrap();

        let error = opened.insert_cols("Sheet1", "A", 1).unwrap_err();

        assert!(matches!(error, Error::InvalidColumnNumber(_)));
        assert_eq!(opened.save_to_buffer().unwrap(), before);
        assert!(!opened.is_sheet_dirty(0));
        assert!(!opened.is_sheet_dirty(1));
    }

    #[test]
    fn test_delete_sheet_rejects_unparsed_eager_drawing_relationships_atomically() {
        let mut workbook = Workbook::new();
        workbook.new_sheet("Survivor").unwrap();
        workbook
            .add_image(
                "Sheet1",
                &crate::image::ImageConfig {
                    data: vec![0x89, 0x50, 0x4e, 0x47],
                    format: crate::image::ImageFormat::Png,
                    from_cell: "A1".to_string(),
                    width_px: 1,
                    height_px: 1,
                },
            )
            .unwrap();
        let base = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);
        let mut opened = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
        let drawing_idx = opened.worksheet_drawings[&0];
        let drawing_path = opened.drawings[drawing_idx].0.clone();
        let rels_path = relationship_part_path(&drawing_path);
        opened.drawing_rels.remove(&drawing_idx);
        opened
            .raw_graph_parts
            .insert(rels_path.clone(), b"<Relationships><Relationship".to_vec());
        let before = opened.save_to_buffer().unwrap();

        let error = opened.delete_sheet("Sheet1").unwrap_err();

        assert!(matches!(error, Error::InvalidArgument(_)));
        assert_eq!(opened.sheet_names(), vec!["Sheet1", "Survivor"]);
        assert_eq!(opened.save_to_buffer().unwrap(), before);
        assert_eq!(
            zip_part(&before, &rels_path),
            b"<Relationships><Relationship"
        );
    }

    #[test]
    fn test_delete_graph_free_sheet_ignores_unrelated_deferred_drawing() {
        let mut workbook = Workbook::new();
        workbook.new_sheet("Survivor").unwrap();
        let original = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new().read_mode(ReadMode::Lazy);
        let mut lazy = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
        let drawing_path = "xl/drawings/drawing99.xml";
        let raw_drawing = b"<xdr:wsDr><opaque></xdr:wsDr>".to_vec();
        assert!(lazy
            .deferred_parts
            .insert(drawing_path.to_string(), raw_drawing.clone()));

        lazy.delete_sheet("Sheet1").unwrap();
        let saved = lazy.save_to_buffer().unwrap();

        assert_eq!(lazy.sheet_names(), vec!["Survivor"]);
        assert_eq!(zip_part(&saved, drawing_path), raw_drawing);
    }

    #[test]
    fn test_delete_graph_free_sheet_preserves_opaque_survivor_graph_closure() {
        let mut workbook = Workbook::new();
        workbook.new_sheet("Survivor").unwrap();
        workbook
            .add_image(
                "Survivor",
                &crate::image::ImageConfig {
                    data: vec![0x89, 0x50, 0x4e, 0x47],
                    format: crate::image::ImageFormat::Png,
                    from_cell: "A1".to_string(),
                    width_px: 1,
                    height_px: 1,
                },
            )
            .unwrap();
        let original = workbook.save_to_buffer().unwrap();
        let options = OpenOptions::new().read_mode(ReadMode::Lazy);
        let mut lazy = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
        let sheet_path = lazy.sheet_part_path(1);
        let drawing_path = lazy
            .worksheet_rels
            .get(&1)
            .unwrap()
            .relationships
            .iter()
            .find(|relationship| relationship.rel_type == rel_types::DRAWING)
            .map(|relationship| resolve_relationship_target(&sheet_path, &relationship.target))
            .unwrap();
        let drawing_rels_path = relationship_part_path(&drawing_path);
        let drawing_rels = super::io::xml_from_reader::<_, Relationships>(
            lazy.deferred_parts
                .get_path(AuxCategory::DrawingRels, &drawing_rels_path)
                .unwrap(),
        )
        .unwrap();
        let image_path = drawing_rels
            .relationships
            .iter()
            .find(|relationship| relationship.rel_type == rel_types::IMAGE)
            .map(|relationship| resolve_relationship_target(&drawing_path, &relationship.target))
            .unwrap();
        let raw_drawing = b"<xdr:wsDr><opaque></xdr:wsDr>".to_vec();
        lazy.deferred_parts
            .remove_path(AuxCategory::Drawings, &drawing_path);
        assert!(lazy
            .deferred_parts
            .insert(drawing_path.clone(), raw_drawing.clone()));
        let raw_sheet_rels = zip_part(&original, &relationship_part_path(&sheet_path));
        let raw_drawing_rels = zip_part(&original, &drawing_rels_path);
        let raw_image = zip_part(&original, &image_path);

        lazy.delete_sheet("Sheet1").unwrap();
        let saved = lazy.save_to_buffer().unwrap();

        assert_eq!(lazy.sheet_names(), vec!["Survivor"]);
        assert_eq!(zip_part(&saved, &drawing_path), raw_drawing);
        assert_eq!(zip_part(&saved, &drawing_rels_path), raw_drawing_rels);
        assert_eq!(zip_part(&saved, &image_path), raw_image);
        assert_eq!(
            zip_part(&saved, "xl/worksheets/_rels/sheet2.xml.rels"),
            raw_sheet_rels
        );
        assert_eq!(zip_entry_count(&saved, &drawing_path), 1);
        assert_package_integrity(&saved);
    }

    #[test]
    fn test_structural_edit_reference_overflow_leaves_workbook_unchanged() {
        let mut wb = Workbook::new();
        wb.set_cell_formula("Sheet1", "A1", "XFD1").unwrap();
        wb.set_auto_filter("Sheet1", "A1:XFD1").unwrap();

        let error = wb.insert_cols("Sheet1", "A", 1).unwrap_err();
        assert!(matches!(error, Error::InvalidColumnNumber(_)));
        match wb.get_cell_value("Sheet1", "A1").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "XFD1"),
            value => panic!("expected formula, got {value:?}"),
        }
        assert_eq!(
            wb.worksheet_ref("Sheet1")
                .unwrap()
                .auto_filter
                .as_ref()
                .unwrap()
                .reference,
            "A1:XFD1"
        );
    }

    #[test]
    fn test_workbook_insert_rows_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.insert_rows("NoSheet", 1, 1);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_remove_row() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "first").unwrap();
        wb.set_cell_value("Sheet1", "A2", "second").unwrap();
        wb.set_cell_value("Sheet1", "A3", "third").unwrap();
        wb.remove_row("Sheet1", 2).unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("first".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "A2").unwrap(),
            CellValue::String("third".to_string())
        );
    }

    #[test]
    fn test_workbook_remove_row_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.remove_row("NoSheet", 1);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_duplicate_row() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "original").unwrap();
        wb.duplicate_row("Sheet1", 1).unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("original".to_string())
        );
        // The duplicated row at row 2 has the same SST index.
        assert_eq!(
            wb.get_cell_value("Sheet1", "A2").unwrap(),
            CellValue::String("original".to_string())
        );
    }

    #[test]
    fn test_duplicate_row_adjusts_only_relative_formula_rows() {
        let mut wb = Workbook::new();
        wb.new_sheet("Other").unwrap();
        wb.set_cell_formula("Sheet1", "B1", "A1+$A$1+Other!A1+Other!A2+Other!$A$1")
            .unwrap();

        wb.duplicate_row("Sheet1", 1).unwrap();

        match wb.get_cell_value("Sheet1", "B2").unwrap() {
            CellValue::Formula { expr, .. } => {
                assert_eq!(expr, "A2+$A$1+Other!A2+Other!A3+Other!$A$1");
            }
            value => panic!("expected formula, got {value:?}"),
        }
    }

    #[test]
    fn test_duplicate_row_shifts_existing_merge_and_hyperlink_once() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "source").unwrap();
        wb.merge_cells("Sheet1", "C3", "D3").unwrap();
        wb.set_cell_hyperlink(
            "Sheet1",
            "A3",
            crate::hyperlink::HyperlinkType::Internal("Sheet1!B3".into()),
            None,
            None,
        )
        .unwrap();

        wb.duplicate_row("Sheet1", 1).unwrap();

        assert_eq!(wb.get_merge_cells("Sheet1").unwrap(), vec!["C4:D4"]);
        let hyperlink = wb.get_cell_hyperlink("Sheet1", "A4").unwrap().unwrap();
        assert_eq!(
            hyperlink.link_type,
            crate::hyperlink::HyperlinkType::Internal("Sheet1!B4".into())
        );
    }

    #[test]
    fn test_duplicate_row_formula_overflow_leaves_workbook_unchanged() {
        let mut wb = Workbook::new();
        wb.new_sheet("Other").unwrap();
        wb.set_cell_formula("Sheet1", "A1", "Other!A1048576")
            .unwrap();

        let error = wb.duplicate_row("Sheet1", 1).unwrap_err();
        assert!(matches!(error, Error::InvalidRowNumber(1_048_577)));
        match wb.get_cell_value("Sheet1", "A1").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "Other!A1048576"),
            value => panic!("expected formula, got {value:?}"),
        }
        assert_eq!(wb.get_cell_value("Sheet1", "A2").unwrap(), CellValue::Empty);
    }

    #[test]
    fn duplicate_row_expands_shared_formula_copies_from_master() {
        let mut wb = Workbook::new();
        wb.set_cell_formula("Sheet1", "B1", "A1*2").unwrap();
        wb.set_cell_formula("Sheet1", "B2", "A2*2").unwrap();
        {
            let ws = wb.worksheet_mut("Sheet1").unwrap();
            let master = ws.sheet_data.rows[0].cells[0].f.as_mut().unwrap();
            master.t = Some("shared".into());
            master.reference = Some("B1:B2".into());
            master.si = Some(0);
            let child = ws.sheet_data.rows[1].cells[0].f.as_mut().unwrap();
            child.t = Some("shared".into());
            child.si = Some(0);
            child.value = None;
        }

        wb.duplicate_row("Sheet1", 2).unwrap();
        wb.duplicate_row("Sheet1", 1).unwrap();

        let ws = wb.worksheet_ref("Sheet1").unwrap();
        let formula_at = |row: u32| {
            ws.sheet_data
                .rows
                .iter()
                .find(|candidate| candidate.r == row)
                .unwrap()
                .cells[0]
                .f
                .clone()
                .unwrap()
        };
        let master_copy = formula_at(2);
        assert_eq!(master_copy.value.as_deref(), Some("A2*2"));
        assert_eq!(
            (master_copy.t, master_copy.si, master_copy.reference),
            (None, None, None)
        );
        let child_copy = formula_at(4);
        assert_eq!(child_copy.value.as_deref(), Some("A4*2"));
        assert_eq!((child_copy.t, child_copy.si), (None, None));
        let master = formula_at(1);
        assert_eq!(master.si, Some(0));
        assert_eq!(master.reference.as_deref(), Some("B1:B3"));
    }

    #[test]
    fn duplicate_row_moves_array_formula_range_with_copy() {
        let mut wb = Workbook::new();
        wb.set_cell_formula("Sheet1", "B3", "SUM(A3:A4)").unwrap();
        {
            let ws = wb.worksheet_mut("Sheet1").unwrap();
            let formula = ws.sheet_data.rows[0].cells[0].f.as_mut().unwrap();
            formula.t = Some("array".into());
            formula.reference = Some("B3".into());
        }

        wb.duplicate_row("Sheet1", 3).unwrap();

        let ws = wb.worksheet_ref("Sheet1").unwrap();
        let copy = ws.sheet_data.rows[1].cells[0].f.clone().unwrap();
        assert_eq!(copy.t.as_deref(), Some("array"));
        assert_eq!(copy.reference.as_deref(), Some("B4"));
        assert_eq!(copy.value.as_deref(), Some("SUM(A4:A5)"));
        let source = ws.sheet_data.rows[0].cells[0].f.clone().unwrap();
        assert_eq!(source.reference.as_deref(), Some("B3"));
        assert_eq!(source.value.as_deref(), Some("SUM(A3:A5)"));
    }

    #[test]
    fn column_edits_shift_and_drop_column_page_breaks() {
        let mut wb = Workbook::new();
        wb.worksheet_mut("Sheet1").unwrap().col_breaks = Some(sheetkit_xml::worksheet::RowBreaks {
            count: Some(2),
            manual_break_count: Some(2),
            brk: vec![
                sheetkit_xml::worksheet::Break {
                    id: 2,
                    max: None,
                    man: Some(true),
                },
                sheetkit_xml::worksheet::Break {
                    id: 5,
                    max: None,
                    man: Some(true),
                },
            ],
        });

        wb.insert_cols("Sheet1", "A", 2).unwrap();
        wb.remove_col("Sheet1", "E").unwrap();

        let breaks = wb
            .worksheet_ref("Sheet1")
            .unwrap()
            .col_breaks
            .clone()
            .unwrap();
        assert_eq!(
            breaks.brk.iter().map(|brk| brk.id).collect::<Vec<_>>(),
            vec![6]
        );
        assert_eq!(
            (breaks.count, breaks.manual_break_count),
            (Some(1), Some(1))
        );
        assert!(wb.worksheet_ref("Sheet1").unwrap().row_breaks.is_none());
    }

    #[test]
    fn insert_rows_rejects_comment_pushed_off_grid_without_mutation() {
        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1048576".into(),
                author: "Author".into(),
                text: "edge".into(),
            },
        )
        .unwrap();
        wb.set_cell_formula("Sheet1", "B1", "A2").unwrap();

        let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
        assert!(matches!(error, Error::InvalidRowNumber(1_048_577)));
        match wb.get_cell_value("Sheet1", "B1").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "A2"),
            value => panic!("expected formula, got {value:?}"),
        }
        assert_eq!(wb.get_comments("Sheet1").unwrap()[0].cell, "A1048576");
    }

    #[test]
    fn test_workbook_set_and_get_row_height() {
        let mut wb = Workbook::new();
        wb.set_row_height("Sheet1", 3, 25.0).unwrap();
        assert_eq!(wb.get_row_height("Sheet1", 3).unwrap(), Some(25.0));
    }

    #[test]
    fn test_workbook_get_row_height_sheet_not_found() {
        let wb = Workbook::new();
        let result = wb.get_row_height("NoSheet", 1);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_set_row_visible() {
        let mut wb = Workbook::new();
        wb.set_row_visible("Sheet1", 1, false).unwrap();
    }

    #[test]
    fn test_workbook_set_row_visible_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.set_row_visible("NoSheet", 1, false);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_set_and_get_col_width() {
        let mut wb = Workbook::new();
        wb.set_col_width("Sheet1", "A", 18.0).unwrap();
        assert_eq!(wb.get_col_width("Sheet1", "A").unwrap(), Some(18.0));
    }

    #[test]
    fn test_workbook_get_col_width_sheet_not_found() {
        let wb = Workbook::new();
        let result = wb.get_col_width("NoSheet", "A");
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_set_col_visible() {
        let mut wb = Workbook::new();
        wb.set_col_visible("Sheet1", "B", false).unwrap();
    }

    #[test]
    fn test_workbook_set_col_visible_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.set_col_visible("NoSheet", "A", false);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_insert_cols() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "a").unwrap();
        wb.set_cell_value("Sheet1", "B1", "b").unwrap();
        wb.insert_cols("Sheet1", "B", 1).unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("a".to_string())
        );
        assert_eq!(wb.get_cell_value("Sheet1", "B1").unwrap(), CellValue::Empty);
        assert_eq!(
            wb.get_cell_value("Sheet1", "C1").unwrap(),
            CellValue::String("b".to_string())
        );
    }

    #[test]
    fn test_workbook_insert_cols_updates_formula_and_ranges() {
        let mut wb = Workbook::new();
        wb.set_cell_value(
            "Sheet1",
            "D1",
            CellValue::Formula {
                expr: "SUM(A1:B1)".to_string(),
                result: None,
            },
        )
        .unwrap();
        wb.add_data_validation(
            "Sheet1",
            &crate::validation::DataValidationConfig::whole_number("B2:C3", 1, 9),
        )
        .unwrap();
        wb.set_auto_filter("Sheet1", "A1:C10").unwrap();
        wb.merge_cells("Sheet1", "B3", "C4").unwrap();

        wb.insert_cols("Sheet1", "B", 2).unwrap();

        match wb.get_cell_value("Sheet1", "F1").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(A1:D1)"),
            other => panic!("expected formula, got {other:?}"),
        }

        let validations = wb.get_data_validations("Sheet1").unwrap();
        assert_eq!(validations.len(), 1);
        assert_eq!(validations[0].sqref, "D2:E3");

        let merges = wb.get_merge_cells("Sheet1").unwrap();
        assert_eq!(merges, vec!["D3:E4".to_string()]);

        let ws = wb.worksheet_ref("Sheet1").unwrap();
        assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A1:E10");
    }

    #[test]
    fn test_workbook_insert_cols_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.insert_cols("NoSheet", "A", 1);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_workbook_remove_col() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "a").unwrap();
        wb.set_cell_value("Sheet1", "B1", "b").unwrap();
        wb.set_cell_value("Sheet1", "C1", "c").unwrap();
        wb.remove_col("Sheet1", "B").unwrap();

        assert_eq!(
            wb.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("a".to_string())
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", "B1").unwrap(),
            CellValue::String("c".to_string())
        );
    }

    #[test]
    fn test_workbook_remove_col_sheet_not_found() {
        let mut wb = Workbook::new();
        let result = wb.remove_col("NoSheet", "A");
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_new_stream_writer_validates_name() {
        let wb = Workbook::new();
        let result = wb.new_stream_writer("Bad[Name");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::InvalidSheetName(_)));
    }

    #[test]
    fn test_new_stream_writer_rejects_duplicate() {
        let wb = Workbook::new();
        let result = wb.new_stream_writer("Sheet1");
        assert!(result.is_err());
        assert!(matches!(
            result.unwrap_err(),
            Error::SheetAlreadyExists { .. }
        ));
    }

    #[test]
    fn test_new_stream_writer_valid_name() {
        let wb = Workbook::new();
        let sw = wb.new_stream_writer("StreamSheet").unwrap();
        assert_eq!(sw.sheet_name(), "StreamSheet");
    }

    #[test]
    fn test_apply_stream_writer_adds_sheet() {
        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("StreamSheet").unwrap();
        sw.write_row(1, &[CellValue::from("Hello"), CellValue::from(42)])
            .unwrap();
        let idx = wb.apply_stream_writer(sw).unwrap();
        assert_eq!(idx, 1);
        assert_eq!(wb.sheet_names(), vec!["Sheet1", "StreamSheet"]);
    }

    #[test]
    fn test_apply_stream_writer_uses_inline_strings() {
        // Streamed sheets use inline strings, not the shared string table.
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Existing").unwrap();
        let sst_before = wb.sst_runtime.len();

        let mut sw = wb.new_stream_writer("StreamSheet").unwrap();
        sw.write_row(1, &[CellValue::from("New"), CellValue::from("Existing")])
            .unwrap();
        wb.apply_stream_writer(sw).unwrap();

        // SST should not grow because streamed sheets use inline strings.
        assert_eq!(wb.sst_runtime.len(), sst_before);
    }

    #[test]
    fn test_stream_writer_save_and_reopen() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_test.xlsx");

        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Normal").unwrap();

        let mut sw = wb.new_stream_writer("Streamed").unwrap();
        sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Value")])
            .unwrap();
        sw.write_row(2, &[CellValue::from("Alice"), CellValue::from(100)])
            .unwrap();
        sw.write_row(3, &[CellValue::from("Bob"), CellValue::from(200)])
            .unwrap();
        wb.apply_stream_writer(sw).unwrap();

        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Streamed"]);
        assert_eq!(
            wb2.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("Normal".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Streamed", "A1").unwrap(),
            CellValue::String("Name".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Streamed", "B2").unwrap(),
            CellValue::Number(100.0)
        );
        assert_eq!(
            wb2.get_cell_value("Streamed", "A3").unwrap(),
            CellValue::String("Bob".to_string())
        );
    }

    #[test]
    fn test_workbook_get_rows_empty_sheet() {
        let wb = Workbook::new();
        let rows = wb.get_rows("Sheet1").unwrap();
        assert!(rows.is_empty());
    }

    #[test]
    fn test_workbook_get_rows_with_data() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Name").unwrap();
        wb.set_cell_value("Sheet1", "B1", 42.0).unwrap();
        wb.set_cell_value("Sheet1", "A2", "Alice").unwrap();
        wb.set_cell_value("Sheet1", "B2", true).unwrap();

        let rows = wb.get_rows("Sheet1").unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].0, 1);
        assert_eq!(rows[0].1.len(), 2);
        assert_eq!(rows[0].1[0].0, 1);
        assert_eq!(rows[0].1[0].1, CellValue::String("Name".to_string()));
        assert_eq!(rows[0].1[1].0, 2);
        assert_eq!(rows[0].1[1].1, CellValue::Number(42.0));
        assert_eq!(rows[1].0, 2);
        assert_eq!(rows[1].1[0].1, CellValue::String("Alice".to_string()));
        assert_eq!(rows[1].1[1].1, CellValue::Bool(true));
    }

    #[test]
    fn test_workbook_get_rows_sheet_not_found() {
        let wb = Workbook::new();
        assert!(wb.get_rows("NoSheet").is_err());
    }

    #[test]
    fn test_workbook_get_cols_empty_sheet() {
        let wb = Workbook::new();
        let cols = wb.get_cols("Sheet1").unwrap();
        assert!(cols.is_empty());
    }

    #[test]
    fn test_workbook_get_cols_with_data() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Name").unwrap();
        wb.set_cell_value("Sheet1", "B1", 42.0).unwrap();
        wb.set_cell_value("Sheet1", "A2", "Alice").unwrap();
        wb.set_cell_value("Sheet1", "B2", 30.0).unwrap();

        let cols = wb.get_cols("Sheet1").unwrap();
        assert_eq!(cols.len(), 2);
        assert_eq!(cols[0].0, "A");
        assert_eq!(cols[0].1.len(), 2);
        assert_eq!(cols[0].1[0], (1, CellValue::String("Name".to_string())));
        assert_eq!(cols[0].1[1], (2, CellValue::String("Alice".to_string())));
        assert_eq!(cols[1].0, "B");
        assert_eq!(cols[1].1[0], (1, CellValue::Number(42.0)));
        assert_eq!(cols[1].1[1], (2, CellValue::Number(30.0)));
    }

    #[test]
    fn test_workbook_get_cols_with_limits() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "first").unwrap();
        wb.set_cell_value("Sheet1", "B2", "second").unwrap();

        let exact = crate::traversal::TraversalLimits::new(2, 2, 2, 1_024).unwrap();
        assert_eq!(wb.get_cols_with_limits("Sheet1", exact).unwrap().len(), 2);

        let rejected = crate::traversal::TraversalLimits::new(1, 2, 2, 1_024).unwrap();
        assert!(matches!(
            wb.get_cols_with_limits("Sheet1", rejected),
            Err(Error::ResourceLimitExceeded(_))
        ));
    }

    #[test]
    fn test_workbook_get_cols_sheet_not_found() {
        let wb = Workbook::new();
        assert!(wb.get_cols("NoSheet").is_err());
    }

    #[test]
    fn test_streamed_sheet_cells_empty_before_save() {
        // Streamed sheet data lives in a temp file, not in the WorksheetXml.
        // Reading cells before save returns Empty.
        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("Streamed").unwrap();
        sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Age")])
            .unwrap();
        wb.apply_stream_writer(sw).unwrap();

        assert_eq!(
            wb.get_cell_value("Streamed", "A1").unwrap(),
            CellValue::Empty
        );
        assert_eq!(
            wb.get_cell_value("Streamed", "B1").unwrap(),
            CellValue::Empty
        );
    }

    #[test]
    fn test_streamed_sheet_readable_after_save_reopen() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_reopen.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("Streamed").unwrap();
        sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Age")])
            .unwrap();
        sw.write_row(2, &[CellValue::from("Alice"), CellValue::from(30)])
            .unwrap();
        wb.apply_stream_writer(sw).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_cell_value("Streamed", "A1").unwrap(),
            CellValue::String("Name".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Streamed", "B1").unwrap(),
            CellValue::String("Age".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Streamed", "A2").unwrap(),
            CellValue::String("Alice".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Streamed", "B2").unwrap(),
            CellValue::Number(30.0)
        );
    }

    #[test]
    fn test_workbook_get_rows_roundtrip_save_open() {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "hello").unwrap();
        wb.set_cell_value("Sheet1", "B1", 99.0).unwrap();
        wb.set_cell_value("Sheet1", "A2", true).unwrap();

        let tmp = std::env::temp_dir().join("test_get_rows_roundtrip.xlsx");
        wb.save(&tmp).unwrap();

        let wb2 = Workbook::open(&tmp).unwrap();
        let rows = wb2.get_rows("Sheet1").unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].1[0].1, CellValue::String("hello".to_string()));
        assert_eq!(rows[0].1[1].1, CellValue::Number(99.0));
        assert_eq!(rows[1].1[0].1, CellValue::Bool(true));

        let _ = std::fs::remove_file(&tmp);
    }

    #[test]
    fn test_stream_save_reopen_basic() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_basic.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("Optimized").unwrap();
        sw.write_row(1, &[CellValue::from("Hello"), CellValue::from(42)])
            .unwrap();
        sw.write_row(2, &[CellValue::from("World"), CellValue::from(99)])
            .unwrap();
        let idx = wb.apply_stream_writer(sw).unwrap();
        assert_eq!(idx, 1);

        wb.save(&path).unwrap();
        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_cell_value("Optimized", "A1").unwrap(),
            CellValue::String("Hello".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Optimized", "B1").unwrap(),
            CellValue::Number(42.0)
        );
        assert_eq!(
            wb2.get_cell_value("Optimized", "A2").unwrap(),
            CellValue::String("World".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Optimized", "B2").unwrap(),
            CellValue::Number(99.0)
        );
    }

    #[test]
    fn test_stream_save_reopen_all_types() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_types.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("Types").unwrap();
        sw.write_row(
            1,
            &[
                CellValue::from("text"),
                CellValue::from(42),
                CellValue::from(3.14),
                CellValue::from(true),
                CellValue::Formula {
                    expr: "SUM(B1:C1)".to_string(),
                    result: None,
                },
                CellValue::Error("#N/A".to_string()),
                CellValue::Empty,
            ],
        )
        .unwrap();
        wb.apply_stream_writer(sw).unwrap();

        wb.save(&path).unwrap();
        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_cell_value("Types", "A1").unwrap(),
            CellValue::String("text".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Types", "B1").unwrap(),
            CellValue::Number(42.0)
        );
        assert_eq!(
            wb2.get_cell_value("Types", "D1").unwrap(),
            CellValue::Bool(true)
        );
        match wb2.get_cell_value("Types", "E1").unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(B1:C1)"),
            other => panic!("expected formula, got {other:?}"),
        }
        assert_eq!(
            wb2.get_cell_value("Types", "F1").unwrap(),
            CellValue::Error("#N/A".to_string())
        );
        assert_eq!(wb2.get_cell_value("Types", "G1").unwrap(), CellValue::Empty);
    }

    #[test]
    fn test_apply_stream_optimized_save_reopen() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_optimized.xlsx");

        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Normal").unwrap();

        let mut sw = wb.new_stream_writer("Fast").unwrap();
        sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Value")])
            .unwrap();
        sw.write_row(2, &[CellValue::from("Alice"), CellValue::from(100)])
            .unwrap();
        sw.write_row(3, &[CellValue::from("Bob"), CellValue::from(200)])
            .unwrap();
        wb.apply_stream_writer(sw).unwrap();

        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Fast"]);
        assert_eq!(
            wb2.get_cell_value("Fast", "A1").unwrap(),
            CellValue::String("Name".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Fast", "B2").unwrap(),
            CellValue::Number(100.0)
        );
        assert_eq!(
            wb2.get_cell_value("Fast", "A3").unwrap(),
            CellValue::String("Bob".to_string())
        );
    }

    #[test]
    fn test_stream_freeze_panes_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_freeze.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("FreezeSheet").unwrap();
        sw.set_freeze_panes("B3").unwrap();
        sw.write_row(1, &[CellValue::from("A"), CellValue::from("B")])
            .unwrap();
        sw.write_row(2, &[CellValue::from("C"), CellValue::from("D")])
            .unwrap();
        wb.apply_stream_writer(sw).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_panes("FreezeSheet").unwrap(),
            Some("B3".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("FreezeSheet", "A1").unwrap(),
            CellValue::String("A".to_string())
        );
    }

    #[test]
    fn test_stream_merge_cells_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_merge.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("MergeSheet").unwrap();
        sw.add_merge_cell("A1:C1").unwrap();
        sw.add_merge_cell("A3:B4").unwrap();
        sw.write_row(1, &[CellValue::from("Header")]).unwrap();
        sw.write_row(2, &[CellValue::from("Data")]).unwrap();
        wb.apply_stream_writer(sw).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let merges = wb2.get_merge_cells("MergeSheet").unwrap();
        assert!(merges.contains(&"A1:C1".to_string()));
        assert!(merges.contains(&"A3:B4".to_string()));
        assert_eq!(
            wb2.get_cell_value("MergeSheet", "A1").unwrap(),
            CellValue::String("Header".to_string())
        );
    }

    #[test]
    fn test_stream_col_widths_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_colw.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("ColSheet").unwrap();
        sw.set_col_width(1, 25.0).unwrap();
        sw.set_col_width(2, 12.5).unwrap();
        sw.write_row(1, &[CellValue::from("Wide"), CellValue::from("Narrow")])
            .unwrap();
        wb.apply_stream_writer(sw).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let w1 = wb2.get_col_width("ColSheet", "A").unwrap().unwrap();
        let w2 = wb2.get_col_width("ColSheet", "B").unwrap().unwrap();
        assert!((w1 - 25.0).abs() < 0.01);
        assert!((w2 - 12.5).abs() < 0.01);
    }

    #[test]
    fn test_stream_multiple_sheets() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_multi.xlsx");

        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Normal").unwrap();

        let mut sw1 = wb.new_stream_writer("Stream1").unwrap();
        sw1.write_row(1, &[CellValue::from("S1R1")]).unwrap();
        sw1.write_row(2, &[CellValue::from("S1R2")]).unwrap();
        wb.apply_stream_writer(sw1).unwrap();

        let mut sw2 = wb.new_stream_writer("Stream2").unwrap();
        sw2.write_row(1, &[CellValue::from("S2R1")]).unwrap();
        wb.apply_stream_writer(sw2).unwrap();

        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Stream1", "Stream2"]);
        assert_eq!(
            wb2.get_cell_value("Sheet1", "A1").unwrap(),
            CellValue::String("Normal".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Stream1", "A1").unwrap(),
            CellValue::String("S1R1".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Stream1", "A2").unwrap(),
            CellValue::String("S1R2".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Stream2", "A1").unwrap(),
            CellValue::String("S2R1".to_string())
        );
    }

    #[test]
    fn test_stream_delete_sheet() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_delete.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("ToDelete").unwrap();
        sw.write_row(1, &[CellValue::from("Gone")]).unwrap();
        wb.apply_stream_writer(sw).unwrap();

        let mut sw2 = wb.new_stream_writer("Kept").unwrap();
        sw2.write_row(1, &[CellValue::from("Stays")]).unwrap();
        wb.apply_stream_writer(sw2).unwrap();

        wb.delete_sheet("ToDelete").unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Kept"]);
        assert_eq!(
            wb2.get_cell_value("Kept", "A1").unwrap(),
            CellValue::String("Stays".to_string())
        );
    }

    #[test]
    fn test_stream_combined_features_roundtrip() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_combined.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("Combined").unwrap();
        sw.set_freeze_panes("A2").unwrap();
        sw.set_col_width(1, 30.0).unwrap();
        sw.set_col_width_range(2, 3, 15.0).unwrap();
        sw.add_merge_cell("B1:C1").unwrap();
        sw.write_row(
            1,
            &[
                CellValue::from("Name"),
                CellValue::from("Merged Header"),
                CellValue::Empty,
            ],
        )
        .unwrap();
        sw.write_row(
            2,
            &[
                CellValue::from("Alice"),
                CellValue::from(100),
                CellValue::from(true),
            ],
        )
        .unwrap();
        wb.apply_stream_writer(sw).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(wb2.get_panes("Combined").unwrap(), Some("A2".to_string()));
        let merges = wb2.get_merge_cells("Combined").unwrap();
        assert!(merges.contains(&"B1:C1".to_string()));
        let w1 = wb2.get_col_width("Combined", "A").unwrap().unwrap();
        assert!((w1 - 30.0).abs() < 0.01);
        assert_eq!(
            wb2.get_cell_value("Combined", "A1").unwrap(),
            CellValue::String("Name".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Combined", "B2").unwrap(),
            CellValue::Number(100.0)
        );
        assert_eq!(
            wb2.get_cell_value("Combined", "C2").unwrap(),
            CellValue::Bool(true)
        );
    }

    // --- Regression tests for P1 bugs ---

    #[test]
    fn test_stream_formula_result_types_roundtrip() {
        // Regression: formula cached results must preserve their type via the
        // cell t attribute (t="str", t="b", t="e"). Without it, string results
        // are dropped and bool results are decoded as Number(1.0).
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_formula_types.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("Formulas").unwrap();
        sw.write_row(
            1,
            &[
                CellValue::Formula {
                    expr: "A2&B2".to_string(),
                    result: Some(Box::new(CellValue::String("hello".to_string()))),
                },
                CellValue::Formula {
                    expr: "A2>0".to_string(),
                    result: Some(Box::new(CellValue::Bool(true))),
                },
                CellValue::Formula {
                    expr: "1/0".to_string(),
                    result: Some(Box::new(CellValue::Error("#DIV/0!".to_string()))),
                },
                CellValue::Formula {
                    expr: "SUM(A2:A10)".to_string(),
                    result: Some(Box::new(CellValue::Number(55.0))),
                },
            ],
        )
        .unwrap();
        wb.apply_stream_writer(sw).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        // String result
        assert_eq!(
            wb2.get_cell_value("Formulas", "A1").unwrap(),
            CellValue::Formula {
                expr: "A2&B2".to_string(),
                result: Some(Box::new(CellValue::String("hello".to_string()))),
            }
        );
        // Bool result
        assert_eq!(
            wb2.get_cell_value("Formulas", "B1").unwrap(),
            CellValue::Formula {
                expr: "A2>0".to_string(),
                result: Some(Box::new(CellValue::Bool(true))),
            }
        );
        // Error result
        assert_eq!(
            wb2.get_cell_value("Formulas", "C1").unwrap(),
            CellValue::Formula {
                expr: "1/0".to_string(),
                result: Some(Box::new(CellValue::Error("#DIV/0!".to_string()))),
            }
        );
        // Numeric result
        assert_eq!(
            wb2.get_cell_value("Formulas", "D1").unwrap(),
            CellValue::Formula {
                expr: "SUM(A2:A10)".to_string(),
                result: Some(Box::new(CellValue::Number(55.0))),
            }
        );
    }

    #[test]
    fn test_stream_edit_after_apply_is_rejected_without_losing_rows() {
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_edit_after.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("S").unwrap();
        sw.write_row(1, &[CellValue::from("old")]).unwrap();
        wb.apply_stream_writer(sw).unwrap();

        let error = wb.set_cell_value("S", "A1", "new").unwrap_err();
        assert!(matches!(error, Error::StreamedSheetMutation { .. }));
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_cell_value("S", "A1").unwrap(),
            CellValue::String("old".to_string())
        );
    }

    #[test]
    fn test_stream_copy_sheet_preserves_data() {
        // Regression: copy_sheet must clone the streamed payload so both
        // source and target sheets have the streamed data on save.
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("stream_copy.xlsx");

        let mut wb = Workbook::new();
        let mut sw = wb.new_stream_writer("Src").unwrap();
        sw.write_row(1, &[CellValue::from("x")]).unwrap();
        sw.write_row(2, &[CellValue::from("y")]).unwrap();
        wb.apply_stream_writer(sw).unwrap();

        wb.copy_sheet("Src", "Dst").unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        assert_eq!(
            wb2.get_cell_value("Src", "A1").unwrap(),
            CellValue::String("x".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Src", "A2").unwrap(),
            CellValue::String("y".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Dst", "A1").unwrap(),
            CellValue::String("x".to_string())
        );
        assert_eq!(
            wb2.get_cell_value("Dst", "A2").unwrap(),
            CellValue::String("y".to_string())
        );
    }
}
