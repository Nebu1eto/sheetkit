use super::*;
use crate::cell_ref_shift::StructuralShift;
use crate::formula::budget::FormulaBudget;
use crate::formula::filled_cells::array_range;
use crate::utils::cell_ref::compact_cell_ref;
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};
use crate::workbook::ref_holders::{Holder, Pass, RefKind, RefSite, RefVisitor, SiteOutcome};

/// Moves the references to one sheet along with an edit of its rows or columns.
struct ShiftVisitor {
    sheet: usize,
    sheet_name: String,
    edit: StructuralShift,
}

impl ShiftVisitor {
    /// The ranges of a print area or of print titles after the edit, with
    /// `#REF!` for deleted cells. They are settings of the sheet, so one that
    /// would leave the grid is an error, as for other stored content.
    fn shift_print_ranges(&self, text: &str, is_local: bool) -> Result<String> {
        crate::cell_ref_shift::shift_stored_references_structural(
            text,
            is_local,
            |name| crate::sheet::sheet_names_equal(name, &self.sheet_name),
            self.edit,
        )
    }

    /// The formula `text` after the edit, with `#REF!` for deleted cells.
    fn shift_formula(&self, text: &str, is_local: bool) -> Result<String> {
        crate::cell_ref_shift::shift_references_structural(
            text,
            is_local,
            |name| crate::sheet::sheet_names_equal(name, &self.sheet_name),
            self.edit,
        )
    }

    /// Move references that must keep pointing at a cell. One into a deleted
    /// band moves to the first row or column after it, and one that would
    /// leave the grid stays at its edge.
    fn shift_position(&self, text: &str, is_local: bool) -> Result<String> {
        crate::cell_ref_shift::shift_cell_references_with_abs_and_scope(
            text,
            is_local,
            |name| crate::sheet::sheet_names_equal(name, &self.sheet_name),
            |col, row, _, _| {
                let (new_col, new_row) = self.edit.shift_point(col, row);
                (new_col.min(MAX_COLUMNS), new_row.min(MAX_ROWS))
            },
        )
    }

    /// The addresses of stored content after the edit, `None` when all of them
    /// are deleted. Content of which a part would leave the grid is an error,
    /// unless it ends on the last row or column already.
    ///
    /// Three holders are no content: a page break behind the last row or column
    /// divides nothing, the used range is only a hint, and the input cell of a
    /// data table is a reference, which a formula would lose too.
    fn shift_content(&self, holder: Holder, text: &str) -> Result<Option<String>> {
        use crate::cell_ref_shift::is_single_cell_reference;

        let shifted = crate::cell_ref_shift::shift_sqref_structural(text, self.edit);
        let may_leave = matches!(
            holder,
            Holder::PageBreak | Holder::Dimension | Holder::DataTableInput
        );
        let shifted = match shifted {
            Err(Error::InvalidRowNumber(_) | Error::InvalidColumnNumber(_)) if may_leave => None,
            shifted => shifted?,
        };
        // A deletion, or an insertion before a merge that ends at the edge of the
        // grid, can leave a single cell, which is no merge.
        let ends_merge =
            holder == Holder::MergeCell && shifted.as_deref().is_some_and(is_single_cell_reference);
        match self.edit.is_removal() {
            true if ends_merge => Ok(None),
            false if ends_merge && !is_single_cell_reference(text) => Err(self.edit.edge_error()),
            _ => Ok(shifted),
        }
    }
}

impl RefVisitor for ShiftVisitor {
    fn site(&mut self, site: RefSite<'_>) -> Result<SiteOutcome> {
        let is_local = site.owner_sheet == Some(self.sheet);
        let shifted = match (site.holder, site.kind) {
            (
                Holder::HyperlinkLocation
                | Holder::Selection
                | Holder::ViewTopLeft
                | Holder::DrawingAnchor
                | Holder::ControlAnchor,
                _,
            ) => Some(self.shift_position(site.text, is_local)?),
            (Holder::PrintArea | Holder::PrintTitles, _) => {
                Some(self.shift_print_ranges(site.text, is_local)?)
            }
            (_, RefKind::Formula) => Some(self.shift_formula(site.text, is_local)?),
            (holder, _) if is_local => self.shift_content(holder, site.text)?,
            _ => return Ok(SiteOutcome::Keep),
        };
        Ok(match shifted {
            None => SiteOutcome::RemoveHolder,
            Some(new) if new == site.text => SiteOutcome::Keep,
            Some(new) => SiteOutcome::Replace(new),
        })
    }
}

/// Whether a formula names the sheet `name`, also in references that no edit of
/// the sheet would change.
fn names_sheet(formula: &str, name: &str) -> bool {
    let found = std::cell::Cell::new(false);
    let scanned = crate::cell_ref_shift::shift_cell_references_with_abs_and_scope(
        formula,
        false,
        |sheet| {
            found.set(found.get() || crate::sheet::sheet_names_equal(sheet, name));
            false
        },
        |col, row, _, _| (col, row),
    );
    found.get() || scanned.is_err()
}

/// The copy of `source` that `duplicate_row` puts into `target_row` of the sheet
/// `sheet_name`. Shared formulas were materialized before.
///
/// A data table and an array formula over several rows stay with their original: the
/// copy keeps the values only, because its range would share cells with that of the
/// original.
fn duplicated_row(source: &Row, target_row: u32, sheet_name: &str) -> Result<Row> {
    let mut copy = source.clone();
    copy.r = target_row;
    for cell in &mut copy.cells {
        let spans_rows =
            array_range(cell, source.r).is_some_and(|range| range.max_row > range.min_row);
        let (col, _) = cell_name_to_coordinates(cell.r.as_str())?;
        cell.r = compact_cell_ref(col, target_row)?;
        cell.col = col;
        let is_data_table = cell
            .f
            .as_ref()
            .is_some_and(|formula| formula.t.as_deref() == Some("dataTable"));
        if spans_rows || is_data_table {
            cell.f = None;
            cell.update_meta(|meta| meta.cm = 0);
        }
        let Some(formula) = &mut cell.f else {
            continue;
        };
        if let Some(text) = &mut formula.value {
            *text = crate::cell_ref_shift::shift_duplicated_row_references(
                text,
                |name| crate::sheet::sheet_names_equal(name, sheet_name),
                target_row,
            )?;
        }
        if let Some(range) = &mut formula.reference {
            *range = crate::cell_ref_shift::shift_cell_references_with_abs_and_scope(
                range,
                true,
                |_| true,
                |col, row, _, _| (col, row.saturating_add(1)),
            )?;
        }
    }
    Ok(copy)
}

impl Workbook {
    /// Insert `count` empty rows starting at `start_row` in the named sheet.
    ///
    /// References to moved cells follow them on every sheet, in formulas,
    /// defined names, validations, charts, form controls and all other places
    /// that name cells, except pivot tables. An edit that would push stored
    /// content off the grid, or a part of a table, merge, filter, rule or print
    /// area, returns an error and changes nothing. A range that ends on the last
    /// row already stays there.
    pub fn insert_rows(&mut self, sheet: &str, start_row: u32, count: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        if count == 0 {
            return Ok(());
        }
        let edit = StructuralShift::InsertRows {
            start: start_row,
            count,
        };
        self.edit_grid(
            sheet_idx,
            edit,
            |ws| crate::row::check_insert_rows(ws, start_row, count),
            |ws| crate::row::insert_rows(ws, start_row, count),
        )
    }

    /// Remove a single row from the named sheet, shifting rows below it up.
    ///
    /// See [`Workbook::remove_rows`] for what happens to references.
    pub fn remove_row(&mut self, sheet: &str, row: u32) -> Result<()> {
        self.remove_rows(sheet, row, 1)
    }

    /// Remove `count` rows starting at `start_row` from the named sheet,
    /// shifting the rows below them up. The part of the band past the last row
    /// is ignored.
    ///
    /// Formula references to removed rows become `#REF!`, ranges that end or
    /// start in them shrink, and entries (merges, validations, conditional
    /// formats, hyperlinks, sparklines, comments, page breaks) that lie only in
    /// the removed rows are dropped. An edit that would remove the header row,
    /// the totals row or every data row of a table returns an error and changes
    /// nothing.
    ///
    /// One call is much faster than `count` calls of
    /// [`Workbook::remove_row`] and has the same result.
    pub fn remove_rows(&mut self, sheet: &str, start_row: u32, count: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        if count == 0 {
            return Ok(());
        }
        let edit = StructuralShift::RemoveRows {
            start: start_row,
            count,
        };
        self.edit_grid(
            sheet_idx,
            edit,
            |ws| crate::row::check_remove_rows(ws, start_row, count),
            |ws| crate::row::remove_rows(ws, start_row, count),
        )
    }

    /// Duplicate a row, inserting the copy directly below.
    pub fn duplicate_row(&mut self, sheet: &str, row: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let target_row = row.checked_add(1).ok_or(Error::InvalidRowNumber(row))?;
        let edit = StructuralShift::InsertRows {
            start: target_row,
            count: 1,
        };
        let sheet_name = self.worksheets[sheet_idx].0.clone();
        let find = |ws: &WorksheetXml| {
            let rows = &ws.sheet_data.rows;
            rows.binary_search_by_key(&row, |row| row.r)
                .map_err(|_| Error::InvalidRowNumber(row))
        };
        let mut copy = None;
        self.edit_grid(
            sheet_idx,
            edit,
            |ws| {
                if target_row > MAX_ROWS {
                    return Err(Error::InvalidRowNumber(target_row));
                }
                let source = &ws.sheet_data.rows[find(ws)?];
                duplicated_row(source, target_row, &sheet_name)?;
                crate::row::check_insert_rows(ws, target_row, 1)
            },
            |ws| {
                let source = &ws.sheet_data.rows[find(ws)?];
                copy = Some(duplicated_row(source, target_row, &sheet_name)?);
                crate::row::insert_rows(ws, target_row, 1)
            },
        )?;
        // The copy joins the sheet after the walk, because its formulas follow
        // rules of their own.
        let rows = &mut self.worksheet_mut_by_index(sheet_idx)?.sheet_data.rows;
        let position = rows.partition_point(|row| row.r < target_row);
        rows.splice(position..position, copy);
        Ok(())
    }

    /// Insert `count` columns starting at `col` in the named sheet.
    ///
    /// References are updated like [`Workbook::insert_rows`] on the column
    /// axis.
    pub fn insert_cols(&mut self, sheet: &str, col: &str, count: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let start = column_name_to_number(col)?;
        if count == 0 {
            return Ok(());
        }
        self.edit_grid(
            sheet_idx,
            StructuralShift::InsertCols { start, count },
            |ws| crate::col::check_insert_cols(ws, start, count).map(drop),
            |ws| crate::col::insert_cols(ws, col, count),
        )
    }

    /// Remove a single column from the named sheet.
    ///
    /// References are updated like [`Workbook::remove_rows`] on the column axis.
    pub fn remove_col(&mut self, sheet: &str, col: &str) -> Result<()> {
        self.remove_cols(sheet, col, 1)
    }

    /// Remove `count` columns starting at `col` from the named sheet, shifting
    /// the columns to their right left. The part of the band past the last
    /// column is ignored.
    ///
    /// References are updated like [`Workbook::remove_rows`] on the column axis.
    /// A removed column of a table is dropped from its definition; an edit that
    /// would remove all of them returns an error and changes nothing.
    pub fn remove_cols(&mut self, sheet: &str, col: &str, count: u32) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let start = column_name_to_number(col)?;
        if count == 0 {
            return Ok(());
        }
        self.edit_grid(
            sheet_idx,
            StructuralShift::RemoveCols { start, count },
            |ws| crate::col::check_remove_cols(ws).map(drop),
            |ws| crate::col::remove_cols(ws, col, count),
        )
    }

    /// Move the cells of a sheet and everything that refers to them.
    ///
    /// `check_cells` fails when `move_cells` would. All checks run before the
    /// first change, so an error leaves the workbook as it was, apart from parts
    /// that are now loaded.
    ///
    /// A row-limited or streamed workbook does not hold all references in
    /// memory and is rejected.
    fn edit_grid(
        &mut self,
        sheet_idx: usize,
        edit: StructuralShift,
        check_cells: impl FnOnce(&WorksheetXml) -> Result<()>,
        move_cells: impl FnOnce(&mut WorksheetXml) -> Result<()>,
    ) -> Result<()> {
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
        self.ensure_hydrated(sheet_idx)?;
        check_cells(self.worksheet_ref_by_index(sheet_idx)?)?;
        self.hydrate_reference_holders(sheet_idx)?;

        let mut visitor = ShiftVisitor {
            sheet: sheet_idx,
            sheet_name: self.worksheets[sheet_idx].0.clone(),
            edit,
        };
        self.visit_reference_holders(sheet_idx, Pass::Check, &mut visitor)?;
        self.materialize_shared_formulas(sheet_idx)?;
        self.end_removed_spills(sheet_idx, edit)?;
        self.array_ranges.forget(sheet_idx);
        move_cells(self.worksheet_mut_by_index(sheet_idx)?)?;
        self.visit_reference_holders(sheet_idx, Pass::Apply, &mut visitor)?;
        self.drop_pictures_of_last_shape(sheet_idx);
        Ok(())
    }

    /// Turn the shared formulas that an edit of the sheet at `sheet_idx` can
    /// affect into plain ones: all on that sheet, and on the other sheets the
    /// groups whose master names it. A follower is derived from its master by
    /// distance, which no longer holds when an edit falls between them or
    /// between a follower and its precedents.
    ///
    /// An exceeded formula budget is an error before any sheet changes.
    fn materialize_shared_formulas(&mut self, sheet_idx: usize) -> Result<()> {
        use crate::formula::shared::{check_materialization, materialize_all, materialize_groups};

        let sheet_name = &self.worksheets[sheet_idx].0;
        let mut others = Vec::new();
        for idx in (0..self.worksheets.len()).filter(|&idx| idx != sheet_idx) {
            let index = self.shared_formula_index(idx)?;
            if index.names_a_sheet() {
                let groups = index.groups_where(|formula| names_sheet(formula, sheet_name));
                if !groups.is_empty() {
                    others.push((idx, groups));
                }
            }
        }

        let limits = self.limits().formula;
        if !others.is_empty() {
            let mut budget = FormulaBudget::for_mutation_prevalidated(limits);
            check_materialization(self.worksheet_ref_by_index(sheet_idx)?, None, &mut budget)?;
            for (idx, groups) in &others {
                let worksheet = self.worksheet_ref_by_index(*idx)?;
                check_materialization(worksheet, Some(groups), &mut budget)?;
            }
        }
        let mut budget = FormulaBudget::for_mutation_prevalidated(limits);
        // The formulas say the same, so this alone makes no sheet dirty.
        self.forget_shared_formulas(sheet_idx);
        if let Some(worksheet) = self.worksheets[sheet_idx].1.get_mut() {
            materialize_all(worksheet, &mut budget)?;
        }
        for (idx, groups) in others {
            self.forget_shared_formulas(idx);
            if let Some(worksheet) = self.worksheets[idx].1.get_mut() {
                materialize_groups(worksheet, &groups, &mut budget)?;
            }
        }
        Ok(())
    }
}
