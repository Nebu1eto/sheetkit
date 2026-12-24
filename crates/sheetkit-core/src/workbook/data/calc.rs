//! Formula evaluation, workbook calculation and the workbook cell provider.

use std::collections::BTreeMap;
use std::rc::Rc;

use super::*;
use crate::formula::ast::{Expr, ReleaseOnDrop};
use crate::formula::eval::{
    unmeasured_error, visit_readers, Calculation, CellArea, CellCoord, Evaluator, ParsedFormula,
    Unknown, DENSE_WALK_MAX_AREA,
};
use crate::formula::eval::{CellFormulaKind, CellFormulaText};
use crate::formula::filled_cells::{
    array_range, filled_area, fills_several_cells, intersection, metadata_record, named_area,
    FilledCells, MAX_FILLED_CELLS,
};
use crate::formula::names::{unresolved_as_errors, Names, Position, TableArea};
use crate::formula::shared::SharedFormulaIndex;
use crate::formula::stored_names::stored_formula;
use crate::formula::value::{calls_one_of, is_measured, Mode, Operand};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};
use crate::utils::stored_error_code;
use crate::workbook::array_members::{mark_blocked, remove_blank_cells};

impl Workbook {
    /// Evaluate a single formula string in the context of `sheet`.
    ///
    /// Cell references are read directly from the current workbook state when
    /// the formula needs them; unreferenced cells are never materialized.
    /// Referenced formulas are evaluated, each once, except for those that
    /// [`calculate_all`](Self::calculate_all) does not recalculate, which
    /// read as their cached value. A cell that a dynamic array will fill only after the
    /// next `calculate_all` reads as it is stored, unless the formula reads the first cell
    /// of the array before it. No cell is changed. A reference to a sheet
    /// that does not exist is `#REF!`; sheet names match in any case.
    ///
    /// Numbers are those that the cells store: in a 1904 workbook `A1+0` is
    /// the 1904 serial of a date in A1. A result that is a date, such as that
    /// of `DATE`, is a 1900 serial like every [`CellValue::Date`].
    pub fn evaluate_formula(&self, sheet: &str, formula: &str) -> Result<CellValue> {
        self.evaluate_formula_with_limits(sheet, formula, self.default_formula_limits())
    }

    /// Evaluates one formula with explicit resource limits, validated for
    /// the workbook's trust level.
    pub fn evaluate_formula_with_limits(
        &self,
        sheet: &str,
        formula: &str,
        limits: crate::formula::budget::FormulaLimits,
    ) -> Result<CellValue> {
        let value = self.evaluate_parsed(
            (sheet, formula),
            limits,
            |parsed, unknown| match unknown {
                Unknown::Reject => Calculation::of(parsed, false),
                Unknown::NameError => Calculation::without_result(parsed, false),
            },
            |evaluator, parsed, calculation, _| evaluator.eval_formula(parsed, calculation),
        )?;
        Ok(self.date_system().api_value(value))
    }

    /// Evaluates `formula` in the context of `sheet` as an array formula and returns
    /// every element of its result, row by row. A single value is one row with one
    /// element.
    ///
    /// The result is what Excel shows for the array formula in a range of exactly the
    /// size of the result, except that a blank element is [`CellValue::Empty`] and not 0.
    /// Cells are read as by [`evaluate_formula`](Self::evaluate_formula), which
    /// calculates the same text as an ordinary formula and gives one value.
    ///
    /// A result with more than 2,097,152 elements is an error.
    pub fn evaluate_formula_array(
        &self,
        sheet: &str,
        formula: &str,
    ) -> Result<Vec<Vec<CellValue>>> {
        self.evaluate_formula_array_with_limits(sheet, formula, self.default_formula_limits())
    }

    /// [`evaluate_formula_array`](Self::evaluate_formula_array) with explicit resource
    /// limits, validated for the workbook's trust level.
    pub fn evaluate_formula_array_with_limits(
        &self,
        sheet: &str,
        formula: &str,
        limits: crate::formula::budget::FormulaLimits,
    ) -> Result<Vec<Vec<CellValue>>> {
        // How to calculate the formula in one cell, and whether SheetKit can over several.
        let modes_of = |parsed: &Expr, unknown: Unknown| {
            let one = match unknown {
                Unknown::Reject => Calculation::of(parsed, true),
                Unknown::NameError => Calculation::without_result(parsed, true),
            };
            let several =
                one != Some(Calculation::Scalar) && is_measured(parsed, Mode::Cells, unknown);
            (one.is_some() || several).then_some((one, several))
        };
        let eval = |evaluator: &mut Evaluator<'_>, parsed: &Expr, modes, start_again: &dyn Fn()| {
            let is_one = |rows: &[Vec<CellValue>]| matches!(rows, [row] if row.len() == 1);
            let (one, several) = modes;
            let mut unknown = None;
            if several {
                match evaluator.eval_array_rows(parsed, Mode::Cells) {
                    Ok(rows) if !is_one(&rows) => return Ok(rows),
                    Ok(_) => {}
                    // What SheetKit cannot calculate over several cells it may in one.
                    Err(error) if evaluator.take_uncalculated() => unknown = Some(error),
                    Err(error) => return Err(error),
                }
                start_again();
            }
            // Over several cells INDEX and VLOOKUP give every element, and in one cell
            // only the first one, also inside a function such as SUM.
            let rows = match one {
                Some(Calculation::Scalar) => evaluator
                    .eval_formula(parsed, Calculation::Scalar)
                    .map(|value| vec![vec![value]]),
                Some(_) => evaluator.eval_array_rows(parsed, Mode::Formula),
                None => return Err(unknown.unwrap_or_else(unmeasured_error)),
            };
            let mut rows = match (rows, unknown) {
                (Ok(rows), Some(error)) if !is_one(&rows) => return Err(error),
                (Err(_), Some(error)) if evaluator.take_uncalculated() => return Err(error),
                (rows, _) => rows?,
            };
            if several {
                rows.truncate(1);
                rows.iter_mut().for_each(|row| row.truncate(1));
            }
            Ok(rows)
        };
        let mut rows = self.evaluate_parsed((sheet, formula), limits, modes_of, eval)?;
        let date_system = self.date_system();
        for value in rows.iter_mut().flatten() {
            *value = date_system.api_value(std::mem::take(value));
        }
        Ok(rows)
    }

    /// Parses the formula in `source`, a sheet name and a formula, and calls `eval`
    /// with an evaluator that reads the cells of the workbook, where references
    /// without a sheet mean that sheet. `classify` tells how to calculate the formula,
    /// or `None` when that is not known, which is an error in the end. `eval` calls its last
    /// argument between two evaluations.
    fn evaluate_parsed<C, T>(
        &self,
        (sheet, formula): (&str, &str),
        limits: crate::formula::budget::FormulaLimits,
        classify: impl Fn(&Expr, Unknown) -> Option<C>,
        eval: impl FnOnce(&mut Evaluator<'_>, &Expr, C, &dyn Fn()) -> Result<T>,
    ) -> Result<T> {
        // Validate the sheet exists.
        let sheet_idx = self.sheet_index(sheet)?;
        let budget = crate::formula::budget::FormulaBudget::for_calculation_with_trust(
            limits,
            self.trust(),
        )?;
        // The operators `@` and `#` mean what they do in a file.
        let operators = formula
            .contains(['@', '#'])
            .then(|| stored_formula(formula));
        let text = operators.as_ref().and_then(Option::as_deref);
        // Released without recursion, which a deep tree would exhaust.
        let parse = |text: &str| crate::formula::parser::parse_formula_with_budget(text, &budget);
        let mut parsed = ReleaseOnDrop(match parse(text.unwrap_or(formula)) {
            Err(error) if !matches!(error, Error::ResourceLimitExceeded(_)) => {
                // A call with white space before its parentheses, as in `f (1)`.
                match stored_formula(formula) {
                    Some(stored) => parse(&stored)?,
                    None => return Err(error),
                }
            }
            parsed => parsed?,
        });
        let provider = WorkbookCellProvider::for_hydrated(self, sheet, &budget);
        let has_sheets = formula.contains('!');
        // Before the classification, for which a reference to no sheet is an error value.
        let name_sheets = |expr: &mut Expr, has_sheets: bool| {
            if has_sheets {
                resolve_sheet_names(expr, provider.sheets()?);
            }
            Ok::<(), Error>(())
        };
        name_sheets(&mut parsed, has_sheets)?;
        let mut calculation = classify(&parsed, Unknown::Reject);
        // A tree is no deeper than the text it was parsed from is long.
        let is_shallow = calculation.is_some() && formula.len() <= MAX_SHALLOW_FORMULA_BYTES;
        if calculation.is_none() {
            // The local names of LET and LAMBDA, and functions that are passed on by name
            // as in `BYROW(A1:B3,SUM)`, are known by the prefixes that a file gives them.
            if let Some(stored) = stored_formula(formula) {
                parsed = ReleaseOnDrop(parse(&stored)?);
                name_sheets(&mut parsed, has_sheets)?;
                calculation = classify(&parsed, Unknown::Reject);
            }
        }
        if calculation.is_none() {
            // As if the formula were in A1.
            let position = Position {
                sheet: sheet_idx,
                col: 1,
                row: 1,
            };
            if provider.put_in_names(&mut parsed, position)? {
                name_sheets(&mut parsed, true)?;
                calculation = classify(&parsed, Unknown::Reject);
            }
            if calculation.is_none() {
                unresolved_as_errors(&mut parsed);
                calculation = classify(&parsed, Unknown::NameError);
            }
        }
        let calculation = calculation.ok_or_else(unmeasured_error)?;
        WorkbookCellProvider::hydrate_sheets(self)?;
        let mut evaluator = Evaluator::with_shared_budget(&provider, &budget)
            .with_parsed_formulas(&provider)
            .with_date_system(self.date_system());
        // The provider hands over the tree of a formula once only.
        let start_again = || drop(provider.decoded.take());
        let result = eval(&mut evaluator, &parsed, calculation, &start_again);
        if is_shallow {
            drop(std::mem::replace(&mut *parsed, Expr::Missing));
        }
        provider.take_error()?;
        result
    }

    /// Recalculate every formula cell across all sheets and store the
    /// computed result back into each cell. Uses a dependency graph and
    /// topological sort so formulas are evaluated after their dependencies.
    /// A range that INDEX selects with constants counts as if it were written.
    /// Where the values of other cells select it, only the cells that are
    /// read can make a cycle, and a formula that is read before its turn is
    /// calculated then, once.
    ///
    /// A formula that SheetKit cannot calculate keeps its cached value, and
    /// formulas that refer to it read that value: one with an unknown
    /// function, name, or table, a reference to another workbook, a data table,
    /// and a formula whose result in Excel is not known, such as
    /// `ISBLANK(IF({1;1},A1:A2))`. Without a cached value it becomes the error it
    /// evaluates to, `#VALUE!` when it cannot be parsed or has syntax that
    /// SheetKit does not calculate. Other formulas read an error such as `#CALC!`,
    /// which Excel does not open in a file, but the cell stores `#VALUE!` for it.
    ///
    /// An array formula over several cells is calculated once and gives all of them
    /// their values: a result of one row or one column repeats, a cell without an
    /// element is `#N/A`, and further elements are dropped. Cells that the
    /// sheet does not store yet are added. The formula keeps its cached values when
    /// it fills more than 2,097,152 cells, does not begin in the first of them, or
    /// shares one with another formula. Excel does not open a file with the last.
    ///
    /// A dynamic array, a formula such as `SEQUENCE(A1)` that Excel has stored with its
    /// spill range, fills as many cells as its result has. Its range is adjusted, cells
    /// that it does not reach any more are cleared, and formulas that read a cell of the
    /// old or the new range follow it. When a cell with content, a merged range, a table,
    /// or the edge of the sheet is in the way, the result is `#SPILL!`, and only the cell
    /// of the formula shows it. An array whose size is another one each time, as
    /// `RANDBETWEEN` can make it, keeps its cached values. When arrays that depend on each other have no final size
    /// after 16 calculations, all dynamic arrays keep their cached values.
    ///
    /// Uses the workbook's formula limits
    /// ([`Workbook::default_formula_limits`]).
    pub fn calculate_all(&mut self) -> Result<()> {
        self.calculate_all_with_limits(self.default_formula_limits())
    }

    /// Recalculate all formulas with explicit resource limits, validated for
    /// the workbook's trust level.
    ///
    /// Formulas are ordered by the formula cells they reference, so the
    /// ordering cost grows with references between formula cells, not with
    /// the size of ranges over plain values. Each formula starts a new
    /// `per_formula_read_bytes` window; every `operation_*` limit is
    /// cumulative over the whole call. Formula cells are counted before any
    /// is parsed, and two `operation_ready_queue_ops` per formula are
    /// checked then, so that limit also bounds how many formulas one call
    /// holds. On error no cell is changed.
    pub fn calculate_all_with_limits(
        &mut self,
        limits: crate::formula::budget::FormulaLimits,
    ) -> Result<()> {
        use crate::formula::eval::{order_formula_cells, ParsedFormulas as _};

        let budget = crate::formula::budget::FormulaBudget::for_calculation_with_trust(
            limits,
            self.trust(),
        )?;

        let sheet_names: Vec<String> = self.sheet_names().iter().map(|s| s.to_string()).collect();

        // Count formula cells first: ordering takes two queue operations per
        // formula, so the limit is checked before anything is parsed, and
        // the per-formula collections are reserved exactly.
        let mut formula_count = 0_u64;
        for sheet_idx in 0..sheet_names.len() {
            self.ensure_hydrated(sheet_idx)?;
            let ws = self.worksheets[sheet_idx].1.get().ok_or_else(|| {
                Error::Internal("formula source sheet is not hydrated".to_string())
            })?;
            for row in &ws.sheet_data.rows {
                for cell in &row.cells {
                    if cell.f.as_deref().is_some_and(has_formula) {
                        formula_count += 1;
                    }
                }
            }
        }
        if formula_count == 0 {
            return Ok(());
        }
        budget.check_ready_queue_ops(formula_count.saturating_mul(2))?;
        let capacity = usize::try_from(formula_count)
            .map_err(|_| Error::Internal("too many formula cells".to_string()))?;
        let allocation_error = || Error::Internal("formula cell allocation failed".to_string());

        // Reads cell data directly from the hydrated sheets.
        let first_sheet = sheet_names.first().cloned().unwrap_or_default();
        let mut provider = WorkbookCellProvider::new(self, &first_sheet, &budget)?;

        // Parse as formulas are discovered so cumulative limits are enforced
        // before retaining attacker-controlled formula collections. Each
        // formula cell's position is recorded so results are written back
        // without searching the sheet again.
        // The trees are released without recursion, which a deep tree would
        // exhaust.
        let mut parsed_cells = ReleaseOnDrop(Vec::new());
        parsed_cells
            .try_reserve_exact(capacity)
            .map_err(|_| allocation_error())?;
        let mut calculations = Vec::new();
        calculations
            .try_reserve_exact(capacity)
            .map_err(|_| allocation_error())?;
        let mut parsed_slots = Vec::new();
        parsed_slots
            .try_reserve_exact(capacity)
            .map_err(|_| allocation_error())?;
        for (sheet_idx, sn) in sheet_names.iter().enumerate() {
            let ws = self.worksheets[sheet_idx].1.get().ok_or_else(|| {
                Error::Internal("formula source sheet is not hydrated".to_string())
            })?;
            for (row_pos, row) in ws.sheet_data.rows.iter().enumerate() {
                for (cell_pos, cell) in row.cells.iter().enumerate() {
                    let Some(formula) = cell.f.as_deref().filter(|f| has_formula(f)) else {
                        continue;
                    };
                    let (c, r) = cell_name_to_coordinates(cell.r.as_str())?;
                    // A follower without a master is not calculated.
                    let Some(text) = provider.formula_text(sheet_idx, formula, c, r)? else {
                        continue;
                    };
                    match provider.parse_stored(sheet_idx, (c, r), cell, formula, &text)? {
                        StoredFormula::Calculated(expr, calculation) => {
                            let coord = CellCoord {
                                sheet: sn.clone(),
                                col: c,
                                row: r,
                            };
                            parsed_cells.push((coord, expr));
                            calculations.push(calculation);
                            parsed_slots.push(FormulaCellSlot {
                                sheet_idx,
                                row_pos: row_pos as u32,
                                cell_pos: cell_pos as u32,
                            });
                        }
                        StoredFormula::Kept(value) => {
                            budget.charge_output_bytes(text_bytes(&value))?;
                            provider.reserve_results(1)?;
                            provider.keep_value(sheet_idx, c, r, value);
                        }
                    }
                }
            }
        }

        let date_system = self.date_system();
        let is_spill = |calculation: &Calculation| *calculation == Calculation::Spill;
        let has_spills = calculations.iter().any(is_spill);
        let kept_count = provider.values.len();

        // Evaluate in dependency order, recording results progressively
        // so later formulas see already-computed results. The provider
        // owns the only copy of each result until it is written back.
        //
        // A dynamic array can turn out to fill other cells than the order was made for.
        // Everything is calculated again then if a formula has read such a cell before.
        // Excel does so in any case when the formulas have random numbers.
        let mut pass = 1;
        let mut has_random_numbers = None;
        loop {
            let filled_area = |idx: usize| match calculations[idx] {
                Calculation::Spill => {
                    let coord = &parsed_cells[idx].0;
                    provider.waiting_area(parsed_slots[idx].sheet_idx, coord.col, coord.row)
                }
                calculation => calculation.filled_area(),
            };
            let eval_order = order_formula_cells(&parsed_cells, filled_area, &budget)?;
            // Not before: ordering needs memory of its own for a while.
            provider.reserve_results(parsed_cells.len())?;
            // Formulas calculated before their turn; their results are recorded.
            let mut calculated_early = 0_usize;
            if pass == MAX_SPILL_PASSES {
                for idx in (0..calculations.len()).filter(|&idx| is_spill(&calculations[idx])) {
                    let (coord, sheet_idx) = (&parsed_cells[idx].0, parsed_slots[idx].sheet_idx);
                    let value = provider.kept_value(&coord.sheet, coord.col, coord.row)?;
                    provider.keep_value(sheet_idx, coord.col, coord.row, value);
                    calculated_early += 1;
                }
            }
            for idx in eval_order {
                let (coord, parsed) = &parsed_cells[idx];
                let slot = parsed_slots[idx];
                if calculated_early > 0
                    && provider
                        .recorded_result(slot.sheet_idx, coord.col, coord.row)
                        .is_some()
                {
                    calculated_early -= 1;
                    continue;
                }
                provider.set_current_sheet(&sheet_names[slot.sheet_idx]);
                budget.begin_formula();
                let mut evaluator =
                    crate::formula::eval::Evaluator::with_shared_budget(&provider, &budget)
                        .with_parsed_formulas(&provider)
                        .with_date_system(date_system)
                        .for_cell(coord.col, coord.row);
                // A formula cell never holds a blank: a blank result is 0.
                let evaluated = evaluator
                    .eval_formula(parsed, calculations[idx])
                    .map(crate::formula::eval::blank_as_zero);
                let arrays = evaluator.take_arrays();
                let is_uncalculated = evaluator.take_uncalculated();
                let referenced = evaluator.into_referenced_values();
                provider.take_error()?;
                let result = match evaluated {
                    _ if is_uncalculated => {
                        provider.kept_value(&coord.sheet, coord.col, coord.row)?
                    }
                    Ok(result) => result,
                    Err(error) => {
                        let cached = formula_error_to_cached_value(&error).ok_or(error)?;
                        budget.charge_output_bytes(text_bytes(&cached))?;
                        let result = Operand::Scalar(cached.clone());
                        match calculations[idx] {
                            Calculation::Cells(area) => {
                                provider.push_array(slot.sheet_idx, area, result)?;
                            }
                            Calculation::Spill => {
                                provider.place_spill(&coord.sheet, coord.col, coord.row, result)?;
                            }
                            _ => {}
                        }
                        cached
                    }
                };
                for (sheet, col, row, result) in arrays {
                    provider.push_named_array(&sheet, col, row, result)?;
                }
                // The order puts every precedent first that the formula names,
                // so only cells selected during the evaluation are left.
                for (sheet, col, row, value) in referenced {
                    let slot = provider.formula_slot(&sheet, col, row)?;
                    provider.push_or_keep(slot, col, row, value);
                    calculated_early += 1;
                }
                provider.push_or_keep(slot, coord.col, coord.row, result);
                if has_spills {
                    provider.note_calculated_spills();
                }
            }
            if !has_spills || pass == MAX_SPILL_PASSES || !provider.has_moved_spills() {
                break;
            }
            let is_random = *has_random_numbers.get_or_insert_with(|| {
                let names = ["RAND", "RANDARRAY", "RANDBETWEEN"];
                parsed_cells
                    .iter()
                    .any(|(_, expr)| calls_one_of(expr, &names))
            });
            if !is_random && !provider.has_early_readers(&parsed_cells)? {
                break;
            }
            pass += 1;
            provider.is_random = is_random;
            provider.start_again(kept_count);
        }
        let arrays = provider.take_arrays()?;
        let results = provider.into_results();
        drop(parsed_cells);

        // Everything that can fail is done before the first cell changes.
        let mut added: Vec<(usize, Vec<(u32, Cell)>)> = Vec::new();
        for array in &arrays {
            let sheet_idx = &array.sheet_idx;
            let ws = self.worksheets[*sheet_idx].1.get().ok_or_else(|| {
                Error::Internal("array formula sheet is not hydrated".to_string())
            })?;
            let cells = new_array_cells(&ws.sheet_data.rows, array.area, &array.result, &budget)?;
            match added.last_mut() {
                Some((last, all)) if last == sheet_idx => all.extend(cells),
                _ => added.push((*sheet_idx, cells)),
            }
        }
        for (_, cells) in &mut added {
            cells.sort_by_key(|(row, cell)| (*row, cell.col));
        }

        // Write results back directly to the XML cells, preserving the
        // formula element and storing the computed value in the v/t fields.
        // No sheet was mutated since the slots were recorded, so each slot
        // still addresses its formula cell. Text results move into the cell.
        for (slot, col, row, result) in results {
            let sheet_idx = slot.sheet_idx;
            let ws = self.worksheets[sheet_idx].1.get_mut().ok_or_else(|| {
                Error::Internal(format!(
                    "formula result sheet '{}' is not hydrated",
                    sheet_names[sheet_idx]
                ))
            })?;
            let cell = ws
                .sheet_data
                .rows
                .get_mut(slot.row_pos as usize)
                .and_then(|row| row.cells.get_mut(slot.cell_pos as usize))
                .ok_or_else(|| {
                    Error::Internal(format!(
                        "formula result cell at column {col} row {row} is missing"
                    ))
                })?;
            if store_result(cell, result) {
                self.mark_sheet_dirty(sheet_idx);
            }
        }
        // The cells that a dynamic array has left can belong to another one now.
        for array in arrays.iter().filter(|array| array.is_moved()) {
            let ws = self.worksheets[array.sheet_idx]
                .1
                .get_mut()
                .ok_or_else(|| {
                    Error::Internal("array formula sheet is not hydrated".to_string())
                })?;
            array.move_range(&mut ws.sheet_data.rows);
            self.array_ranges.forget(array.sheet_idx);
            self.mark_sheet_dirty(array.sheet_idx);
        }
        for array in &arrays {
            let ws = self.worksheets[array.sheet_idx]
                .1
                .get_mut()
                .ok_or_else(|| {
                    Error::Internal("array formula sheet is not hydrated".to_string())
                })?;
            if store_array(&mut ws.sheet_data.rows, array.area, &array.result) {
                self.mark_sheet_dirty(array.sheet_idx);
            }
        }
        for (sheet_idx, cells) in added {
            if cells.is_empty() {
                continue;
            }
            let ws = self.worksheets[sheet_idx].1.get_mut().ok_or_else(|| {
                Error::Internal("array formula sheet is not hydrated".to_string())
            })?;
            insert_cells(&mut ws.sheet_data.rows, cells);
            self.mark_sheet_dirty(sheet_idx);
        }
        let moved: Vec<_> = arrays.iter().filter(|array| array.is_moved()).collect();
        for arrays in moved.chunk_by(|left, right| left.sheet_idx == right.sheet_idx) {
            let sheet = arrays.first().map(|array| array.sheet_idx);
            let sheet = sheet.and_then(|sheet_idx| self.worksheets.get_mut(sheet_idx));
            if let Some(ws) = sheet.and_then(|(_, ws)| ws.get_mut()) {
                remove_blank_cells(ws, arrays.iter().map(|array| array.stored));
            }
        }

        Ok(())
    }

    /// Return `(col, row)` pairs for all occupied cells on the named sheet.
    pub fn get_occupied_cells(&self, sheet: &str) -> Result<Vec<(u32, u32)>> {
        let ws = self.worksheet_ref(sheet)?;
        let mut cells = Vec::new();
        for row in &ws.sheet_data.rows {
            for cell in &row.cells {
                if let Ok((c, r)) = cell_name_to_coordinates(cell.r.as_str()) {
                    cells.push((c, r));
                }
            }
        }
        Ok(cells)
    }
}

/// Position of a formula cell recorded by `calculate_all` so the computed
/// result can be written back without searching the sheet.
#[derive(Clone, Copy)]
pub(super) struct FormulaCellSlot {
    pub(super) sheet_idx: usize,
    pub(super) row_pos: u32,
    pub(super) cell_pos: u32,
}

/// A parsed stored formula, as [`WorkbookCellProvider::parse_stored`]
/// classifies it.
enum StoredFormula {
    /// The expression to calculate, and how.
    Calculated(Expr, Calculation),
    /// The cached value of a formula that SheetKit cannot calculate.
    Kept(CellValue),
}

/// Whether `calculate_all` looks at the cell of `formula`: it has formula
/// text or shares the text of another cell. A data table has neither.
fn has_formula(formula: &CellFormula) -> bool {
    formula
        .value
        .as_deref()
        .is_some_and(|text| !text.is_empty())
        || crate::formula::shared::follower_group(formula).is_some()
}

/// The length of the formulas whose trees are dropped by recursion, which is faster than
/// [`ReleaseOnDrop`].
const MAX_SHALLOW_FORMULA_BYTES: usize = 256;

/// How often `calculate_all` calculates all formulas at most because dynamic arrays grow
/// or shrink. The last time all of them keep their stored results.
const MAX_SPILL_PASSES: u32 = 16;

/// How often a dynamic array can fill other cells than the time before until its size
/// counts as random, so that it keeps its stored results. Applies to workbooks with
/// random numbers only: an array that follows others can change its size more often.
const MAX_SPILL_MOVES: u32 = 4;

/// The result of an array formula over several cells or of a dynamic array.
struct ArrayResult {
    sheet_idx: usize,
    /// The cells that the file stores for the formula.
    stored: CellArea,
    /// The cells that it fills, from the same first cell on.
    area: CellArea,
    /// The name of the range `area`, if it is not the stored one.
    reference: Option<String>,
    result: Operand,
    /// Whether it is a dynamic array that shows #SPILL! and has to be marked for it.
    is_blocked: bool,
}

impl ArrayResult {
    /// Whether the formula itself changes, and not only the values.
    fn is_moved(&self) -> bool {
        self.reference.is_some() || self.is_blocked
    }

    /// Writes the range that the formula fills to its cell in the sorted `rows` of the
    /// sheet, and takes its former values out of the stored range. No cell moves.
    fn move_range(&self, rows: &mut [sheetkit_xml::worksheet::Row]) {
        let stored = self.stored;
        let first = rows.partition_point(|row| row.r < stored.min_row);
        let rows = rows[first..].iter_mut();
        for row in rows.take_while(|row| row.r <= stored.max_row) {
            let start = row.cells.partition_point(|cell| cell.col < stored.min_col);
            let cells = row.cells[start..].iter_mut();
            for cell in cells.take_while(|cell| cell.col <= stored.max_col) {
                if (cell.col, row.r) != (stored.min_col, stored.min_row) {
                    cell.f = None;
                    cell.v = None;
                    cell.is = None;
                    cell.t = CellTypeTag::None;
                    cell.update_meta(|meta| meta.vm = 0);
                } else if let Some(formula) = &mut cell.f {
                    if self.is_blocked {
                        mark_blocked(formula);
                    }
                    if let Some(reference) = &self.reference {
                        formula.reference = Some(reference.clone());
                    }
                }
            }
        }
    }
}

/// Writes `value`, a calculated result, into the value of `cell`. Returns whether the
/// cell changed.
fn store_result(cell: &mut Cell, value: CellValue) -> bool {
    let (new_v, new_t) = match value {
        CellValue::Number(n) => (Some(n.to_string()), CellTypeTag::None),
        CellValue::String(s) => (Some(s), CellTypeTag::FormulaString),
        CellValue::Bool(b) => (
            Some(if b { "1".to_string() } else { "0".to_string() }),
            CellTypeTag::Boolean,
        ),
        CellValue::Error(e) => (Some(stored_error_code(&e).to_string()), CellTypeTag::Error),
        // Evaluation works on stored serials, so none is converted.
        CellValue::Date(n) => (Some(n.to_string()), CellTypeTag::None),
        _ => return false,
    };
    let is_changed = cell.v != new_v || cell.t != new_t;
    if is_changed {
        cell.v = new_v;
        cell.t = new_t;
        cell.is = None;
        // The value metadata describes the replaced value; the cell metadata
        // (dynamic array) belongs to the formula.
        cell.update_meta(|meta| meta.vm = 0);
    }
    is_changed
}

/// The value of the cell `(col, row)` of `area`, which an array formula with the result
/// `result` fills.
fn array_value(area: CellArea, result: &Operand, col: u32, row: u32) -> CellValue {
    let row = row.saturating_sub(area.min_row) as usize;
    result.shown(row, col.saturating_sub(area.min_col) as usize)
}

/// Whether `formula` calculates its cell. The other cells of an array formula with a
/// volatile function have one without text in files of Excel.
fn is_own_formula(formula: &CellFormula) -> bool {
    has_formula(formula) || formula.t.is_some()
}

/// Whether a cell of `area` other than the first one has a formula of its own.
fn holds_other_formula(
    rows: &[sheetkit_xml::worksheet::Row],
    area: CellArea,
    budget: &crate::formula::budget::FormulaBudget,
) -> Result<bool> {
    let first = rows.partition_point(|row| row.r < area.min_row);
    let last = rows.partition_point(|row| row.r <= area.max_row);
    let rows = rows.get(first..last).unwrap_or_default();
    let columns = area
        .width()
        .min(rows.iter().map(|row| row.cells.len()).max().unwrap_or(0) as u64);
    budget.charge_evaluation_steps(1 + (rows.len() as u64).saturating_mul(1 + columns) / 8)?;
    Ok(rows.iter().any(|row| {
        let start = row.cells.partition_point(|cell| cell.col < area.min_col);
        let cells = row.cells[start..].iter();
        cells
            .take_while(|cell| cell.col <= area.max_col)
            .any(|cell| {
                cell.f.as_deref().is_some_and(is_own_formula)
                    && (cell.col, row.r) != (area.min_col, area.min_row)
            })
    }))
}

/// How many cells of `area` the sorted `rows` store.
fn count_stored_cells(rows: &[sheetkit_xml::worksheet::Row], area: CellArea) -> u64 {
    let first = rows.partition_point(|row| row.r < area.min_row);
    let rows = rows[first..].iter().take_while(|row| row.r <= area.max_row);
    rows.map(|row| {
        let start = row.cells.partition_point(|cell| cell.col < area.min_col);
        let cells = &row.cells[start..];
        cells.partition_point(|cell| cell.col <= area.max_col) as u64
    })
    .sum()
}

/// The cells of `area` that the sorted `rows` of a sheet do not store, in order, each
/// with its row and its value out of `result`, that of the array formula that fills
/// `area`. Charges `budget` for the values of all cells, and for these cells
/// themselves, before any is made.
fn new_array_cells(
    rows: &[sheetkit_xml::worksheet::Row],
    area: CellArea,
    result: &Operand,
    budget: &crate::formula::budget::FormulaBudget,
) -> Result<Vec<(u32, Cell)>> {
    budget.charge_range_cells(area.len())?;
    let missing = area.len().saturating_sub(count_stored_cells(rows, area));
    budget.charge_output_bytes(missing.saturating_mul(std::mem::size_of::<Cell>() as u64))?;
    let mut added = Vec::new();
    added
        .try_reserve_exact(missing as usize)
        .map_err(|_| Error::Internal("array formula cell allocation failed".to_string()))?;
    let mut next_row = rows.partition_point(|row| row.r < area.min_row);
    for row in area.min_row..=area.max_row {
        let mut stored: &[Cell] = &[];
        if let Some(found) = rows.get(next_row).filter(|found| found.r == row) {
            next_row += 1;
            let start = found.cells.partition_point(|cell| cell.col < area.min_col);
            stored = &found.cells[start..];
        }
        for col in area.min_col..=area.max_col {
            let value = array_value(area, result, col, row);
            budget.charge_output_bytes(text_bytes(&value))?;
            if stored.first().is_some_and(|cell| cell.col == col) {
                stored = &stored[1..];
                continue;
            }
            let mut cell = Cell {
                r: crate::utils::cell_ref::compact_cell_ref(col, row)?,
                col,
                ..Default::default()
            };
            store_result(&mut cell, value);
            added.push((row, cell));
        }
    }
    Ok(added)
}

/// Writes `result` into the cells of `area` that the sorted `rows` store, apart from the
/// first one, which holds the array formula. Returns whether one changed.
fn store_array(
    rows: &mut [sheetkit_xml::worksheet::Row],
    area: CellArea,
    result: &Operand,
) -> bool {
    let mut is_changed = false;
    let first = rows.partition_point(|row| row.r < area.min_row);
    for row in rows[first..].iter_mut() {
        if row.r > area.max_row {
            break;
        }
        let start = row.cells.partition_point(|cell| cell.col < area.min_col);
        for cell in row.cells[start..].iter_mut() {
            if cell.col > area.max_col {
                break;
            }
            if (cell.col, row.r) != (area.min_col, area.min_row) {
                is_changed |= store_result(cell, array_value(area, result, cell.col, row.r));
            }
        }
    }
    is_changed
}

/// Inserts `added`, cells with their rows, in order, into the sorted `rows` of a sheet,
/// which store none of them.
fn insert_cells(rows: &mut Vec<sheetkit_xml::worksheet::Row>, added: Vec<(u32, Cell)>) {
    let mut new_rows: Vec<sheetkit_xml::worksheet::Row> = Vec::new();
    let mut added = added.into_iter().peekable();
    while let Some((number, cell)) = added.next() {
        let mut cells = vec![cell];
        while let Some((_, cell)) = added.next_if(|&(row, _)| row == number) {
            cells.push(cell);
        }
        match rows.binary_search_by_key(&number, |row| row.r) {
            Ok(position) => {
                let row = &mut rows[position];
                row.cells.append(&mut cells);
                // Merges the two sorted parts.
                row.cells.sort_by_key(|cell| cell.col);
            }
            Err(_) => {
                let mut row = crate::workbook::cell_ops::new_row(number);
                row.cells = cells;
                new_rows.push(row);
            }
        }
    }
    if !new_rows.is_empty() {
        rows.append(&mut new_rows);
        rows.sort_by_key(|row| row.r);
    }
}

/// Bytes of the text that `value` holds.
fn text_bytes(value: &CellValue) -> u64 {
    match value {
        CellValue::String(text) | CellValue::Error(text) => text.len() as u64,
        CellValue::RichString(runs) => runs
            .iter()
            .map(|run| run.text.len() as u64)
            .fold(0_u64, u64::saturating_add),
        _ => 0,
    }
}

/// Bytes charged for copying `value` out of a cell, the same as
/// [`cell_cloned_payload_bytes`](crate::row::cell_cloned_payload_bytes)
/// charges for the stored cell, without the cached result of a formula.
fn read_bytes(value: &CellValue) -> u64 {
    match value {
        CellValue::Formula { expr, .. } => (expr.len() + std::mem::size_of::<CellValue>()) as u64,
        value => text_bytes(value),
    }
}

/// Rows held by one page of [`DecodedCells`].
const PAGE_ROWS: usize = 64;

/// Cells that a calculation decodes before [`DecodedCells`] keeps any. A
/// formula that reads a few cells does not pay for a page.
const UNCACHED_READS: usize = 256;

/// Bytes that [`DecodedCells`] holds before it stops taking values. Every
/// value can be decoded again, so reaching this costs time only.
const MAX_DECODED_BYTES: usize = 64 * 1024 * 1024;

/// One decoded column in pages of [`PAGE_ROWS`] rows.
type DecodedColumn = Vec<DecodedPage>;

/// The decoded cells of one page. Numbers and blanks, most cells that
/// formulas read, are kept without a whole [`CellValue`] each.
#[derive(Clone, Default)]
struct DecodedPage {
    /// The blank cells, one bit for each of the [`PAGE_ROWS`] rows.
    blanks: u64,
    /// The rows whose value is in `numbers`, one bit each.
    is_number: u64,
    numbers: Option<Box<[f64; PAGE_ROWS]>>,
    /// Every other value; `None` is a cell that is not kept here.
    others: Option<Box<[Option<CellValue>]>>,
}

/// Stored cell values decoded during one calculation, so that a range read
/// by many formulas is searched and parsed once. The memory is bounded by
/// [`MAX_DECODED_BYTES`]; copies handed out are charged on every read.
#[derive(Default)]
struct DecodedCells {
    /// Columns by sheet index and 1-based column number.
    sheets: Vec<Vec<DecodedColumn>>,
    bytes: usize,
    /// Plain values offered so far, up to [`UNCACHED_READS`].
    offered: usize,
}

impl DecodedCells {
    /// The value of a cell that was read before.
    #[inline(always)]
    fn get(&self, sheet_idx: usize, col: u32, row: u32) -> Option<std::borrow::Cow<'_, CellValue>> {
        use std::borrow::Cow;

        let row = row as usize;
        let page = self
            .sheets
            .get(sheet_idx)?
            .get(col as usize)?
            .get(row / PAGE_ROWS)?;
        let row = row % PAGE_ROWS;
        if page.is_number & (1 << row) != 0 {
            let numbers = page.numbers.as_deref()?;
            return Some(Cow::Owned(CellValue::Number(numbers[row])));
        }
        if page.blanks & (1 << row) != 0 {
            return Some(Cow::Owned(CellValue::Empty));
        }
        page.others.as_deref()?[row].as_ref().map(Cow::Borrowed)
    }

    /// Keeps a copy of `value`, the first one for its cell, unless the memory
    /// bound is reached or it is among the first [`UNCACHED_READS`] `plain`
    /// ones. A value that is not plain took parsing a formula.
    fn insert(&mut self, sheet_idx: usize, col: u32, row: u32, value: &CellValue, plain: bool) {
        /// Lengthens `items` so that `index` is valid; returns the bytes added.
        fn grow<T: Clone + Default>(items: &mut Vec<T>, index: usize) -> usize {
            let added = (index + 1).saturating_sub(items.len());
            if added > 0 {
                items.resize(index + 1, T::default());
            }
            added * std::mem::size_of::<T>()
        }

        if plain && self.offered < UNCACHED_READS {
            self.offered += 1;
            return;
        }
        if self.bytes >= MAX_DECODED_BYTES {
            return;
        }
        let row = row as usize;
        self.bytes += grow(&mut self.sheets, sheet_idx);
        let columns = &mut self.sheets[sheet_idx];
        self.bytes += grow(columns, col as usize);
        let column = &mut columns[col as usize];
        self.bytes += grow(column, row / PAGE_ROWS);
        let page = &mut column[row / PAGE_ROWS];
        let row = row % PAGE_ROWS;
        match value {
            CellValue::Empty => page.blanks |= 1 << row,
            CellValue::Number(number) => {
                page.is_number |= 1 << row;
                page.numbers.get_or_insert_with(|| {
                    self.bytes += PAGE_ROWS * std::mem::size_of::<f64>();
                    Box::new([0.0; PAGE_ROWS])
                })[row] = *number;
            }
            value => {
                let others = page.others.get_or_insert_with(|| {
                    self.bytes += PAGE_ROWS * std::mem::size_of::<Option<CellValue>>();
                    vec![None; PAGE_ROWS].into_boxed_slice()
                });
                self.bytes += read_bytes(value) as usize;
                others[row] = Some(value.clone());
            }
        }
    }

    /// Drops the values of the cells of `area`, which a dynamic array has filled.
    fn forget(&mut self, sheet_idx: usize, area: CellArea) {
        let Some(columns) = self.sheets.get_mut(sheet_idx) else {
            return;
        };
        let columns = columns.iter_mut().skip(area.min_col as usize);
        for column in columns.take(area.width() as usize) {
            let first = area.min_row as usize / PAGE_ROWS;
            let last = area.max_row as usize / PAGE_ROWS;
            for (number, page) in column.iter_mut().enumerate().take(last + 1).skip(first) {
                for row in 0..PAGE_ROWS {
                    let position = (number * PAGE_ROWS + row) as u32;
                    if (area.min_row..=area.max_row).contains(&position) {
                        page.blanks &= !(1 << row);
                        page.is_number &= !(1 << row);
                        if let Some(others) = &mut page.others {
                            others[row] = None;
                        }
                    }
                }
            }
        }
    }
}

/// Formula data provider that reads cells directly from the workbook.
///
/// The cells that an array formula of another cell fills read as its elements.
///
/// A cell is converted only when the evaluator asks for it, and values that
/// are read again come from [`DecodedCells`]. Rows and cells are found by
/// binary search on their sorted row numbers and cached columns. A formula
/// cell reads as its formula, with the text of its master for a
/// shared-formula follower, or as its cached value when SheetKit cannot
/// calculate it. Deciding that parses the formula, once;
/// [`ParsedFormulas`](crate::formula::eval::ParsedFormulas) hands the tree
/// over. Every cell of a sheet that does not exist reads as `#REF!`.
/// Dates are the serials that the workbook stores, not 1900 serials.
/// Results recorded with [`WorkbookCellProvider::push_result`]
/// shadow the stored cell values; the provider holds the only copy of each
/// until [`WorkbookCellProvider::into_results`] hands them back for
/// write-back. The string payload of every returned value
/// is charged before it is copied, on the calculation's own budget, against
/// `operation_read_bytes` and the current formula's `per_formula_read_bytes`
/// window.
/// [`CellDataProvider`](crate::formula::eval::CellDataProvider) cannot
/// return errors, so the first conversion or limit failure is recorded, later
/// reads return [`CellValue::Empty`], and [`WorkbookCellProvider::take_error`]
/// reports the failure once evaluation finishes.
pub(super) struct WorkbookCellProvider<'a, 's> {
    workbook: &'a Workbook,
    /// Sheets and their name lookup, built on the first cell read.
    sheets: std::cell::OnceCell<ProviderSheets<'a>>,
    /// Index into `values` of the latest result for `(sheet, col, row)`.
    results: HashMap<(usize, u32, u32), usize>,
    /// Per sheet index, the smallest area holding every recorded result, so
    /// that reads outside it skip hashing into `results`.
    result_bounds: Vec<Option<crate::formula::eval::CellArea>>,
    /// Results in the order they were computed, with their write-back slots;
    /// a value from [`keep_value`](Self::keep_value) has none.
    values: Vec<(Option<FormulaCellSlot>, u32, u32, CellValue)>,
    /// The array formulas over several cells and the dynamic arrays met so far, by
    /// sheet index and first cell.
    arrays: std::cell::RefCell<HashMap<(usize, u32, u32), ArrayFormula>>,
    /// The dynamic arrays calculated so far.
    spills: std::cell::RefCell<Spills>,
    /// Whether a formula has random numbers. Known after the first pass in which dynamic
    /// arrays fill other cells than before.
    is_random: bool,
    /// The merged ranges and the tables of the sheets asked for so far, into which no
    /// array spills.
    barriers: std::cell::RefCell<HashMap<usize, Rc<[FilledCells<()>; 2]>>>,
    /// The cells of all tables by sheet index, read once.
    table_areas: std::cell::OnceCell<HashMap<usize, Vec<CellArea>>>,
    /// The stored values of formulas that their evaluation found impossible to
    /// calculate, until [`push_or_keep`](Self::push_or_keep) records them.
    kept: std::cell::RefCell<HashMap<(usize, u32, u32), CellValue>>,
    /// The defined names and tables, collected for the first formula that needs
    /// them; `None` when a table cannot be read.
    names: std::cell::OnceCell<Option<Names<'a>>>,
    /// Whether a filter is active on the sheets asked for so far.
    filtered: std::cell::RefCell<HashMap<usize, bool>>,
    /// Stored cells decoded so far.
    decoded: std::cell::RefCell<DecodedCells>,
    /// The tree of the formula read last, until the evaluator takes it.
    parsed: std::cell::RefCell<Option<ParsedFormula>>,
    current_sheet: &'s str,
    /// The lookup's answer for `current_sheet`, once a read has asked.
    current_sheet_idx: std::cell::Cell<Option<Option<usize>>>,
    budget: &'a crate::formula::budget::FormulaBudget,
    error: std::cell::RefCell<Option<Error>>,
}

/// What a [`WorkbookCellProvider`] knows about an array formula over several cells or a
/// dynamic array.
enum ArrayFormula {
    /// SheetKit cannot calculate it, so that its cells read as they are stored.
    Kept,
    /// It has no result yet. A dynamic array may fill other cells once it has one.
    Waiting(CellArea),
    Calculated(CellArea, Operand),
}

/// The sheet index, column, and row of the first cell of an array formula.
type ArrayKey = (usize, u32, u32);

/// The dynamic arrays that have a result.
#[derive(Default)]
struct Spills {
    placed: HashMap<ArrayKey, PlacedSpill>,
    /// Those that [`note_calculated_spills`] has not seen yet.
    ///
    /// [`note_calculated_spills`]: WorkbookCellProvider::note_calculated_spills
    new: Vec<ArrayKey>,
    /// How often each array filled other cells than the time before.
    moves: HashMap<ArrayKey, u32>,
    /// The arrays that fill more cells than the file stores for them, by sheet index
    /// and column: the last row and the key of each by its first row. No two share a
    /// cell.
    grown: HashMap<(usize, u32), BTreeMap<u32, (u32, ArrayKey)>>,
    /// The arrays that an evaluation found impossible to calculate, with the cells that
    /// the file stores for them.
    kept: Vec<(ArrayKey, CellArea)>,
}

/// Where a dynamic array has put its result.
struct PlacedSpill {
    /// The cells that the file stores for it.
    stored: CellArea,
    /// The cells that it filled in the pass before, or the stored ones.
    before: CellArea,
    /// The cells that a result fills which is in the way of other content.
    wanted: Option<CellArea>,
    is_blocked: bool,
    /// How many results were recorded when its own was.
    recorded: usize,
}

impl Spills {
    /// Lists the cells of the array `key`, which are `area` now and were `before`, if they
    /// are more than `stored`.
    fn list(&mut self, key: ArrayKey, before: CellArea, area: CellArea, stored: CellArea) {
        let is_grown = |area: CellArea| intersection(area, stored) != Some(area);
        if is_grown(before) {
            for col in before.min_col..=before.max_col {
                if let Some(column) = self.grown.get_mut(&(key.0, col)) {
                    if column
                        .get(&before.min_row)
                        .is_some_and(|entry| entry.1 == key)
                    {
                        column.remove(&before.min_row);
                    }
                }
            }
        }
        if is_grown(area) {
            for col in area.min_col..=area.max_col {
                let column = self.grown.entry((key.0, col)).or_default();
                column.insert(area.min_row, (area.max_row, key));
            }
        }
    }

    /// Calls `visit` with every array that fills more cells than the file stores for it
    /// and has one in `area`. An array over several columns can come more than once.
    /// Returns how many columns it looked at.
    fn visit_grown(
        &self,
        sheet_idx: usize,
        area: CellArea,
        mut visit: impl FnMut(ArrayKey),
    ) -> u64 {
        let mut visit_column = |column: &BTreeMap<u32, (u32, ArrayKey)>| {
            for (_, &(last, key)) in column.range(..=area.max_row).rev() {
                if last < area.min_row {
                    break;
                }
                visit(key);
            }
        };
        if self.grown.len() as u64 > area.width() {
            for col in area.min_col..=area.max_col {
                if let Some(column) = self.grown.get(&(sheet_idx, col)) {
                    visit_column(column);
                }
            }
            return area.width();
        }
        for (&(sheet, col), column) in &self.grown {
            if sheet == sheet_idx && (area.min_col..=area.max_col).contains(&col) {
                visit_column(column);
            }
        }
        self.grown.len() as u64
    }
}

/// What a cell that array formulas fill, or have filled, belongs to.
enum ArrayCell {
    /// The array formula that fills these cells.
    Of(CellArea),
    /// A dynamic array has left it, so that it is blank.
    Left,
}

/// The name of `area`, as in `A1` or `A1:B3`.
fn area_name(area: CellArea) -> Result<String> {
    use crate::utils::cell_ref::coordinates_to_cell_name;

    let first = coordinates_to_cell_name(area.min_col, area.min_row)?;
    if area.len() == 1 {
        return Ok(first);
    }
    let last = coordinates_to_cell_name(area.max_col, area.max_row)?;
    Ok(format!("{first}:{last}"))
}

/// The cell `(col, row)` as an area.
fn single_cell(col: u32, row: u32) -> CellArea {
    CellArea {
        min_col: col,
        min_row: row,
        max_col: col,
        max_row: row,
    }
}

/// The area of `rows` by `columns` cells from `(col, row)` on, or `None` when it leaves the
/// grid.
fn area_from(col: u32, row: u32, rows: usize, columns: usize) -> Option<CellArea> {
    let end = |first: u32, count: usize, limit: u32| {
        let last = first.checked_add(u32::try_from(count.max(1) - 1).ok()?)?;
        (last <= limit).then_some(last)
    };
    Some(CellArea {
        min_col: col,
        min_row: row,
        max_col: end(col, columns, MAX_COLUMNS)?,
        max_row: end(row, rows, MAX_ROWS)?,
    })
}

/// Every worksheet of the provider's workbook, by index and by name.
struct ProviderSheets<'a> {
    sheets: Vec<&'a WorksheetXml>,
    lookup: HashMap<&'a str, usize>,
    /// The answers for names that `lookup` does not hold: a sheet spelled in
    /// another case, or `None` when there is no such sheet.
    other_spellings: std::cell::RefCell<HashMap<String, Option<usize>>>,
    /// The shared-formula masters and the array formulas by sheet index, taken from
    /// the workbook when a cell of the sheet is first read.
    formulas: Vec<std::cell::OnceCell<std::sync::Arc<SharedFormulaIndex>>>,
}

impl ProviderSheets<'_> {
    /// The index of the sheet `name`, in any case. An exact match wins.
    #[inline]
    fn index_of(&self, name: &str) -> Option<usize> {
        match self.lookup.get(name) {
            Some(&index) => Some(index),
            None => self.index_of_other_spelling(name),
        }
    }

    #[cold]
    fn index_of_other_spelling(&self, name: &str) -> Option<usize> {
        if let Some(&index) = self.other_spellings.borrow().get(name) {
            return index;
        }
        let index = self
            .lookup
            .iter()
            .filter(|(candidate, _)| crate::sheet::sheet_names_equal(candidate, name))
            .map(|(_, &index)| index)
            .min();
        self.other_spellings
            .borrow_mut()
            .insert(name.to_string(), index);
        index
    }
}

impl<'a, 's> WorkbookCellProvider<'a, 's> {
    /// Hydrates every sheet and returns a provider whose unqualified
    /// references resolve against `current_sheet` and whose reads charge
    /// `budget`, the calculation's own budget.
    pub(super) fn new(
        workbook: &'a Workbook,
        current_sheet: &'s str,
        budget: &'a crate::formula::budget::FormulaBudget,
    ) -> Result<Self> {
        Self::hydrate_sheets(workbook)?;
        Ok(Self::for_hydrated(workbook, current_sheet, budget))
    }

    /// Hydrates every sheet of `workbook`, so hydration errors surface
    /// before evaluation starts.
    fn hydrate_sheets(workbook: &Workbook) -> Result<()> {
        for idx in 0..workbook.worksheets.len() {
            workbook.worksheet_ref_by_index(idx)?;
        }
        Ok(())
    }

    /// Returns a provider for a workbook whose sheets
    /// [`hydrate_sheets`](Self::hydrate_sheets) has hydrated. The sheet lookup
    /// that reads need is built on the first read.
    fn for_hydrated(
        workbook: &'a Workbook,
        current_sheet: &'s str,
        budget: &'a crate::formula::budget::FormulaBudget,
    ) -> Self {
        Self {
            workbook,
            sheets: std::cell::OnceCell::new(),
            results: HashMap::new(),
            result_bounds: Vec::new(),
            values: Vec::new(),
            arrays: std::cell::RefCell::default(),
            spills: std::cell::RefCell::default(),
            is_random: false,
            barriers: std::cell::RefCell::default(),
            table_areas: std::cell::OnceCell::new(),
            kept: std::cell::RefCell::default(),
            names: std::cell::OnceCell::new(),
            filtered: std::cell::RefCell::default(),
            decoded: std::cell::RefCell::default(),
            parsed: std::cell::RefCell::default(),
            current_sheet,
            current_sheet_idx: std::cell::Cell::new(None),
            budget,
            error: std::cell::RefCell::new(None),
        }
    }

    /// Returns the sheets and their lookup, building them on first use.
    #[inline]
    fn sheets(&self) -> Result<&ProviderSheets<'a>> {
        match self.sheets.get() {
            Some(sheets) => Ok(sheets),
            None => self.build_sheets(),
        }
    }

    /// Builds the sheets and their lookup; the first read calls it.
    #[cold]
    fn build_sheets(&self) -> Result<&ProviderSheets<'a>> {
        let workbook = self.workbook;
        let allocation = || Error::Internal("formula sheet allocation failed".to_string());
        let mut sheets = Vec::new();
        sheets
            .try_reserve_exact(workbook.worksheets.len())
            .map_err(|_| allocation())?;
        let mut lookup = HashMap::new();
        lookup
            .try_reserve(workbook.worksheets.len())
            .map_err(|_| allocation())?;
        for (idx, (name, _)) in workbook.worksheets.iter().enumerate() {
            sheets.push(workbook.worksheet_ref_by_index(idx)?);
            lookup.insert(name.as_str(), idx);
        }
        Ok(self.sheets.get_or_init(|| ProviderSheets {
            formulas: sheets.iter().map(|_| Default::default()).collect(),
            sheets,
            lookup,
            other_spellings: Default::default(),
        }))
    }

    /// Changes the sheet that unqualified references resolve against.
    pub(super) fn set_current_sheet(&mut self, sheet: &'s str) {
        self.current_sheet = sheet;
        self.current_sheet_idx.set(None);
    }

    /// Returns the index of `sheet`, from the cache when it is the current
    /// sheet, where nearly every read points.
    #[inline]
    fn sheet_index(&self, sheets: &ProviderSheets<'a>, sheet: &str) -> Option<usize> {
        if sheet != self.current_sheet {
            return sheets.index_of(sheet);
        }
        if let Some(index) = self.current_sheet_idx.get() {
            return index;
        }
        let index = sheets.index_of(sheet);
        self.current_sheet_idx.set(Some(index));
        index
    }

    /// Reserves room for `count` more results so recording them never
    /// reallocates.
    fn reserve_results(&mut self, count: usize) -> Result<()> {
        let error = || Error::Internal("formula result allocation failed".to_string());
        self.values.try_reserve(count).map_err(|_| error())?;
        let sheet_count = self.workbook.worksheets.len();
        if self.result_bounds.len() < sheet_count {
            self.result_bounds
                .try_reserve_exact(sheet_count)
                .map_err(|_| error())?;
            self.result_bounds.resize(sheet_count, None);
        }
        self.results.try_reserve(count).map_err(|_| error())
    }

    /// Records the computed value of the formula cell at `slot`, `(col,
    /// row)`; later reads of that cell return it.
    pub(super) fn push_result(
        &mut self,
        slot: FormulaCellSlot,
        col: u32,
        row: u32,
        value: CellValue,
    ) {
        self.record(Some(slot), slot.sheet_idx, col, row, value);
    }

    /// Makes later reads of a formula cell return `value`, its cached value,
    /// which is not written back.
    fn keep_value(&mut self, sheet_idx: usize, col: u32, row: u32, value: CellValue) {
        self.record(None, sheet_idx, col, row, value);
    }

    /// Records `value` as the result of the formula cell at `slot`, `(col, row)`,
    /// or as its cached value if [`keep_stored`] was asked for that.
    ///
    /// [`keep_stored`]: crate::formula::eval::ParsedFormulas::keep_stored
    fn push_or_keep(&mut self, slot: FormulaCellSlot, col: u32, row: u32, value: CellValue) {
        // Almost always empty, and a removal computes a hash all the same.
        let kept = self.kept.get_mut();
        if !kept.is_empty() && kept.remove(&(slot.sheet_idx, col, row)).is_some() {
            self.keep_value(slot.sheet_idx, col, row, value);
        } else {
            self.push_result(slot, col, row, value);
        }
    }

    fn record(
        &mut self,
        slot: Option<FormulaCellSlot>,
        sheet_idx: usize,
        col: u32,
        row: u32,
        value: CellValue,
    ) {
        self.results
            .insert((sheet_idx, col, row), self.values.len());
        self.values.push((slot, col, row, value));
        if self.result_bounds.len() <= sheet_idx {
            self.result_bounds.resize(sheet_idx + 1, None);
        }
        let bounds = &mut self.result_bounds[sheet_idx];
        *bounds = Some(match *bounds {
            Some(area) => crate::formula::eval::CellArea {
                min_col: area.min_col.min(col),
                max_col: area.max_col.max(col),
                min_row: area.min_row.min(row),
                max_row: area.max_row.max(row),
            },
            None => crate::formula::eval::CellArea {
                min_col: col,
                max_col: col,
                min_row: row,
                max_row: row,
            },
        });
    }

    /// Returns the recorded result for `(sheet_idx, col, row)`, if any.
    #[inline]
    fn recorded_result(&self, sheet_idx: usize, col: u32, row: u32) -> Option<&CellValue> {
        let bounds = self.result_bounds.get(sheet_idx).copied().flatten()?;
        if !bounds.contains(col, row) {
            return None;
        }
        self.results
            .get(&(sheet_idx, col, row))
            .and_then(|&index| self.values.get(index))
            .map(|(_, _, _, value)| value)
    }

    /// Returns every result to write back, in computation order.
    fn into_results(self) -> impl Iterator<Item = (FormulaCellSlot, u32, u32, CellValue)> {
        self.values
            .into_iter()
            .filter_map(|(slot, col, row, value)| Some((slot?, col, row, value)))
    }

    /// The position of the stored formula cell `(col, row)` on `sheet`.
    fn formula_slot(&self, sheet: &str, col: u32, row: u32) -> Result<FormulaCellSlot> {
        let sheets = self.sheets()?;
        let position = self.sheet_index(sheets, sheet).and_then(|sheet_idx| {
            let rows = &sheets.sheets[sheet_idx].sheet_data.rows;
            let (row_pos, cell_pos) = stored_cell_position(rows, col, row)?;
            Some(FormulaCellSlot {
                sheet_idx,
                row_pos: row_pos as u32,
                cell_pos: cell_pos as u32,
            })
        });
        position.ok_or_else(|| Error::Internal("referenced formula is not stored".to_string()))
    }

    /// The shared formulas and array formulas of the sheet at `sheet_idx`.
    #[inline]
    fn formula_index<'i>(
        &self,
        sheets: &'i ProviderSheets<'a>,
        sheet_idx: usize,
    ) -> Result<&'i SharedFormulaIndex> {
        let index = &sheets.formulas[sheet_idx];
        if let Some(index) = index.get() {
            return Ok(index);
        }
        let found = self.workbook.shared_formula_index(sheet_idx)?;
        Ok(index.get_or_init(|| found))
    }

    /// What the cell `(col, row)` belongs to when an array formula over several cells or
    /// a dynamic array has a part in it. `None` when there is none or its cells read as
    /// they are stored.
    fn array_cell(
        &self,
        sheets: &ProviderSheets<'a>,
        sheet_idx: usize,
        col: u32,
        row: u32,
    ) -> Result<Option<ArrayCell>> {
        let index = self.formula_index(sheets, sheet_idx)?.arrays();
        if index.is_empty() {
            return Ok(None);
        }
        let mut has_left = false;
        if let Some(&listed) = index.find(col, row) {
            match self.current_area(sheets, sheet_idx, listed) {
                None => return Ok(None),
                Some(area) if area.contains(col, row) => return Ok(Some(ArrayCell::Of(area))),
                Some(_) => has_left = true,
            }
        }
        let mut found = None;
        let spills = self.spills.borrow();
        if !spills.grown.is_empty() {
            spills.visit_grown(sheet_idx, single_cell(col, row), |key| {
                found = found.or(self.grown_area(key).filter(|area| area.contains(col, row)));
            });
        }
        Ok(match found {
            Some(area) => Some(ArrayCell::Of(area)),
            None => has_left.then_some(ArrayCell::Left),
        })
    }

    /// The cells that an array formula fills as far as is known, where `listed` is what
    /// the index of the sheet says about it. `None` when its cells read as they are
    /// stored.
    fn current_area(
        &self,
        sheets: &ProviderSheets<'a>,
        sheet_idx: usize,
        listed: (CellArea, u32),
    ) -> Option<CellArea> {
        let (stored, record) = listed;
        let (col, row) = (stored.min_col, stored.min_row);
        match self.arrays.borrow().get(&(sheet_idx, col, row)) {
            Some(ArrayFormula::Kept) => None,
            Some(ArrayFormula::Waiting(area) | ArrayFormula::Calculated(area, _)) => Some(*area),
            None => {
                // The index may be older than the last write to the cell.
                let cell = find_stored_cell(&sheets.sheets[sheet_idx].sheet_data.rows, col, row);
                let is_there = cell.and_then(|cell| filled_area(cell, row)) == Some(listed)
                    && (record == 0 || self.workbook.is_dynamic_array(record));
                is_there.then_some(stored)
            }
        }
    }

    /// The cells that the array `key`, one that [`Spills`] lists, fills now.
    fn grown_area(&self, key: ArrayKey) -> Option<CellArea> {
        match self.arrays.borrow().get(&key) {
            Some(ArrayFormula::Waiting(area) | ArrayFormula::Calculated(area, _)) => Some(*area),
            _ => None,
        }
    }

    /// What a cell reads as that the array formula of another cell fills: its element,
    /// or a formula without text as long as that formula has no result. `None` for
    /// every other cell.
    #[inline]
    fn array_element(
        &self,
        sheets: &ProviderSheets<'a>,
        sheet_idx: usize,
        col: u32,
        row: u32,
    ) -> Result<Option<CellValue>> {
        match sheets.formulas[sheet_idx].get() {
            Some(index) if index.arrays().is_empty() => Ok(None),
            _ => self.find_array_element(sheets, sheet_idx, col, row),
        }
    }

    /// [`array_element`](Self::array_element) on a sheet that has array formulas,
    /// or may have some.
    #[inline(never)]
    fn find_array_element(
        &self,
        sheets: &ProviderSheets<'a>,
        sheet_idx: usize,
        col: u32,
        row: u32,
    ) -> Result<Option<CellValue>> {
        let area = match self.array_cell(sheets, sheet_idx, col, row)? {
            Some(ArrayCell::Of(area)) => area,
            Some(ArrayCell::Left) => return Ok(Some(CellValue::Empty)),
            None => return Ok(None),
        };
        let master = (area.min_col, area.min_row);
        if (col, row) == master {
            return Ok(None);
        }
        match self.arrays.borrow().get(&(sheet_idx, master.0, master.1)) {
            Some(ArrayFormula::Calculated(area, result)) => {
                let value = array_value(*area, result, col, row);
                self.budget.charge_read_bytes(text_bytes(&value))?;
                Ok(Some(value))
            }
            _ => {
                *self.parsed.borrow_mut() = None;
                Ok(Some(CellValue::Formula {
                    expr: String::new(),
                    result: None,
                }))
            }
        }
    }

    /// Records `result` as that of the array formula that fills `area`, so that later
    /// reads of these cells return its elements.
    fn push_array(&mut self, sheet_idx: usize, area: CellArea, result: Operand) -> Result<()> {
        let slots = std::mem::size_of::<CellValue>() as u64;
        self.budget
            .charge_output_bytes(result.stored_len().saturating_mul(slots))?;
        self.arrays.get_mut().insert(
            (sheet_idx, area.min_col, area.min_row),
            ArrayFormula::Calculated(area, result),
        );
        Ok(())
    }

    /// [`push_array`](Self::push_array) for the array formula of the cell `(col, row)`
    /// on `sheet`.
    fn push_named_array(&mut self, sheet: &str, col: u32, row: u32, result: Operand) -> Result<()> {
        let sheets = self.sheets()?;
        let found = match self.sheet_index(sheets, sheet) {
            Some(sheet_idx) => match self.array_cell(sheets, sheet_idx, col, row)? {
                Some(ArrayCell::Of(area)) => Some((sheet_idx, area)),
                _ => None,
            },
            None => None,
        };
        let (sheet_idx, area) =
            found.ok_or_else(|| Error::Internal("array formula is not stored".to_string()))?;
        self.push_array(sheet_idx, area, result)
    }

    /// Hands over the result of every calculated array formula, in the order of the
    /// sheets and cells.
    fn take_arrays(&mut self) -> Result<Vec<ArrayResult>> {
        let mut arrays = Vec::new();
        let placed = std::mem::take(&mut self.spills.get_mut().placed);
        for (key, array) in self.arrays.take() {
            let ArrayFormula::Calculated(area, result) = array else {
                continue;
            };
            let (sheet_idx, col, row) = key;
            let placed = placed.get(&key);
            let stored = placed.map_or(area, |placed| placed.stored);
            let is_marked = || {
                let rows = &self.sheets()?.sheets[sheet_idx].sheet_data.rows;
                let formula = find_stored_cell(rows, col, row).and_then(|cell| cell.f.as_deref());
                Ok::<bool, Error>(formula.is_some_and(|formula| formula.ca == Some(true)))
            };
            arrays.push(ArrayResult {
                sheet_idx,
                stored,
                area,
                reference: (area != stored).then(|| area_name(area)).transpose()?,
                result,
                is_blocked: placed.is_some_and(|placed| placed.is_blocked) && !is_marked()?,
            });
        }
        arrays.sort_unstable_by_key(|array| {
            (array.sheet_idx, array.area.min_row, array.area.min_col)
        });
        Ok(arrays)
    }

    /// The cells of the dynamic array in the cell `(col, row)` as far as is known, if
    /// they are more than one.
    fn waiting_area(&self, sheet_idx: usize, col: u32, row: u32) -> Option<CellArea> {
        self.grown_area((sheet_idx, col, row))
            .filter(|area| area.len() > 1)
    }

    /// The value of a formula that cannot be calculated: its stored result, or #VALUE!
    /// without one. Its cells read as they are stored from then on.
    fn kept_value(&self, sheet: &str, col: u32, row: u32) -> Result<CellValue> {
        use crate::formula::eval::ParsedFormulas as _;

        let stored = self.keep_stored(sheet, col, row)?;
        Ok(stored.unwrap_or_else(|| CellValue::Error("#VALUE!".to_string())))
    }

    /// Remembers which results are recorded at the end of the evaluation that has
    /// calculated the latest dynamic arrays.
    fn note_calculated_spills(&mut self) {
        let recorded = self.values.len();
        let spills = self.spills.get_mut();
        for key in spills.new.drain(..) {
            if let Some(placed) = spills.placed.get_mut(&key) {
                placed.recorded = recorded;
            }
        }
    }

    /// Whether a dynamic array fills other cells than the order was made for.
    fn has_moved_spills(&self) -> bool {
        let spills = self.spills.borrow();
        let mut placed = spills.placed.iter();
        placed.any(|(key, placed)| {
            self.grown_area(*key)
                .is_some_and(|now| now != placed.before)
        })
    }

    /// Whether a result can be wrong because a dynamic array fills other cells than the
    /// order was made for: one of `formulas` has read a cell before it was filled, or a
    /// cell that was in the way of a result is free now.
    fn has_early_readers(&self, formulas: &[(CellCoord, Expr)]) -> Result<bool> {
        type Areas<T> = HashMap<usize, Vec<(CellArea, T)>>;

        let spills = self.spills.borrow();
        let (mut grown, mut left): (Areas<usize>, Areas<()>) = Default::default();
        for (key, placed) in &spills.placed {
            let Some(area) = self.grown_area(*key) else {
                continue;
            };
            let shared = intersection(area, placed.before);
            if shared != Some(area) {
                grown
                    .entry(key.0)
                    .or_default()
                    .push((area, placed.recorded));
            }
            if shared != Some(placed.before) {
                left.entry(key.0).or_default().push((placed.before, ()));
            }
        }
        let left = left.into_iter();
        let left: HashMap<usize, FilledCells<()>> = left
            .map(|(sheet_idx, areas)| (sheet_idx, FilledCells::new(areas)))
            .collect();
        for (key, placed) in &spills.placed {
            let (Some(wanted), Some(left)) = (placed.wanted, left.get(&key.0)) else {
                continue;
            };
            let mut is_free = false;
            let compared = left.visit(wanted, |&(area, ())| {
                is_free |= (area.min_col, area.min_row) != (key.1, key.2);
            });
            self.budget.charge_evaluation_steps(1 + compared / 64)?;
            if is_free {
                return Ok(true);
            }
        }
        if grown.is_empty() {
            return Ok(false);
        }
        let sheets = &self.workbook.worksheets;
        let first = grown.values().flatten().map(|area| area.1).max();
        let grown: HashMap<&str, FilledCells<usize>> = grown
            .into_iter()
            .filter_map(|(sheet_idx, areas)| {
                let (name, _) = sheets.get(sheet_idx)?;
                Some((name.as_str(), FilledCells::new(areas)))
            })
            .collect();
        let sheets = self.sheets()?;
        let mut is_early = false;
        visit_readers(formulas, &grown, self.budget, |reader, recorded| {
            let coord = &formulas[reader].0;
            let position = sheets
                .index_of(&coord.sheet)
                .and_then(|sheet_idx| self.results.get(&(sheet_idx, coord.col, coord.row)));
            is_early |= position < recorded.or(first).as_ref();
        })?;
        Ok(is_early)
    }

    /// Forgets all results after the first `kept` ones, those of formulas that are not
    /// calculated. Every dynamic array is expected to fill the same cells again.
    fn start_again(&mut self, kept: usize) {
        self.values.truncate(kept);
        self.results.retain(|_, index| *index < kept);
        self.kept.get_mut().clear();
        // It hands over the tree of a formula once only.
        self.decoded.take();
        let arrays = self.arrays.get_mut();
        let spills = self.spills.get_mut();
        for (key, array) in arrays.iter_mut() {
            if let ArrayFormula::Calculated(area, _) = array {
                if spills
                    .placed
                    .get(key)
                    .is_some_and(|placed| placed.before != *area)
                {
                    *spills.moves.entry(*key).or_default() += 1;
                }
                *array = ArrayFormula::Waiting(*area);
            }
        }
        for (key, stored) in spills.kept.drain(..) {
            arrays.insert(key, ArrayFormula::Waiting(stored));
        }
        spills.placed.clear();
        spills.new.clear();
    }

    /// Whether something keeps the dynamic array `key`, for which the file stores the
    /// cells `stored`, from filling `area`: a merged range, a table, the cells of another
    /// array formula, or a cell with a value or a formula.
    fn is_in_the_way(
        &self,
        sheets: &ProviderSheets<'a>,
        key: ArrayKey,
        stored: CellArea,
        area: CellArea,
    ) -> Result<bool> {
        let sheet_idx = key.0;
        let mut is_met = false;
        let mut compared = 0;
        let barriers = self.barriers(sheets, sheet_idx);
        let [merged, others @ ..] = &*barriers;
        // Excel lets an array fill the merged cells that it has already filled in the
        // file, but it does not let one grow from a merged cell.
        let is_known = |filled| intersection(filled, stored) == Some(filled);
        if !is_known(area) {
            compared += merged.visit(area, |&(merged, ())| {
                is_met |= merged.contains(key.1, key.2)
                    || !intersection(merged, area).is_some_and(is_known);
            });
        }
        for barrier in others {
            compared += barrier.visit(area, |_| is_met = true);
        }
        let is_met_by = |other: CellArea| {
            (other.min_col, other.min_row) != (key.1, key.2) && intersection(other, area).is_some()
        };
        let rows = &sheets.sheets[sheet_idx].sheet_data.rows;
        let index = self.formula_index(sheets, sheet_idx)?;
        compared += index.kept_arrays().visit(area, |&(kept, ())| {
            // The index may be older than the last write to the cell.
            let cell = find_stored_cell(rows, kept.min_col, kept.min_row);
            is_met |= cell.is_some_and(|cell| array_range(cell, kept.min_row) == Some(kept));
        });
        let index = index.arrays();
        compared += index.visit(area, |&listed| {
            let (stored, _) = listed;
            let area = self.current_area(sheets, sheet_idx, listed).or_else(|| {
                // One that is not calculated, unless a write has replaced it.
                let cell = find_stored_cell(rows, stored.min_col, stored.min_row)?;
                (filled_area(cell, stored.min_row) == Some(listed)).then_some(stored)
            });
            is_met |= area.is_some_and(is_met_by);
        });
        compared += self.spills.borrow().visit_grown(sheet_idx, area, |other| {
            is_met |= self.grown_area(other).is_some_and(is_met_by);
        });
        self.budget.charge_evaluation_steps(1 + compared / 64)?;
        if is_met {
            return Ok(true);
        }

        let first = rows.partition_point(|row| row.r < area.min_row);
        for row in rows[first..].iter().take_while(|row| row.r <= area.max_row) {
            let start = row.cells.partition_point(|cell| cell.col < area.min_col);
            let end = row.cells.partition_point(|cell| cell.col <= area.max_col);
            self.budget
                .charge_evaluation_steps((end.saturating_sub(start)) as u64)?;
            for cell in &row.cells[start..end.max(start)] {
                let has_content = cell.v.is_some()
                    || cell.is.is_some()
                    || cell.f.as_deref().is_some_and(is_own_formula);
                // The value of a cell that a dynamic array fills or has left is its own.
                if has_content
                    && !stored.contains(cell.col, row.r)
                    && !matches!(index.find(cell.col, row.r), Some(&listed)
                        if self.current_area(sheets, sheet_idx, listed).is_some())
                {
                    return Ok(true);
                }
            }
        }
        Ok(false)
    }

    /// The merged ranges and the tables of the sheet at `sheet_idx`. Tables that cannot be
    /// read count as none.
    fn barriers(&self, sheets: &ProviderSheets<'a>, sheet_idx: usize) -> Rc<[FilledCells<()>; 2]> {
        if let Some(barriers) = self.barriers.borrow().get(&sheet_idx) {
            return Rc::clone(barriers);
        }
        let merged = sheets.sheets[sheet_idx].merge_cells.as_ref();
        let merged = merged.map_or(&[][..], |merged| &merged.merge_cells);
        let merged = merged.iter().filter_map(|cell| named_area(&cell.reference));
        let tables = self.table_areas.get_or_init(|| {
            let mut areas: HashMap<usize, Vec<CellArea>> = HashMap::new();
            for (table, table_sheet) in self.workbook.all_tables().unwrap_or_default() {
                if let Some(area) = named_area(&table.reference) {
                    areas.entry(table_sheet).or_default().push(area);
                }
            }
            areas
        });
        let tables = tables.get(&sheet_idx).into_iter().flatten();
        let barriers = Rc::new([
            FilledCells::new(merged.map(|area| (area, ())).collect()),
            FilledCells::new(tables.map(|&area| (area, ())).collect()),
        ]);
        self.barriers
            .borrow_mut()
            .insert(sheet_idx, Rc::clone(&barriers));
        barriers
    }

    /// The formula text of the cell at `(col, row)` that stores `formula`: its
    /// own, or its master's moved to the cell for a shared-formula follower.
    /// `None` when the group has no master, or the formula is a data table or
    /// has no text.
    fn formula_text<'c>(
        &self,
        sheet_idx: usize,
        formula: &'c CellFormula,
        col: u32,
        row: u32,
    ) -> Result<Option<std::borrow::Cow<'c, str>>> {
        use crate::formula::shared;

        if formula.t.as_deref() == Some("dataTable") {
            return Ok(None);
        }
        if let Some(si) = shared::follower_group(formula) {
            let index = self.formula_index(self.sheets()?, sheet_idx)?;
            let text = shared::follower_text(index, si, col, row)?;
            return Ok(text.map(std::borrow::Cow::Owned));
        }
        let text = formula.value.as_deref().filter(|text| !text.is_empty());
        Ok(text.map(std::borrow::Cow::Borrowed))
    }

    /// Parses `text`, the formula of `cell` at `position`, on the calculation's budget
    /// and decides whether SheetKit can calculate it. One that it cannot keeps
    /// its cached value, or is calculated to an error when it has none. The
    /// sheet names of the expression are those of the workbook.
    fn parse_stored(
        &self,
        sheet_idx: usize,
        position: (u32, u32),
        cell: &Cell,
        formula: &CellFormula,
        text: &str,
    ) -> Result<StoredFormula> {
        let sheets = self.sheets()?;
        let mut listed = None;
        if fills_several_cells(formula) || metadata_record(cell) != 0 {
            let index = self.formula_index(sheets, sheet_idx)?.arrays();
            let found = index.find(position.0, position.1).copied();
            listed = found
                .filter(|(stored, _)| (stored.min_col, stored.min_row) == position)
                .filter(|&listed| self.current_area(sheets, sheet_idx, listed).is_some());
        }
        let position = Position {
            sheet: sheet_idx,
            col: position.0,
            row: position.1,
        };
        let rows = &sheets.sheets[sheet_idx].sheet_data.rows;
        let filled = match listed {
            Some((area, _)) if holds_other_formula(rows, area, self.budget)? => None,
            listed => listed,
        };
        let stored = self.parse_and_classify(position, cell, formula, text, filled)?;
        if let Some(listed) = listed {
            let key = (sheet_idx, position.col, position.row);
            let area = self.current_area(sheets, sheet_idx, listed);
            let mut arrays = self.arrays.borrow_mut();
            let is_calculated = matches!(arrays.get(&key), Some(ArrayFormula::Calculated(..)));
            let array = match stored {
                StoredFormula::Calculated(_, Calculation::Cells(_) | Calculation::Spill) => {
                    ArrayFormula::Waiting(area.unwrap_or(listed.0))
                }
                // A dynamic array that always gives one value is a cell like others.
                StoredFormula::Calculated(_, Calculation::Scalar) if listed.0.len() == 1 => {
                    return Ok(stored);
                }
                _ => ArrayFormula::Kept,
            };
            if !is_calculated {
                arrays.insert(key, array);
            }
        }
        Ok(stored)
    }

    /// [`parse_stored`](Self::parse_stored) for an array formula that fills the first of
    /// `listed`, a dynamic array if the second is not 0. When that is `None`, the formula
    /// fills one cell or an unknown number of them.
    fn parse_and_classify(
        &self,
        position: Position,
        cell: &Cell,
        formula: &CellFormula,
        text: &str,
        listed: Option<(CellArea, u32)>,
    ) -> Result<StoredFormula> {
        let sheets = self.sheets()?;
        let mut expr = match crate::formula::parser::parse_formula_with_budget(text, self.budget) {
            Ok(expr) => expr,
            Err(error @ Error::ResourceLimitExceeded(_)) => return Err(error),
            Err(_) => {
                return Ok(match self.cached_value(cell)? {
                    Some(value) => StoredFormula::Kept(value),
                    None => StoredFormula::Calculated(
                        Expr::Error("#VALUE!".to_string()),
                        Calculation::Scalar,
                    ),
                });
            }
        };
        let unresolved = text.contains('!') && resolve_sheet_names(&mut expr, sheets);
        let has_value = cell.v.is_some() || cell.is.is_some();
        let array = formula.t.as_deref() == Some("array");
        let classify = |expr: &Expr, unknown: Unknown| {
            let calculation = match (listed, unknown) {
                (Some((area, 0)), unknown) => Calculation::of_cells(expr, area, unknown),
                (Some((area, _)), unknown) => Calculation::of_spill(expr, area.len() == 1, unknown),
                (None, _) if fills_several_cells(formula) => None,
                (None, Unknown::Reject) => Calculation::of(expr, array),
                (None, Unknown::NameError) => Calculation::without_result(expr, array),
            };
            // Metadata that SheetKit does not know can stand for a result of more cells.
            calculation.filter(|calculation| {
                *calculation != Calculation::Array || metadata_record(cell) == 0
            })
        };
        let mut calculation = None;
        if !unresolved {
            calculation = classify(&expr, Unknown::Reject);
            if calculation.is_none() {
                match self.put_in_names(&mut expr, position) {
                    Ok(false) => {}
                    Ok(true) => {
                        if !resolve_sheet_names(&mut expr, sheets) {
                            calculation = classify(&expr, Unknown::Reject);
                        }
                    }
                    Err(error) => {
                        expr.release();
                        if matches!(error, Error::ResourceLimitExceeded(_)) {
                            return Err(error);
                        }
                        return match self.cached_value(cell)? {
                            Some(value) => Ok(StoredFormula::Kept(value)),
                            None => Err(error),
                        };
                    }
                }
            }
        }
        if let Some(calculation) = calculation {
            return Ok(StoredFormula::Calculated(expr, calculation));
        }
        if has_value {
            if let Some(value) = self.cached_value(cell)? {
                expr.release();
                return Ok(StoredFormula::Kept(value));
            }
        }
        if !unresolved {
            unresolved_as_errors(&mut expr);
        }
        if let Some(calculation) = classify(&expr, Unknown::NameError) {
            return Ok(StoredFormula::Calculated(expr, calculation));
        }
        expr.release();
        let expr = Expr::Error("#VALUE!".to_string());
        Ok(StoredFormula::Calculated(expr, Calculation::Scalar))
    }

    /// Puts what they stand for in place of the defined names, structured references,
    /// and references to several sheets in `expr`, the formula at `position`.
    /// Returns whether there were any. After an error `expr` is of no use.
    fn put_in_names(&self, expr: &mut Expr, position: Position) -> Result<bool> {
        match self.defined() {
            Some(names) => names.resolve(expr, position, self.budget),
            None => Ok(false),
        }
    }

    /// The names and tables of the workbook, or `None` when its tables cannot be read.
    fn defined(&self) -> Option<&Names<'_>> {
        let names = self.names.get_or_init(|| {
            let sheets = self.workbook.worksheets.iter();
            let sheets = sheets.map(|(name, _)| name.clone()).collect();
            let defined = self.workbook.workbook_xml.defined_names.as_ref();
            let defined = defined.map_or(&[][..], |names| &names.defined_names);
            let tables = self.workbook.all_tables().ok()?;
            let tables = tables
                .iter()
                .filter_map(|(table, sheet_idx)| TableArea::new(table, *sheet_idx));
            Some(Names::new(sheets, defined, tables.collect()))
        });
        names.as_ref()
    }

    /// The cached value of the formula cell `cell`, if it has a valid one.
    fn cached_value(&self, cell: &Cell) -> Result<Option<CellValue>> {
        Ok(match self.workbook.stored_cell_value(cell)? {
            CellValue::Formula { result, .. } => result.map(|value| *value),
            _ => None,
        })
    }

    /// Decodes `cell`, stored at `(col, row)`, after charging the bytes to
    /// copy. A formula that SheetKit cannot calculate reads as its cached
    /// value, and as blank when it has neither text nor value.
    fn read_stored(&self, cell: &Cell, sheet_idx: usize, col: u32, row: u32) -> Result<CellValue> {
        self.budget
            .charge_read_bytes(crate::row::cell_cloned_payload_bytes(
                cell,
                &self.workbook.sst_runtime,
            ))?;
        let Some(formula) = cell.f.as_deref() else {
            return self.workbook.stored_cell_value(cell);
        };
        let Some(text) = self.formula_text(sheet_idx, formula, col, row)? else {
            return Ok(self.cached_value(cell)?.unwrap_or(CellValue::Empty));
        };
        Ok(
            match self.parse_stored(sheet_idx, (col, row), cell, formula, &text)? {
                StoredFormula::Kept(value) => value,
                StoredFormula::Calculated(Expr::Error(code), _) => CellValue::Error(code),
                StoredFormula::Calculated(expr, calculation) => {
                    *self.parsed.borrow_mut() = Some(ParsedFormula {
                        tree: ReleaseOnDrop(expr),
                        calculation,
                    });
                    CellValue::Formula {
                        expr: text.into_owned(),
                        result: None,
                    }
                }
            },
        )
    }

    /// Adds to `out`, the stored cells of `area`, those that array formulas fill
    /// and that the sheet does not store. `out` stays in row-major order.
    fn list_array_cells(
        &self,
        sheets: &ProviderSheets<'a>,
        sheet_idx: usize,
        area: CellArea,
        out: &mut Vec<(u32, u32)>,
    ) -> Result<()> {
        let index = self.formula_index(sheets, sheet_idx)?.arrays();
        if index.is_empty() {
            return Ok(());
        }
        let rows = &sheets.sheets[sheet_idx].sheet_data.rows;
        let mut filled = Vec::new();
        let compared = index.visit(area, |&listed| {
            filled.extend(self.current_area(sheets, sheet_idx, listed));
        });
        let spills = self.spills.borrow();
        let mut columns = 0;
        if !spills.grown.is_empty() {
            let listed = filled.len();
            columns = spills.visit_grown(sheet_idx, area, |key| {
                filled.extend(self.grown_area(key));
            });
            if filled.len() > listed {
                filled.sort_unstable_by_key(|array| (array.min_row, array.min_col));
                filled.dedup();
            }
        }
        self.budget
            .charge_evaluation_steps(compared / 64 + columns / 16 + filled.len() as u64)?;
        let listed = out.len();
        for array in filled {
            let Some(shared) = intersection(array, area) else {
                continue;
            };
            if count_stored_cells(rows, shared) == shared.len() {
                continue;
            }
            self.budget.charge_range_cells(shared.len())?;
            out.try_reserve(shared.len() as usize)
                .map_err(|_| crate::formula::eval::range_allocation_error())?;
            for row in shared.min_row..=shared.max_row {
                out.extend((shared.min_col..=shared.max_col).map(|col| (col, row)));
            }
        }
        if out.len() > listed {
            out.sort_unstable_by_key(|&(col, row)| (row, col));
            out.dedup();
        }
        Ok(())
    }

    /// Returns the first failure recorded while reading cells, if any.
    pub(super) fn take_error(&self) -> Result<()> {
        match self.error.borrow_mut().take() {
            Some(error) => Err(error),
            None => Ok(()),
        }
    }

    fn record_error(&self, error: Error) {
        let mut slot = self.error.borrow_mut();
        if slot.is_none() {
            *slot = Some(error);
        }
    }

    /// Charges `bytes` of materialized payload; returns false and records the
    /// limit error when the charge is refused.
    fn charge(&self, bytes: u64) -> bool {
        if bytes == 0 {
            return true;
        }
        match self.budget.charge_read_bytes(bytes) {
            Ok(()) => true,
            Err(error) => {
                self.record_error(error);
                false
            }
        }
    }
}

/// Whether `filter`, the content of an autoFilter element, has criteria for a
/// column. A column that only hides its button has none, and neither has one with
/// an empty list of values.
fn has_criteria(filter: &[sheetkit_xml::raw::XmlFragment]) -> bool {
    use sheetkit_xml::raw::XmlFragmentChild;

    let is_criterion = |child: &XmlFragmentChild| match child {
        XmlFragmentChild::Element(element) => match element.local_name() {
            "extLst" => false,
            "filters" => {
                !element.children.is_empty() || matches!(element.attr("blank"), Some("1" | "true"))
            }
            _ => true,
        },
        XmlFragmentChild::Text(_) => false,
    };
    let mut columns = filter
        .iter()
        .filter(|child| child.local_name() == "filterColumn");
    columns.any(|column| column.children.iter().any(is_criterion))
}

impl crate::formula::eval::ParsedFormulas for WorkbookCellProvider<'_, '_> {
    fn take_parsed(&self) -> Option<ParsedFormula> {
        self.parsed.borrow_mut().take()
    }

    fn array_master(&self, sheet: &str, col: u32, row: u32) -> Option<(u32, u32)> {
        let sheets = self.sheets().ok()?;
        let sheet_idx = self.sheet_index(sheets, sheet)?;
        let ArrayCell::Of(area) = self.array_cell(sheets, sheet_idx, col, row).ok()?? else {
            return None;
        };
        let master = (area.min_col, area.min_row);
        (master != (col, row)).then_some(master)
    }

    fn keep_stored(&self, sheet: &str, col: u32, row: u32) -> Result<Option<CellValue>> {
        let sheets = self.sheets()?;
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return Ok(None);
        };
        let key = (sheet_idx, col, row);
        if let Some(array) = self.arrays.borrow_mut().get_mut(&key) {
            if let ArrayFormula::Waiting(area) | ArrayFormula::Calculated(area, _) = *array {
                let index = self.formula_index(sheets, sheet_idx)?.arrays();
                let stored = index.find(col, row).map_or(area, |listed| listed.0);
                let mut spills = self.spills.borrow_mut();
                spills.list(key, area, stored, stored);
                spills.kept.push((key, stored));
            }
            *array = ArrayFormula::Kept;
        }
        let cell = find_stored_cell(&sheets.sheets[sheet_idx].sheet_data.rows, col, row);
        let value = match cell {
            Some(cell) => self.cached_value(cell)?,
            None => None,
        };
        if let Some(value) = &value {
            self.budget.charge_read_bytes(text_bytes(value))?;
            self.kept.borrow_mut().insert(key, value.clone());
        }
        Ok(value)
    }

    fn cell_formula(&self, sheet: &str, col: u32, row: u32) -> Result<Option<CellFormulaText>> {
        let sheets = self.sheets()?;
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return Ok(None);
        };
        let rows = &sheets.sheets[sheet_idx].sheet_data.rows;
        let mut position = (col, row);
        let mut cell = find_stored_cell(rows, col, row).filter(|cell| cell.f.is_some());
        if cell.is_none() {
            let arrays = self.formula_index(sheets, sheet_idx)?.arrays();
            // The cells of a dynamic array have no formula, apart from the first one.
            let Some(&(area, 0)) = arrays.find(col, row) else {
                return Ok(None);
            };
            position = (area.min_col, area.min_row);
            // The index may be older than the last write to the cell.
            cell = find_stored_cell(rows, position.0, position.1)
                .filter(|cell| filled_area(cell, position.1) == Some((area, 0)));
        }
        let Some((cell, formula)) = cell.and_then(|cell| Some((cell, cell.f.as_deref()?))) else {
            return Ok(None);
        };
        let text = self.formula_text(sheet_idx, formula, position.0, position.1)?;
        let bytes = text.as_ref().map_or(0, |text| text.len());
        self.budget.charge_read_bytes(bytes as u64)?;
        let kind = if metadata_record(cell) != 0 {
            CellFormulaKind::Dynamic
        } else if formula.t.as_deref() == Some("array") {
            CellFormulaKind::Array
        } else {
            CellFormulaKind::Ordinary
        };
        Ok(Some(CellFormulaText {
            text: text.map(std::borrow::Cow::into_owned),
            kind,
        }))
    }

    fn is_row_hidden(&self, sheet: &str, row: u32) -> bool {
        let Ok(sheets) = self.sheets() else {
            return false;
        };
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return false;
        };
        let rows = &sheets.sheets[sheet_idx].sheet_data.rows;
        rows.binary_search_by_key(&row, |stored| stored.r)
            .is_ok_and(|position| rows[position].hidden == Some(true))
    }

    fn is_filtered(&self, sheet: &str) -> bool {
        let Ok(sheets) = self.sheets() else {
            return false;
        };
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return false;
        };
        if let Some(&is_filtered) = self.filtered.borrow().get(&sheet_idx) {
            return is_filtered;
        }
        let worksheet = sheets.sheets[sheet_idx];
        let is_sheet_filtered = match &worksheet.auto_filter {
            Some(filter) => has_criteria(&filter.children),
            // An advanced filter leaves only this mark.
            None => worksheet
                .sheet_pr
                .as_ref()
                .is_some_and(|properties| properties.filter_mode == Some(true)),
        };
        let is_filtered = is_sheet_filtered || {
            // Tables that cannot be read count as not filtered.
            let tables = self.workbook.all_tables().unwrap_or_default();
            tables.iter().any(|(table, table_sheet)| {
                let filter = table.auto_filter.as_ref();
                *table_sheet == sheet_idx
                    && filter.is_some_and(|filter| has_criteria(&filter.children))
            })
        };
        self.filtered.borrow_mut().insert(sheet_idx, is_filtered);
        is_filtered
    }

    fn sheet_names(&self) -> Vec<String> {
        let names = self.workbook.sheet_names();
        names.into_iter().map(str::to_string).collect()
    }

    fn defined_name(&self, name: &str) -> Result<Option<String>> {
        let defined = self.workbook.workbook_xml.defined_names.as_ref();
        let defined = defined.map_or(&[][..], |names| &names.defined_names);
        self.budget.charge_evaluation_steps(defined.len() as u64)?;
        let name = name.to_lowercase();
        let found = defined
            .iter()
            .find(|defined| defined.name.to_lowercase() == name);
        Ok(found.map(|defined| defined.name.clone()))
    }

    fn cells_of_name(&self, name: &str, sheet: &str) -> Result<Option<Expr>> {
        let sheets = self.sheets()?;
        let (Some(sheet_idx), Some(names)) = (self.sheet_index(sheets, sheet), self.defined())
        else {
            return Ok(None);
        };
        let mut cells = names.cells_of(name, sheet_idx, self.budget)?;
        if let Some(cells) = &mut cells {
            resolve_sheet_names(cells, sheets);
        }
        Ok(cells)
    }

    fn resolve_names(&self, expr: &mut Expr, sheet: &str, col: u32, row: u32) -> Result<bool> {
        let sheets = self.sheets()?;
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return Ok(false);
        };
        let position = Position {
            sheet: sheet_idx,
            col,
            row,
        };
        let is_changed = self.put_in_names(expr, position)?;
        if is_changed {
            resolve_sheet_names(expr, sheets);
        }
        Ok(is_changed)
    }

    fn place_spill(
        &self,
        sheet: &str,
        col: u32,
        row: u32,
        result: Operand,
    ) -> Result<Option<CellValue>> {
        let sheets = self.sheets()?;
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return Ok(Some(result.shown(0, 0)));
        };
        let key = (sheet_idx, col, row);
        let cell = single_cell(col, row);
        let before = self.grown_area(key).unwrap_or(cell);
        let index = self.formula_index(sheets, sheet_idx)?.arrays();
        let stored = index.find(col, row).map_or(cell, |listed| listed.0);

        let (rows, columns) = result.shape();
        let wanted = area_from(col, row, rows, columns);
        if let Some(area) = wanted {
            // An array holds rows that repeat only once, so that it can be larger.
            self.budget
                .check_array_elements(MAX_FILLED_CELLS, area.len())?;
        }
        let is_unable = |code: &CellValue| *code == CellValue::Error("#SPILL!".to_string());
        let moves = self.spills.borrow().moves.get(&key).copied();
        // Excel shows #SPILL! or the cells of one of the sizes.
        if self.is_random && moves.unwrap_or(0) >= MAX_SPILL_MOVES {
            return Ok(None);
        }
        let is_blocked = match (wanted, &result) {
            (None, _) => true,
            (_, Operand::Scalar(value)) => is_unable(value),
            (Some(area), _) => area != cell && self.is_in_the_way(sheets, key, stored, area)?,
        };
        let (area, result) = match wanted {
            Some(area) if !is_blocked => (area, result),
            _ => (
                cell,
                Operand::Scalar(CellValue::Error("#SPILL!".to_string())),
            ),
        };
        self.budget.charge_output_bytes(
            result
                .stored_len()
                .saturating_mul(std::mem::size_of::<CellValue>() as u64),
        )?;
        if intersection(area, before) != Some(area) {
            self.decoded.borrow_mut().forget(sheet_idx, area);
        }
        let first = result.shown(0, 0);
        let mut spills = self.spills.borrow_mut();
        spills.list(key, before, area, stored);
        spills.new.push(key);
        let placed = PlacedSpill {
            stored,
            before,
            wanted: wanted.filter(|_| is_blocked),
            is_blocked,
            recorded: usize::MAX,
        };
        // An evaluation can calculate it again; the cells before are those of the pass.
        let before = spills.placed.get(&key).map_or(before, |first| first.before);
        spills.placed.insert(key, PlacedSpill { before, ..placed });
        self.arrays
            .borrow_mut()
            .insert(key, ArrayFormula::Calculated(area, result));
        Ok(Some(first))
    }

    fn waiting_spills(&self, sheet: &str, area: CellArea) -> Result<Vec<(u32, u32)>> {
        let sheets = self.sheets()?;
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return Ok(Vec::new());
        };
        let index = self.formula_index(sheets, sheet_idx)?.arrays();
        let mut waiting = Vec::new();
        if index.is_empty() {
            return Ok(waiting);
        }
        let compared = index.visit(area, |&(stored, record)| {
            let (col, row) = (stored.min_col, stored.min_row);
            let has_result = matches!(
                self.arrays.borrow().get(&(sheet_idx, col, row)),
                Some(ArrayFormula::Kept | ArrayFormula::Calculated(..))
            );
            if record != 0
                && !has_result
                && area.contains(col, row)
                && self.recorded_result(sheet_idx, col, row).is_none()
            {
                waiting.push((col, row));
            }
        });
        self.budget
            .charge_evaluation_steps(compared / 64 + waiting.len() as u64)?;
        Ok(waiting)
    }

    fn spill_area(&self, sheet: &str, col: u32, row: u32) -> Result<Option<CellArea>> {
        let sheets = self.sheets()?;
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return Ok(None);
        };
        let rows = &sheets.sheets[sheet_idx].sheet_data.rows;
        let cell = find_stored_cell(rows, col, row);
        let Some(cell) = cell.filter(|cell| cell.f.as_deref().is_some_and(has_formula)) else {
            return Ok(None);
        };
        let index = self.formula_index(sheets, sheet_idx)?.arrays();
        let listed = index
            .find(col, row)
            .filter(|(stored, _)| (stored.min_col, stored.min_row) == (col, row));
        let area = listed.and_then(|&listed| self.current_area(sheets, sheet_idx, listed));
        Ok(area
            .or_else(|| array_range(cell, row))
            .or(Some(single_cell(col, row))))
    }
}

impl crate::formula::eval::CellDataProvider for WorkbookCellProvider<'_, '_> {
    fn get_cell(&self, sheet: &str, col: u32, row: u32) -> CellValue {
        if self.error.borrow().is_some() {
            return CellValue::Empty;
        }
        let sheets = match self.sheets() {
            Ok(sheets) => sheets,
            Err(error) => {
                self.record_error(error);
                return CellValue::Empty;
            }
        };
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            return CellValue::Error("#REF!".to_string());
        };
        if let Some(value) = self.recorded_result(sheet_idx, col, row) {
            if !self.charge(text_bytes(value)) {
                return CellValue::Empty;
            }
            return value.clone();
        }
        if let Some(value) = self.kept.borrow().get(&(sheet_idx, col, row)) {
            if !self.charge(text_bytes(value)) {
                return CellValue::Empty;
            }
            return value.clone();
        }
        if let Some(value) = self.decoded.borrow().get(sheet_idx, col, row) {
            if !self.charge(read_bytes(&value)) {
                return CellValue::Empty;
            }
            return value.into_owned();
        }
        match self.array_element(sheets, sheet_idx, col, row) {
            Ok(None) => {}
            Ok(Some(value)) => return value,
            Err(error) => {
                self.record_error(error);
                return CellValue::Empty;
            }
        }
        let cell = find_stored_cell(&sheets.sheets[sheet_idx].sheet_data.rows, col, row);
        let value = match cell {
            Some(cell) => self.read_stored(cell, sheet_idx, col, row),
            None => Ok(CellValue::Empty),
        };
        match value {
            Ok(value) => {
                let plain = cell.is_none_or(|cell| cell.f.is_none());
                self.decoded
                    .borrow_mut()
                    .insert(sheet_idx, col, row, &value, plain);
                value
            }
            Err(error) => {
                self.record_error(error);
                CellValue::Empty
            }
        }
    }

    fn current_sheet(&self) -> &str {
        self.current_sheet
    }

    /// Lists every stored cell of `area`; recorded results belong to stored
    /// formula cells, so they are listed too. Cells that array formulas fill are
    /// listed also when the sheet does not store them. For a sheet that does not exist
    /// it lists the first cell only: one `#REF!` stands for the range, whose
    /// area may be a whole sheet. Builds the sheet lookup like
    /// [`get_cell`](Self::get_cell) and records its failure the same way.
    fn occupied_cells(
        &self,
        sheet: &str,
        area: crate::formula::eval::CellArea,
        out: &mut Vec<(u32, u32)>,
    ) -> Result<crate::formula::eval::OccupiedCells> {
        use crate::formula::eval::OccupiedCells;

        // After a recorded failure every read returns Empty.
        if self.error.borrow().is_some() {
            return Ok(OccupiedCells::Listed);
        }
        let sheets = match self.sheets() {
            Ok(sheets) => sheets,
            Err(error) => {
                self.record_error(error);
                return Ok(OccupiedCells::Listed);
            }
        };
        let Some(sheet_idx) = self.sheet_index(sheets, sheet) else {
            out.try_reserve(1)
                .map_err(|_| crate::formula::eval::range_allocation_error())?;
            out.push((area.min_col, area.min_row));
            return Ok(OccupiedCells::Listed);
        };
        // The evaluator charges a smaller area as a whole.
        let blank_rows = list_stored_cells(&sheets.sheets[sheet_idx].sheet_data.rows, area, out)?;
        let listed = self
            .budget
            .charge_range_cells(if area.len() > DENSE_WALK_MAX_AREA {
                blank_rows
            } else {
                0
            })
            .and_then(|()| self.list_array_cells(sheets, sheet_idx, area, out));
        if let Err(error) = listed {
            self.record_error(error);
        }
        Ok(OccupiedCells::Listed)
    }
}

/// Gives every sheet name in `expr` that differs only in case from a sheet of
/// the workbook the spelling of that sheet, and puts `#REF!` in place of
/// every reference that is not to one sheet of the workbook.
///
/// Returns whether one of those refers to another workbook or to several
/// sheets at once. A name with characters that no sheet name may have does,
/// and so does a range whose ends name different sheets.
fn resolve_sheet_names(expr: &mut Expr, sheets: &ProviderSheets<'_>) -> bool {
    /// Spells the sheet name of `cell` like its sheet; returns whether the
    /// sheet exists.
    fn resolve(
        cell: &mut crate::formula::ast::CellReference,
        sheets: &ProviderSheets<'_>,
        unsupported: &mut bool,
    ) -> bool {
        let Some(name) = &mut cell.sheet else {
            return true;
        };
        if sheets.lookup.contains_key(name.as_str()) {
            return true;
        }
        *unsupported |= name.contains(['[', ']', ':']);
        let Some(index) = sheets.index_of(name) else {
            return false;
        };
        let spelling = sheets.lookup.iter().find(|(_, &other)| other == index);
        if let Some((spelling, _)) = spelling {
            *name = spelling.to_string();
        }
        true
    }

    let mut unsupported = false;
    let mut stack = vec![expr];
    while let Some(expr) = stack.pop() {
        let resolved = match expr {
            Expr::CellRef(cell) => resolve(cell, sheets, &mut unsupported),
            Expr::Range { start, end } => {
                let one_sheet = !crate::formula::eval::spans_sheets(start, end);
                unsupported |= !one_sheet;
                resolve(start, sheets, &mut unsupported) && one_sheet
            }
            Expr::Function { args, .. } => {
                stack.extend(args);
                continue;
            }
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                stack.push(left);
                stack.push(right);
                continue;
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
                stack.push(operand);
                continue;
            }
            Expr::Call { callee, args } => {
                stack.push(callee);
                stack.extend(args);
                continue;
            }
            _ => continue,
        };
        if !resolved {
            *expr = Expr::Error("#REF!".to_string());
        }
    }
    unsupported
}

/// The cell at `(col, row)` of sorted `rows`, if it is stored.
#[inline]
fn find_stored_cell(rows: &[sheetkit_xml::worksheet::Row], col: u32, row: u32) -> Option<&Cell> {
    let (row_pos, cell_pos) = stored_cell_position(rows, col, row)?;
    Some(&rows[row_pos].cells[cell_pos])
}

/// The index of the row in sorted `rows` and of the cell in that row that hold
/// `(col, row)`, if the cell is stored.
#[inline]
fn stored_cell_position(
    rows: &[sheetkit_xml::worksheet::Row],
    col: u32,
    row: u32,
) -> Option<(usize, usize)> {
    // Without a gap before them, a row and a cell are where their numbers say.
    let expected = row.wrapping_sub(1) as usize;
    let row_pos = match rows.get(expected) {
        Some(stored) if stored.r == row => expected,
        _ => rows.binary_search_by_key(&row, |r| r.r).ok()?,
    };
    let cells = &rows[row_pos].cells;
    let expected = col.wrapping_sub(1) as usize;
    let cell_pos = match cells.get(expected) {
        Some(stored) if stored.col == col => expected,
        _ => cells.binary_search_by_key(&col, |c| c.col).ok()?,
    };
    Some((row_pos, cell_pos))
}

/// Appends the `(col, row)` of every cell of sorted `rows` inside `area`,
/// in row-major order. Returns the number of stored rows in the area without one.
fn list_stored_cells(
    rows: &[sheetkit_xml::worksheet::Row],
    area: crate::formula::eval::CellArea,
    out: &mut Vec<(u32, u32)>,
) -> Result<u64> {
    let mut blank_rows = 0;
    let first = rows.partition_point(|row| row.r < area.min_row);
    for row in &rows[first..] {
        if row.r > area.max_row {
            break;
        }
        let cells = &row.cells;
        let start = cells.partition_point(|cell| cell.col < area.min_col);
        let end = start + cells[start..].partition_point(|cell| cell.col <= area.max_col);
        blank_rows += u64::from(start == end);
        out.try_reserve(end - start)
            .map_err(|_| crate::formula::eval::range_allocation_error())?;
        out.extend(cells[start..end].iter().map(|cell| (cell.col, row.r)));
    }
    Ok(blank_rows)
}

fn formula_error_to_cached_value(error: &Error) -> Option<CellValue> {
    match error {
        Error::UnknownFunction { .. } => Some(CellValue::Error("#NAME?".to_string())),
        Error::WrongArgCount { .. } => Some(CellValue::Error("#VALUE!".to_string())),
        Error::FormulaError(message) => {
            let code = match message.as_str() {
                "#DIV/0!" | "#N/A" | "#NAME?" | "#NULL!" | "#NUM!" | "#REF!" | "#VALUE!" => {
                    message.as_str()
                }
                _ => "#VALUE!",
            };
            Some(CellValue::Error(code.to_string()))
        }
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::eval::CellDataProvider as _;
    use crate::trust::Trust;

    fn budget() -> crate::formula::budget::FormulaBudget {
        use crate::formula::budget::{FormulaBudget, FormulaLimits};
        FormulaBudget::for_calculation_with_trust(
            FormulaLimits::for_trust(Trust::Trusted),
            Trust::Trusted,
        )
        .unwrap()
    }

    #[test]
    fn a_cell_is_decoded_once_and_results_replace_it() {
        let mut wb = Workbook::new();
        wb.new_sheet("Other").unwrap();
        wb.set_cell_value("Sheet1", "C700", "text").unwrap();
        wb.set_cell_value("Other", "C700", 5.0).unwrap();
        let budget = budget();
        let mut provider = WorkbookCellProvider::new(&wb, "Sheet1", &budget).unwrap();
        for row in 0..UNCACHED_READS as u32 {
            assert_eq!(provider.get_cell("Other", 1, row + 1), CellValue::Empty);
        }
        assert!(provider.decoded.borrow().sheets.is_empty());
        for _ in 0..2 {
            let first = provider.get_cell("Sheet1", 3, 700);
            assert_eq!(first, CellValue::String("text".to_string()));
            assert_eq!(provider.get_cell("Other", 3, 700), CellValue::Number(5.0));
            assert_eq!(provider.get_cell("Sheet1", 3, 1), CellValue::Empty);
        }

        // A marker in place of each decoded value shows where reads go.
        let marker = CellValue::Number(-1.0);
        for (sheet_idx, row) in [(0, 700), (1, 700), (0, 1)] {
            let mut decoded = provider.decoded.borrow_mut();
            assert!(decoded.get(sheet_idx, 3, row).is_some());
            decoded.insert(sheet_idx, 3, row, &marker, true);
        }
        for (sheet, row) in [
            ("Sheet1", 700),
            ("Other", 700),
            ("OTHER", 700),
            ("Sheet1", 1),
        ] {
            assert_eq!(provider.get_cell(sheet, 3, row), marker);
        }
        provider.keep_value(0, 3, 700, CellValue::Bool(true));
        assert_eq!(provider.get_cell("Sheet1", 3, 700), CellValue::Bool(true));
        provider.take_error().unwrap();
        assert_eq!(provider.into_results().count(), 0);
    }

    #[test]
    fn decoded_values_stop_at_the_memory_bound() {
        let mut decoded = DecodedCells {
            offered: UNCACHED_READS,
            ..DecodedCells::default()
        };
        let text = CellValue::String("x".repeat(MAX_DECODED_BYTES / 4));
        for row in 1..=9 {
            decoded.insert(0, 1, row, &text, true);
        }
        let held = (1..=9).filter(|&row| decoded.get(0, 1, row).is_some());
        assert_eq!(held.count(), 4);
    }
}
