//! Formula evaluation, workbook calculation and the workbook cell provider.

use super::*;

impl Workbook {
    /// Evaluate a single formula string in the context of `sheet`.
    ///
    /// Cell references are read directly from the current workbook state when
    /// the formula needs them; unreferenced cells are never materialized.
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
        // Validate the sheet exists.
        let _ = self.sheet_index(sheet)?;
        let budget = crate::formula::budget::FormulaBudget::for_calculation_with_trust(
            limits,
            self.trust(),
        )?;
        // Released without recursion, which a deep tree would exhaust.
        let parsed = crate::formula::ast::ReleaseOnDrop(
            crate::formula::parser::parse_formula_with_budget(formula, &budget)?,
        );
        WorkbookCellProvider::hydrate_sheets(self)?;
        let provider = WorkbookCellProvider::for_hydrated(self, sheet, &budget);
        let mut evaluator = crate::formula::eval::Evaluator::with_shared_budget(&provider, &budget);
        let result = evaluator.eval_expr(&parsed);
        provider.take_error()?;
        result
    }

    /// Recalculate every formula cell across all sheets and store the
    /// computed result back into each cell. Uses a dependency graph and
    /// topological sort so formulas are evaluated after their dependencies.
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
        use crate::formula::eval::{order_formula_cells, CellCoord};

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
                    if cell
                        .f
                        .as_ref()
                        .and_then(|f| f.value.as_deref())
                        .is_some_and(|formula| !formula.is_empty())
                    {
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

        // Parse as formulas are discovered so cumulative limits are enforced
        // before retaining attacker-controlled formula collections. Each
        // formula cell's position is recorded so results are written back
        // without searching the sheet again.
        // The trees are released without recursion, which a deep tree would
        // exhaust.
        let mut parsed_cells = crate::formula::ast::ReleaseOnDrop(Vec::new());
        parsed_cells
            .try_reserve_exact(capacity)
            .map_err(|_| allocation_error())?;
        let mut parsed_slots = Vec::new();
        parsed_slots
            .try_reserve_exact(capacity)
            .map_err(|_| allocation_error())?;
        let mut invalid = Vec::new();
        for (sheet_idx, sn) in sheet_names.iter().enumerate() {
            let ws = self.worksheets[sheet_idx].1.get().ok_or_else(|| {
                Error::Internal("formula source sheet is not hydrated".to_string())
            })?;
            for (row_pos, row) in ws.sheet_data.rows.iter().enumerate() {
                for (cell_pos, cell) in row.cells.iter().enumerate() {
                    if let Some(ref f) = cell.f {
                        let formula_str = f.value.as_deref().unwrap_or_default();
                        if !formula_str.is_empty() {
                            let (c, r) = cell_name_to_coordinates(cell.r.as_str())?;
                            let coord = CellCoord {
                                sheet: sn.clone(),
                                col: c,
                                row: r,
                            };
                            let slot = FormulaCellSlot {
                                sheet_idx,
                                row_pos,
                                cell_pos,
                            };
                            match crate::formula::parser::parse_formula_with_budget(
                                formula_str,
                                &budget,
                            ) {
                                Ok(expr) => {
                                    parsed_cells.push((coord, expr));
                                    parsed_slots.push(slot);
                                }
                                Err(error @ Error::ResourceLimitExceeded(_)) => return Err(error),
                                Err(_) => {
                                    budget.charge_output_bytes(7)?;
                                    invalid.try_reserve(1).map_err(|_| allocation_error())?;
                                    invalid.push((slot, c, r));
                                }
                            }
                        }
                    }
                }
            }
        }

        // Order only valid expressions. Invalid formulas are written to the
        // progressive snapshot before dependent expressions run.
        let eval_order = order_formula_cells(&parsed_cells, &budget)?;

        let results = {
            // Read cell data directly from the hydrated sheets.
            let first_sheet = sheet_names.first().cloned().unwrap_or_default();
            let mut provider = WorkbookCellProvider::new(self, &first_sheet, &budget)?;
            provider.reserve_results(capacity)?;

            // Evaluate in dependency order, recording results progressively
            // so later formulas see already-computed results. The provider
            // owns the only copy of each result until it is written back.
            for (slot, col, row) in invalid {
                provider.push_result(slot, col, row, CellValue::Error("#VALUE!".to_string()));
            }

            for idx in eval_order {
                let (coord, parsed) = &parsed_cells[idx];
                let slot = parsed_slots[idx];
                provider.set_current_sheet(&coord.sheet);
                budget.begin_formula();
                let mut evaluator =
                    crate::formula::eval::Evaluator::with_shared_budget(&provider, &budget);
                evaluator.set_position(coord.col, coord.row);
                // A formula cell never holds a blank: a blank result is 0.
                let evaluated = evaluator
                    .eval_expr(parsed)
                    .map(crate::formula::eval::blank_as_zero);
                provider.take_error()?;
                let result = match evaluated {
                    Ok(result) => result,
                    Err(error) => {
                        let cached = formula_error_to_cached_value(&error).ok_or(error)?;
                        let output_bytes = match &cached {
                            CellValue::String(value) | CellValue::Error(value) => {
                                value.len() as u64
                            }
                            _ => 0,
                        };
                        budget.charge_output_bytes(output_bytes)?;
                        cached
                    }
                };
                provider.push_result(slot, coord.col, coord.row, result);
            }
            provider.into_results()
        };
        drop(parsed_cells);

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
                .get_mut(slot.row_pos)
                .and_then(|row| row.cells.get_mut(slot.cell_pos))
                .ok_or_else(|| {
                    Error::Internal(format!(
                        "formula result cell at column {col} row {row} is missing"
                    ))
                })?;
            let (new_v, new_t) = match result {
                CellValue::Number(n) => (Some(n.to_string()), CellTypeTag::None),
                CellValue::String(s) => (Some(s), CellTypeTag::FormulaString),
                CellValue::Bool(b) => (
                    Some(if b { "1".to_string() } else { "0".to_string() }),
                    CellTypeTag::Boolean,
                ),
                CellValue::Error(e) => (Some(e), CellTypeTag::Error),
                CellValue::Date(n) => (Some(n.to_string()), CellTypeTag::None),
                _ => continue,
            };

            let changed = cell.v != new_v || cell.t != new_t;
            if changed {
                cell.v = new_v;
                cell.t = new_t;
                self.mark_sheet_dirty(sheet_idx);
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
    pub(super) row_pos: usize,
    pub(super) cell_pos: usize,
}

/// Formula data provider that reads cells directly from the workbook.
///
/// A cell is converted only when the evaluator asks for it. Rows and cells
/// are found by binary search on their sorted row numbers and cached
/// columns. Results recorded with [`WorkbookCellProvider::push_result`]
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
    /// Results in the order they were computed, with their write-back slots.
    values: Vec<(FormulaCellSlot, u32, u32, CellValue)>,
    current_sheet: &'s str,
    /// The lookup's answer for `current_sheet`, once a read has asked.
    current_sheet_idx: std::cell::Cell<Option<Option<usize>>>,
    budget: &'a crate::formula::budget::FormulaBudget,
    error: std::cell::RefCell<Option<Error>>,
}

/// Every worksheet of the provider's workbook, by index and by name.
struct ProviderSheets<'a> {
    sheets: Vec<&'a WorksheetXml>,
    lookup: HashMap<&'a str, usize>,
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
        Ok(self
            .sheets
            .get_or_init(|| ProviderSheets { sheets, lookup }))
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
            return sheets.lookup.get(sheet).copied();
        }
        if let Some(index) = self.current_sheet_idx.get() {
            return index;
        }
        let index = sheets.lookup.get(sheet).copied();
        self.current_sheet_idx.set(Some(index));
        index
    }

    /// Reserves room for `count` results so recording them never reallocates.
    fn reserve_results(&mut self, count: usize) -> Result<()> {
        let error = || Error::Internal("formula result allocation failed".to_string());
        self.values.try_reserve_exact(count).map_err(|_| error())?;
        let sheet_count = self.workbook.worksheets.len();
        self.result_bounds
            .try_reserve_exact(sheet_count)
            .map_err(|_| error())?;
        self.result_bounds.resize(sheet_count, None);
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
        self.results
            .insert((slot.sheet_idx, col, row), self.values.len());
        self.values.push((slot, col, row, value));
        if self.result_bounds.len() <= slot.sheet_idx {
            self.result_bounds.resize(slot.sheet_idx + 1, None);
        }
        let bounds = &mut self.result_bounds[slot.sheet_idx];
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

    /// Returns every recorded result in computation order.
    fn into_results(self) -> Vec<(FormulaCellSlot, u32, u32, CellValue)> {
        self.values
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
            return CellValue::Empty;
        };
        if let Some(value) = self.recorded_result(sheet_idx, col, row) {
            let bytes = match value {
                CellValue::String(text) | CellValue::Error(text) => text.len() as u64,
                CellValue::RichString(runs) => runs
                    .iter()
                    .map(|run| run.text.len() as u64)
                    .fold(0_u64, u64::saturating_add),
                _ => 0,
            };
            if !self.charge(bytes) {
                return CellValue::Empty;
            }
            return value.clone();
        }
        let rows = &sheets.sheets[sheet_idx].sheet_data.rows;
        let Ok(row_pos) = rows.binary_search_by_key(&row, |r| r.r) else {
            return CellValue::Empty;
        };
        let cells = &rows[row_pos].cells;
        let Ok(cell_pos) = cells.binary_search_by_key(&col, |c| c.col) else {
            return CellValue::Empty;
        };
        let cell = &cells[cell_pos];
        if !self.charge(crate::row::cell_cloned_payload_bytes(
            cell,
            &self.workbook.sst_runtime,
        )) {
            return CellValue::Empty;
        }
        match self.workbook.xml_cell_to_value(cell) {
            Ok(value) => value,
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
    /// formula cells, so they are listed too. Builds the sheet lookup like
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
            return Ok(OccupiedCells::Listed);
        };
        list_stored_cells(&sheets.sheets[sheet_idx].sheet_data.rows, area, out)?;
        Ok(OccupiedCells::Listed)
    }
}

/// Appends the `(col, row)` of every cell of sorted `rows` inside `area`,
/// in row-major order.
fn list_stored_cells(
    rows: &[sheetkit_xml::worksheet::Row],
    area: crate::formula::eval::CellArea,
    out: &mut Vec<(u32, u32)>,
) -> Result<()> {
    let first = rows.partition_point(|row| row.r < area.min_row);
    for row in &rows[first..] {
        if row.r > area.max_row {
            break;
        }
        let cells = &row.cells;
        let start = cells.partition_point(|cell| cell.col < area.min_col);
        let end = start + cells[start..].partition_point(|cell| cell.col <= area.max_col);
        out.try_reserve(end - start)
            .map_err(|_| crate::formula::eval::range_allocation_error())?;
        out.extend(cells[start..end].iter().map(|cell| (cell.col, row.r)));
    }
    Ok(())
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
