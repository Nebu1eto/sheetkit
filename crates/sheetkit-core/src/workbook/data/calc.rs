//! Formula evaluation, workbook calculation and the workbook cell provider.

use super::*;
use crate::formula::ast::{Expr, ReleaseOnDrop};
use crate::formula::eval::{Calculation, ParsedFormula};
use crate::formula::shared::SharedFormulaIndex;

impl Workbook {
    /// Evaluate a single formula string in the context of `sheet`.
    ///
    /// Cell references are read directly from the current workbook state when
    /// the formula needs them; unreferenced cells are never materialized.
    /// Referenced formulas are evaluated, each once, except for those that
    /// [`calculate_all`](Self::calculate_all) does not recalculate, which
    /// read as their cached value. No cell is changed. A reference to a sheet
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
        // Validate the sheet exists.
        let _ = self.sheet_index(sheet)?;
        let budget = crate::formula::budget::FormulaBudget::for_calculation_with_trust(
            limits,
            self.trust(),
        )?;
        // Released without recursion, which a deep tree would exhaust.
        let mut parsed = ReleaseOnDrop(crate::formula::parser::parse_formula_with_budget(
            formula, &budget,
        )?);
        let calculation = match Calculation::of(&parsed, false) {
            Some(calculation) => calculation,
            None => match parsed.uncalculated_syntax() {
                Some(node) => return Err(crate::formula::eval::uncalculated_error(Some(node))),
                None => Calculation::Scalar,
            },
        };
        WorkbookCellProvider::hydrate_sheets(self)?;
        let provider = WorkbookCellProvider::for_hydrated(self, sheet, &budget);
        if formula.contains('!') {
            resolve_sheet_names(&mut parsed, provider.sheets()?);
        }
        let date_system = self.date_system();
        let mut evaluator = crate::formula::eval::Evaluator::with_shared_budget(&provider, &budget)
            .with_parsed_formulas(&provider)
            .with_date_system(date_system);
        let result = evaluator.eval_formula(&parsed, calculation);
        provider.take_error()?;
        result.map(|value| date_system.api_value(value))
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
    /// function, a defined name, a structured reference, a call of an
    /// expression, a reference to another workbook or to several sheets, a data
    /// table, an array formula that fills several cells or whose range Excel
    /// fits to the result (a dynamic array), and a formula that uses
    /// an array in a way whose result in Excel is not known, such as
    /// `ISBLANK(IF({1;1},A1:A2))`. Without a cached value it becomes the error it
    /// evaluates to, `#VALUE!` when it cannot be parsed or has syntax that
    /// SheetKit does not calculate.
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
                    match provider.parse_stored(cell, formula, &text)? {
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

        let eval_order = order_formula_cells(&parsed_cells, &budget)?;
        // Not before: ordering needs memory of its own for a while.
        provider.reserve_results(parsed_cells.len())?;
        let date_system = self.date_system();

        // Evaluate in dependency order, recording results progressively
        // so later formulas see already-computed results. The provider
        // owns the only copy of each result until it is written back.
        let results = {
            // Formulas calculated before their turn; their results are recorded.
            let mut calculated_early = 0_usize;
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
                let referenced = evaluator.into_referenced_values();
                provider.take_error()?;
                let result = match evaluated {
                    Ok(result) => result,
                    Err(error) => {
                        let cached = formula_error_to_cached_value(&error).ok_or(error)?;
                        budget.charge_output_bytes(text_bytes(&cached))?;
                        cached
                    }
                };
                // The order puts every precedent first that the formula names,
                // so only cells selected during the evaluation are left.
                for (sheet, col, row, value) in referenced {
                    let slot = provider.formula_slot(&sheet, col, row)?;
                    provider.push_result(slot, col, row, value);
                    calculated_early += 1;
                }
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
                .get_mut(slot.row_pos as usize)
                .and_then(|row| row.cells.get_mut(slot.cell_pos as usize))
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
                // Evaluation works on stored serials, so none is converted.
                CellValue::Date(n) => (Some(n.to_string()), CellTypeTag::None),
                _ => continue,
            };

            let changed = cell.v != new_v || cell.t != new_t;
            if changed {
                cell.v = new_v;
                cell.t = new_t;
                // The value metadata describes the replaced value; the cell
                // metadata (dynamic array) belongs to the formula.
                cell.update_meta(|meta| meta.vm = 0);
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

/// Whether the formula of `cell` is a dynamic array, whose range Excel fits to the
/// result.
fn is_dynamic(cell: &Cell) -> bool {
    cell.rare.as_ref().is_some_and(|meta| meta.cm != 0)
}

/// Whether `formula` is an array formula that fills more than one cell.
fn fills_several_cells(formula: &CellFormula) -> bool {
    formula.t.as_deref() == Some("array")
        && formula
            .reference
            .as_deref()
            .and_then(|reference| reference.split_once(':'))
            .is_some_and(|(first, last)| first != last)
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
    #[inline]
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
}

/// Formula data provider that reads cells directly from the workbook.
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

/// Every worksheet of the provider's workbook, by index and by name.
struct ProviderSheets<'a> {
    sheets: Vec<&'a WorksheetXml>,
    lookup: HashMap<&'a str, usize>,
    /// The answers for names that `lookup` does not hold: a sheet spelled in
    /// another case, or `None` when there is no such sheet.
    other_spellings: std::cell::RefCell<HashMap<String, Option<usize>>>,
    /// Shared-formula masters by sheet index, collected when a follower of
    /// the sheet is first read.
    shared: Vec<std::cell::OnceCell<SharedFormulaIndex>>,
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
            shared: sheets.iter().map(|_| Default::default()).collect(),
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
            let sheets = self.sheets()?;
            let index = sheets.shared[sheet_idx]
                .get_or_init(|| shared::build_index(sheets.sheets[sheet_idx]));
            let text = shared::follower_text(index, si, col, row)?;
            return Ok(text.map(std::borrow::Cow::Owned));
        }
        let text = formula.value.as_deref().filter(|text| !text.is_empty());
        Ok(text.map(std::borrow::Cow::Borrowed))
    }

    /// Parses `text`, the formula of `cell`, on the calculation's budget and
    /// decides whether SheetKit can calculate it. One that it cannot keeps
    /// its cached value, or is calculated to an error when it has none. The
    /// sheet names of the expression are those of the workbook.
    fn parse_stored(
        &self,
        cell: &Cell,
        formula: &CellFormula,
        text: &str,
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
        let calculation = if unresolved || fills_several_cells(formula) {
            None
        } else {
            Calculation::of(&expr, array).filter(|calculation| {
                // A dynamic array may give more cells than its range has, and
                // then shows #SPILL!.
                *calculation != Calculation::Array || !is_dynamic(cell)
            })
        };
        if let Some(calculation) = calculation {
            return Ok(StoredFormula::Calculated(expr, calculation));
        }
        if has_value {
            if let Some(value) = self.cached_value(cell)? {
                expr.release();
                return Ok(StoredFormula::Kept(value));
            }
        }
        if expr.uncalculated_syntax().is_some() {
            expr.release();
            expr = Expr::Error("#VALUE!".to_string());
        }
        Ok(StoredFormula::Calculated(expr, Calculation::Scalar))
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
        Ok(match self.parse_stored(cell, formula, &text)? {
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
        })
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

impl crate::formula::eval::ParsedFormulas for WorkbookCellProvider<'_, '_> {
    fn take_parsed(&self) -> Option<ParsedFormula> {
        self.parsed.borrow_mut().take()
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
        if let Some(value) = self.decoded.borrow().get(sheet_idx, col, row) {
            if !self.charge(read_bytes(&value)) {
                return CellValue::Empty;
            }
            return value.into_owned();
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
    /// formula cells, so they are listed too. For a sheet that does not exist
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
        list_stored_cells(&sheets.sheets[sheet_idx].sheet_data.rows, area, out)?;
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
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => {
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
    let row_pos = rows.binary_search_by_key(&row, |r| r.r).ok()?;
    let cells = &rows[row_pos].cells;
    let cell_pos = cells.binary_search_by_key(&col, |c| c.col).ok()?;
    Some((row_pos, cell_pos))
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
